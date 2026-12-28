#!/usr/bin/env python3
"""Run the whole Purchase Inbox sync: fetch the Doc, log to Excel, update the Doc.

The steps are plain code. An optional local Ollama specialist model is asked only
about purchases whose category, payment method, or description is blank or not a
controlled value, then for a second opinion on each new row's category. The Doc
always wins where it is valid, a second opinion is only reported, and the model
never sets a date, merchant, or amount.

Every purchase is read back from the saved workbook and compared with the Doc before
the Doc marks it [LOGGED].

  sync_purchase_inbox.py              # live sync
  sync_purchase_inbox.py --dry-run    # reads the live Doc, writes nothing
  sync_purchase_inbox.py --inbox-file x.txt --workbook copy.xlsx   # offline; never touches the Doc

Exit codes: 0 done, 2 workbook open in Excel (nothing changed), 1 anything else,
including a row that does not match the Doc.
"""

from __future__ import annotations

import argparse
from datetime import datetime
import fcntl
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.request
from zoneinfo import ZoneInfo

import openpyxl

from inbox_parser import (
    DEFAULT_CONFIG_PATH,
    classify_section,
    format_currency,
    format_pct,
    load_config,
    parse_inbox_text,
    render_inbox_markdown,
)
from log_purchases import parse_purchase_date

SCRIPTS_DIR = Path(__file__).resolve().parent
OLLAMA_URL = os.environ.get("BUDGET_SPECIALIST_URL", "http://127.0.0.1:11434/api/chat")
MODEL = os.environ.get("BUDGET_SPECIALIST_MODEL", "budget-specialist-lfm3")
RETRY_WAITS = (15, 30, 60)  # The gdocs API quota is shared and resets every minute.

# A small local model can pick a wrong card when shown one it was not trained on,
# so its payment_method answer counts only if the Doc's own text matches a regex
# configured under `payment_hints` in config.json (or this minimal default).
DEFAULT_PAYMENT_HINTS = {
    "Debit/Cash": r"debit|cash\b",
}


class SyncError(Exception):
    pass


def ask_specialist(text: str, today: str, timeout: int = 60, model: str = MODEL) -> dict:
    """Return the specialist's single purchase for `text`. Its prompt is baked into the model."""
    payload = {
        "model": model,
        "stream": False,
        "think": False,
        "format": "json",
        "messages": [{"role": "user", "content": f"today_date: {today}\n\n{text}"}],
    }
    req = urllib.request.Request(
        OLLAMA_URL,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        content = json.load(resp)["message"]["content"]
    purchases = json.loads(content)["purchases"]
    if len(purchases) != 1 or not isinstance(purchases[0], dict):
        raise ValueError(f"expected 1 purchase, got {len(purchases)}")
    return purchases[0]


def purchase_text(item: dict) -> str:
    """A purchase as the specialist sees it. The category is left out so it answers independently."""
    return "\n".join(
        f"{key}: {item[key]}"
        for key in ("merchant", "description", "amount", "payment_method", "date", "notes")
        if item[key]
    )


def find_gaps(item: dict, config: dict) -> list[str]:
    """Fields the Doc left blank or outside the controlled values."""
    gaps = []
    category = item["category"]
    # The parser turns a blank category into Unreviewed. A low-confidence one was
    # deliberately sent to review, so leave that alone.
    low = item["confidence"].startswith("low")
    if not low and (category == "Unreviewed" or category not in config["categories"]):
        gaps.append("category")
    if item["payment_method"] not in config["payment_methods"]:
        gaps.append("payment_method")
    if not item["description"]:
        gaps.append("description")
    return gaps


def fill_gaps(purchases: list[dict], config: dict, today: str, ask=None) -> list[str]:
    """Fill gaps in place using the specialist. Returns one line per change or problem."""
    ask = ask or ask_specialist
    payment_hints = config.get("payment_hints")
    if not isinstance(payment_hints, dict):
        payment_hints = DEFAULT_PAYMENT_HINTS

    log: list[str] = []
    for item in purchases:
        gaps = find_gaps(item, config)
        if not gaps or not isinstance(item["amount"], float):
            continue
        try:
            answer = ask(purchase_text(item), today)
        except Exception as exc:  # Model trouble must never block logging.
            log.append(f"{item['merchant']}: specialist unavailable ({exc}); left {', '.join(gaps)} as is")
            continue

        filled = []
        if "category" in gaps:
            new = answer.get("category")
            if new in config["categories"] and new != "Unreviewed":
                item["category"] = new
                filled.append(f"category {new}")
        if "payment_method" in gaps:
            new = answer.get("payment_method")
            hint = payment_hints.get(new) if isinstance(new, str) else None
            if hint and re.search(hint, item["payment_method"], re.IGNORECASE):
                filled.append(f"payment method {new} (Doc said {item['payment_method']!r})")
                item["payment_method"] = new
        if "description" in gaps:
            new = answer.get("description")
            if isinstance(new, str) and new.strip():
                item["description"] = new.strip()
                filled.append("description")
        if filled:
            note = "Budget specialist set " + ", ".join(filled)
            item["notes"] = "; ".join(p for p in (item["notes"], note) if p)
            log.append(f"{item['merchant']}: {note}")
        else:
            log.append(f"{item['merchant']}: specialist could not settle {', '.join(gaps)}")
    return log


def second_opinions(committed: list[dict], config: dict, today: str, ask=None) -> list[str]:
    """Categories the specialist would have chosen differently. Reports only; changes nothing."""
    ask = ask or ask_specialist
    lines: list[str] = []
    for item in committed:
        if "Budget specialist set category" in item["notes"]:
            continue  # Already its own answer.
        try:
            suggested = ask(purchase_text(item), today).get("category")
        except OSError as exc:  # Ollama is down or stuck, so do not wait on every row.
            lines.append(f"Stopped: specialist unavailable ({exc})")
            break
        except Exception as exc:
            lines.append(f"{item['merchant']}: no usable answer ({exc})")
            continue
        if suggested in config["categories"] and suggested not in ("Unreviewed", item["category"]):
            lines.append(
                f"{item['merchant']}, {format_currency(item['amount'])}: logged as {item['category']}, "
                f"specialist suggests {suggested}"
            )
    return lines


def check_rows(purchases: list[dict], result: dict, config: dict, workbook: str) -> dict[str, str]:
    """Compare the saved workbook with the Doc. Returns {entry_id: problem}; empty means all match."""
    wb = openpyxl.load_workbook(workbook)
    rows: dict[str, list[tuple]] = {}
    for year, spec in config["years"].items():
        if spec["tracker_sheet"] not in wb.sheetnames:
            continue
        for row in wb[spec["tracker_sheet"]].iter_rows(
            min_row=config["tracker_first_data_row"], max_col=9, values_only=True
        ):
            if row[0]:
                rows.setdefault(str(row[0]).strip(), []).append((year, *row))

    committed = {c["entry_id"]: c for c in result["committed"]}
    skipped = {d["entry_id"] for d in result["skipped_duplicates"]}
    held = {h["item"].get("entry_id") for h in result["held_items"]}
    problems: dict[str, str] = {}
    for item in purchases:
        eid = item["entry_id"]
        if eid not in committed and eid not in skipped:
            if eid not in held:
                problems[eid] = "the logger did not account for it"
            continue
        found = rows.get(eid, [])
        if len(found) != 1:
            problems[eid] = f"found {len(found)} workbook rows, expected 1"
            continue
        year, _, day, _, merchant, category, description, amount, method, _ = found[0]
        want_day, _ = parse_purchase_date(item["date"], config["timezone"])
        got_day = day.date() if isinstance(day, datetime) else day
        checks = [
            ("date", got_day, want_day),
            ("year sheet", year, str(want_day.year)),
            ("merchant", merchant, item["merchant"] or "Unknown Merchant"),
            ("amount", amount, item["amount"]),
        ]
        # You may have edited the rest of an older row, so check it only on new ones.
        if eid in committed:
            checks += [
                ("category", category, committed[eid]["category"]),
                ("description", description or "", item["description"]),
                ("payment method", method, item["payment_method"]),
            ]
        wrong = [f"{name} is {got!r}, Doc has {want!r}" for name, got, want in checks if got != want]
        if wrong:
            problems[eid] = "workbook " + "; ".join(wrong)
    return problems


def gdocs(args: list[str]) -> None:
    exe = shutil.which("gdocs") or str(Path.home() / ".local/bin/gdocs")
    for attempt in range(len(RETRY_WAITS) + 1):
        try:
            proc = subprocess.run([exe, *args], capture_output=True, text=True, timeout=120)
            error = (proc.stderr or proc.stdout).strip()
            if proc.returncode == 0:
                return
        except (OSError, subprocess.TimeoutExpired) as exc:
            error = str(exc)
        if attempt < len(RETRY_WAITS):
            time.sleep(RETRY_WAITS[attempt])
    first_line = error.splitlines()[0][:300] if error else "no error text"
    raise SyncError(f"gdocs {' '.join(args[:2])} failed: {first_line}")


def fetch_inbox(doc_id: str, path: Path) -> str:
    path.unlink(missing_ok=True)  # Never fall back to an older download.
    gdocs(["readonly", "export", doc_id, "--format", "txt", "--output", str(path)])
    return read_inbox(path)


def read_inbox(path: Path) -> str:
    text = path.read_text(encoding="utf-8-sig")
    found = {classify_section(line) for line in text.splitlines()}
    if not {"unprocessed", "recently_logged"} <= found:
        raise SyncError("the Purchase Inbox text is missing its UNPROCESSED or RECENTLY LOGGED heading")
    return text


def log_to_excel(purchases: list[dict], work: Path, workbook: str | None, config_path: str, dry_run: bool) -> tuple[int, dict]:
    src, out = work / "purchases.json", work / "log_result.json"
    src.write_text(json.dumps({"purchases": purchases}), encoding="utf-8")
    cmd = [sys.executable, str(SCRIPTS_DIR / "log_purchases.py"), "--config", config_path]
    cmd += ["--input", str(src), "--output", str(out)]
    if workbook:
        cmd += ["--workbook", workbook]
    if dry_run:
        cmd.append("--dry-run")
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
    if proc.returncode == 2:
        return 2, {}
    if proc.returncode != 0:
        tail = (proc.stderr or proc.stdout).strip().splitlines()[-1:]
        raise SyncError(f"log_purchases.py exited {proc.returncode}: {' '.join(tail)}")
    return 0, json.loads(out.read_text(encoding="utf-8"))


def build_report(
    result: dict,
    specialist_log: list[str],
    parsed: dict,
    config: dict,
    dry_run: bool,
    problems: dict[str, str],
    opinions: list[str],
) -> str:
    done = result["committed"]
    total = sum(c["amount"] for c in done)
    verb = "Would log" if dry_run else "Logged"
    lines = [f"**{verb} {len(done)} purchase(s), {format_currency(total)} total.**"]
    for c in done:
        flag = "" if c["confidence"].startswith("high") else f" ({c['confidence']} confidence)"
        lines.append(
            f"- {c['date']} {c['merchant']}, {format_currency(c['amount'])}, "
            f"{c['category']}, {c['payment_method']}{flag}"
        )

    def section(title: str, rows: list[str]) -> None:
        if rows:
            lines.extend(["", f"**{title}**", *(f"- {r}" for r in rows)])

    if not dry_run and not problems and (done or result["skipped_duplicates"]):
        lines.extend(["", "Row check: every purchase was read back from the workbook and matches the Doc."])
    names = {p["entry_id"]: p["merchant"] or "Unknown merchant" for p in parsed["purchases"]}
    section(
        "ROW CHECK FAILED: not marked as logged in the Doc, please look at the workbook",
        [f"{names[eid]} ({eid}): {why}" for eid, why in problems.items()],
    )
    section("Filled in by the budget specialist", specialist_log)
    section("Second opinion on category (nothing was changed)", opinions)
    section(
        "Already in the workbook, not logged again",
        [f"{s['merchant']}, {format_currency(s['amount'])} ({s['entry_id']})" for s in result["skipped_duplicates"]],
    )
    section(
        "Held in the Doc, needs you",
        [f"{h['item'].get('merchant') or 'Unknown merchant'}: {h['reason']}" for h in result["held_items"]],
    )
    section("Text in the Doc that is not a purchase block, left as is", parsed["unparsed_blocks"])
    section("Logged as Unreviewed, needs a category", [c["merchant"] for c in done if c["category"] == "Unreviewed"])
    section("Warnings", result["warnings"])
    section(
        f"Budget alerts, {result['active_month']}",
        [
            f"{a['level'].replace('_', ' ')}: {a['category']}, {format_currency(a['mtd_spent'])} "
            f"of {format_currency(a['cap'])} ({format_pct(a['pct_used'])})"
            for a in result["alerts"]
            if a.get("cap")
        ],
    )
    lines.extend(["", f"[Purchase Inbox]({config['purchase_inbox_url']})"])
    if result.get("backup_path"):
        lines.append(f"Workbook backup: {Path(result['backup_path']).name}")
    return "\n".join(lines)


def sync(args: argparse.Namespace, work: Path) -> tuple[int, str]:
    config = load_config(Path(args.config))
    tz_name = config["timezone"]
    doc_id = config["purchase_inbox_doc_id"]
    offline = bool(args.inbox_file)
    text = read_inbox(Path(args.inbox_file)) if offline else fetch_inbox(doc_id, work / "inbox.txt")

    parsed = parse_inbox_text(text, tz_name=tz_name)
    purchases = parsed["purchases"]
    if not purchases:
        lines = ["No new purchases in Purchase Inbox."]
        if parsed["unparsed_blocks"]:
            lines += ["", "**Text in the Doc that is not a purchase block, left as is**"]
            lines += [f"- {b}" for b in parsed["unparsed_blocks"]]
        return 0, "\n".join(lines)

    today = datetime.now(ZoneInfo(tz_name)).date().isoformat()
    specialist_log = fill_gaps(purchases, config, today)
    code, result = log_to_excel(purchases, work, args.workbook, args.config, args.dry_run)
    if code == 2:
        return 2, (
            "The budget workbook is open in Excel, so nothing was logged and the Doc was not changed. "
            f"{len(purchases)} purchase(s) stay queued for the next sync."
        )
    if args.dry_run:
        opinions = second_opinions(result["committed"], config, today)
        report = build_report(result, specialist_log, parsed, config, True, {}, opinions)
        return 0, report + "\n\nDry run: the workbook and the Doc were not changed."

    problems = check_rows(purchases, result, config, args.workbook or config["workbook_path"])
    # A purchase that fails the check stays under UNPROCESSED with the reason in its notes.
    marked = {
        "committed": [c for c in result["committed"] if c["entry_id"] not in problems],
        "skipped_duplicates": [d for d in result["skipped_duplicates"] if d["entry_id"] not in problems],
        "held_items": result["held_items"]
        + [{"item": p, "reason": f"row check: {problems[p['entry_id']]}"} for p in purchases if p["entry_id"] in problems],
    }

    # From here the workbook is written. If the Doc step fails, the next sync sees
    # the same entry IDs, skips them as duplicates, and marks them logged.
    try:
        # Purchases can arrive while this runs, so build the update from a fresh copy.
        latest = text if offline else fetch_inbox(doc_id, work / "latest.txt")
        rendered = render_inbox_markdown(
            snapshot_data=result,
            committed_data=marked,
            existing_doc_text=latest,
            tz_name=tz_name,
            retention_days=int(config.get("snapshot_retention_days", 14)),
        )
        updated = work / "updated.md"
        updated.write_text(rendered, encoding="utf-8")
        if not offline:
            gdocs(["mutate", "import-md", str(updated), "--update", doc_id, "--auto-fit-tables"])
    except SyncError as exc:
        report = build_report(result, specialist_log, parsed, config, False, problems, [])
        raise SyncError(
            f"{exc}. The workbook WAS updated but the Doc was not; the next sync will catch the Doc up "
            f"without logging anything twice.\n\n{report}"
        ) from exc

    # Last, so a slow model never delays the logging.
    opinions = second_opinions(result["committed"], config, today)
    report = build_report(result, specialist_log, parsed, config, False, problems, opinions)
    if offline:
        report += "\n\nOffline run: the Doc was not changed.\n\n" + rendered
    return (1 if problems else 0), report


def main() -> int:
    parser = argparse.ArgumentParser(description="Sync the Purchase Inbox Google Doc into the budget workbook.")
    parser.add_argument("--dry-run", action="store_true", help="Read and report only; write nothing")
    parser.add_argument("--inbox-file", help="Use this text instead of the live Doc; the Doc is never updated")
    parser.add_argument("--workbook", help="Workbook override (required with --inbox-file unless --dry-run)")
    parser.add_argument("--config", default=str(DEFAULT_CONFIG_PATH))
    args = parser.parse_args()
    if args.inbox_file and not args.dry_run and not args.workbook:
        parser.error("--inbox-file writes to a workbook, so name a copy with --workbook or add --dry-run.")

    with open(Path(tempfile.gettempdir()) / "purchase_inbox_sync.lock", "w") as lock:
        try:
            fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError:
            print("Purchase Inbox sync failed: another sync is already running.")
            return 1
        with tempfile.TemporaryDirectory(prefix="purchase_inbox_") as work:
            try:
                code, report = sync(args, Path(work))
            except Exception as exc:
                print(f"Purchase Inbox sync failed: {exc}")
                return 1
    print(report)
    return code


if __name__ == "__main__":
    sys.exit(main())
