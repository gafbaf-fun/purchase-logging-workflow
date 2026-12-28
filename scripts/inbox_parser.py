#!/usr/bin/env python3
"""Parser and renderer for the live Purchase Inbox Google Doc."""

from __future__ import annotations

import argparse
from datetime import date, datetime, timedelta
import hashlib
import json
from pathlib import Path
import re
import sys
from zoneinfo import ZoneInfo

DEFAULT_CONFIG_PATH = Path(__file__).resolve().parent.parent / "config.json"

LOGGED_LINE_RE = re.compile(
    r"^[-*•]\s*\[LOGGED\]\s*"
    r"(?P<date>\d{4}-\d{2}-\d{2})\s*\|\s*"
    r"(?P<entry_id>[^|]+?)\s*\|\s*"
    r"(?P<merchant>[^|]+?)\s*\|\s*"
    r"(?P<category>[^|]+?)\s*\|\s*"
    r"(?P<amount>[^|]+?)\s*\|\s*"
    r"(?P<payment_method>.+?)\s*$"
)


def load_config(config_path: Path) -> dict:
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)


def unescape_gdocs_markdown(text: str) -> str:
    """Normalize Google Docs markdown exports (escaped underscores, dashes, bold markers)."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    text = text.replace("\u200b", "").replace("\xa0", " ")
    # Unescape common markdown backslash escapes from gdocs export
    text = re.sub(r"\\([_*\-\[\]&#.+!`])", r"\1", text)
    return text


def strip_md_decorators(line: str) -> str:
    """Strip surrounding markdown bold/italic/backtick/heading markers for line matching."""
    s = line.strip()
    s = re.sub(r"^#{1,6}\s*", "", s)
    if s.startswith("**") and s.endswith("**") and len(s) >= 4:
        s = s[2:-2].strip()
    if s.startswith("__") and s.endswith("__") and len(s) >= 4:
        s = s[2:-2].strip()
    if s.startswith("`") and s.endswith("`") and len(s) >= 2:
        s = s[1:-1].strip()
    return s


def classify_section(line: str) -> str | None:
    cleaned = strip_md_decorators(line).upper()
    if not cleaned:
        return None
    if cleaned.startswith("LIVE BUDGET SNAPSHOT"):
        return "snapshot"
    if cleaned.startswith("UNPROCESSED"):
        return "unprocessed"
    if cleaned.startswith("RECENTLY LOGGED"):
        return "recently_logged"
    return None


def make_deterministic_entry_id(
    dt_str: str, merchant: str, amount_str: str, description: str
) -> str:
    clean_dt = dt_str.replace("-", "")[:8]
    if not re.fullmatch(r"\d{8}", clean_dt):
        clean_dt = datetime.now(ZoneInfo("America/New_York")).strftime("%Y%m%d")
    norm_merch = re.sub(r"\s+", " ", (merchant or "").strip().lower())
    seed = f"{dt_str}|{norm_merch}|{amount_str}|{(description or '').strip()}"
    digest = hashlib.sha256(seed.encode("utf-8")).hexdigest()[:4]
    return f"PL-{clean_dt}-{digest}"


def parse_kv_lines(kv_lines: list[str], tz_name: str) -> dict:
    raw_map: dict[str, str] = {}
    for line in kv_lines:
        stripped = strip_md_decorators(line)
        if not stripped or stripped.startswith("```"):
            continue
        if ":" not in stripped:
            continue
        key, val = stripped.split(":", 1)
        key_clean = re.sub(r"^[\s\-•*_`]+|[*_`]+$", "", key.strip())
        key_norm = key_clean.strip().lower().replace(" ", "_")
        val_norm = re.sub(r"^[*_`][*_`\s]*", "", val.strip())
        val_norm = re.sub(r"\s*[*_`]+$", "", val_norm) if (val_norm.startswith("**") or val.strip().startswith("**")) else val_norm
        raw_map[key_norm] = val_norm

    dt_str = raw_map.get("date", "").strip()
    if not dt_str:
        dt_str = datetime.now(ZoneInfo(tz_name)).date().isoformat()

    merchant = raw_map.get("merchant", "").strip()
    category = raw_map.get("category", "").strip() or "Unreviewed"
    description = raw_map.get("description", "").strip()
    raw_amount = raw_map.get("amount", "").strip()
    payment_method = raw_map.get("payment_method", "").strip() or "Unspecified"
    notes = raw_map.get("notes", "").strip()
    confidence = raw_map.get("confidence", "").strip().lower() or "high"

    amount_val: float | str | None
    if raw_amount == "":
        amount_val = None
    else:
        cleaned_amt = raw_amount.replace("$", "").replace(",", "")
        try:
            amount_val = round(float(cleaned_amt), 2)
        except ValueError:
            amount_val = raw_amount

    entry_id = raw_map.get("entry_id", "").strip()
    if not entry_id:
        amt_seed = f"{amount_val:.2f}" if isinstance(amount_val, float) else str(raw_amount)
        entry_id = make_deterministic_entry_id(dt_str, merchant, amt_seed, description)

    return {
        "entry_id": entry_id,
        "date": dt_str,
        "merchant": merchant,
        "category": category,
        "description": description,
        "amount": amount_val,
        "payment_method": payment_method,
        "notes": notes,
        "confidence": confidence,
    }


BLOCK_FIELD_RE = re.compile(
    r"^[\s\-•#*`]*"
    r"(entry[_ ]id|date|merchant|category|description|amount|payment[_ ]method|notes|confidence)"
    r"\s*[*`]*\s*:",
    re.IGNORECASE,
)

def split_block_fields(block_lines: list[str]) -> tuple[list[str], str]:
    """Separate a block's field lines from text no field can hold (free text, a repeated field)."""
    fields: list[str] = []
    rest: list[str] = []
    seen: set[str] = set()
    for line in block_lines:
        if not line.strip() or line.strip().startswith("```"):
            continue
        m = BLOCK_FIELD_RE.match(line)
        key = m.group(1).lower().replace(" ", "_") if m else ""
        if not m or key in seen:
            rest.append(line.strip())
            continue
        if line[m.end():].strip(" *_`"):
            seen.add(key)
        fields.append(line)
    return fields, "\n".join(rest)


def block_text(block_lines: list[str]) -> str:
    """Block text to put back in the Doc, without code fences that would be left half open."""
    return "\n".join(l for l in block_lines if not l.strip().startswith("```")).strip()


INLINE_KEY_RE = re.compile(
    r"(?:^|[\n\s])(?:[-•\u2022]\s+)?(?:[#*`]+\s*)?"
    r"(entry_id|date|merchant|category|description|amount|payment_method|notes|confidence)"
    r"\s*[*`]*\s*:(?:[*`]+)?",
    re.IGNORECASE,
)


def parse_inline_purchase_line(line: str, tz_name: str) -> dict | None:
    """Parse a single-line PURCHASE_LOG block (e.g., from gdocs readonly read soft-breaks)."""
    matches = list(INLINE_KEY_RE.finditer(line))
    if not matches:
        return None
    kv_lines: list[str] = []
    for idx, m in enumerate(matches):
        key = m.group(1).lower()
        val_start = m.end()
        val_end = matches[idx + 1].start() if idx + 1 < len(matches) else len(line)
        val = line[val_start:val_end].strip()
        val = re.sub(r"\s*[-=]{3,}\s*$", "", val).strip()
        kv_lines.append(f"{key}: {val}")
    parsed = parse_kv_lines(kv_lines, tz_name)
    if not parsed["merchant"] and parsed["amount"] is None:
        return None
    return parsed


def parse_inbox_text(raw_text: str, tz_name: str = "America/New_York") -> dict:
    """Parse Purchase Inbox markdown/plain text into unprocessed purchases and existing logged lines."""
    text = unescape_gdocs_markdown(raw_text)
    lines = text.splitlines()

    section = "unprocessed"  # Default if doc has no explicit section header
    has_explicit_sections = any(classify_section(l) is not None for l in lines)
    if has_explicit_sections:
        section = "header"

    purchases: list[dict] = []
    parse_errors: list[dict] = []
    existing_logged: list[dict] = []
    # Text under UNPROCESSED that is not a readable purchase. render puts it back,
    # because the sync replaces the whole Doc and would otherwise erase it.
    unparsed_blocks: list[str] = []

    i = 0
    n = len(lines)
    while i < n:
        line = lines[i]
        new_sec = classify_section(line)
        if new_sec is not None:
            section = new_sec
            i += 1
            continue

        if section == "unprocessed":
            cleaned = strip_md_decorators(line)
            if cleaned.startswith("PURCHASE_LOG") and cleaned != "PURCHASE_LOG":
                parsed_inline = parse_inline_purchase_line(cleaned, tz_name)
                if parsed_inline is not None:
                    purchases.append(parsed_inline)
                else:
                    parse_errors.append(
                        {"line": i + 1, "error": "Unparseable single-line PURCHASE_LOG"}
                    )
                    unparsed_blocks.append(cleaned)
                i += 1
                continue
            if cleaned == "PURCHASE_LOG":
                start_line = i + 1
                i += 1
                # Skip optional code fence or blank lines before opening ---
                while i < n and lines[i].strip() in ("", "```", "```text"):
                    i += 1
                if i < n and strip_md_decorators(lines[i]) == "---":
                    i += 1
                    kv_lines: list[str] = []
                    closed = False
                    while i < n:
                        cur = lines[i]
                        if classify_section(cur) is not None:
                            break
                        cur_clean = strip_md_decorators(cur)
                        if cur_clean.startswith("PURCHASE_LOG"):
                            break
                        if cur_clean == "---":
                            closed = True
                            i += 1
                            break
                        kv_lines.append(cur)
                        i += 1

                    fields, rest = split_block_fields(kv_lines)
                    parsed = parse_kv_lines(fields, tz_name)
                    if not parsed["merchant"] and parsed["amount"] is None:
                        parse_errors.append(
                            {
                                "line": start_line,
                                "error": "Empty or unparseable PURCHASE_LOG block",
                                "closed": closed,
                            }
                        )
                        unparsed_blocks.append(block_text(lines[start_line - 1 : i]))
                    else:
                        if not closed:
                            parse_errors.append(
                                {
                                    "line": start_line,
                                    "entry_id": parsed["entry_id"],
                                    "warning": "Missing closing '---' delimiter; parsed available fields",
                                }
                            )
                        purchases.append(parsed)
                        if rest:
                            unparsed_blocks.append(rest)
                    continue
                else:
                    # Hand-pasted block without delimiters: read the fields that follow.
                    kv_lines = []
                    while i < n and (not lines[i].strip() or BLOCK_FIELD_RE.match(lines[i])):
                        kv_lines.append(lines[i])
                        i += 1
                    fields, rest = split_block_fields(kv_lines)
                    parsed = parse_kv_lines(fields, tz_name)
                    if not parsed["merchant"] and parsed["amount"] is None:
                        parse_errors.append(
                            {
                                "line": start_line,
                                "error": "PURCHASE_LOG header not followed by '---' or purchase fields",
                            }
                        )
                        unparsed_blocks.append(block_text(lines[start_line - 1 : i]))
                    else:
                        parse_errors.append(
                            {
                                "line": start_line,
                                "entry_id": parsed["entry_id"],
                                "warning": "Missing '---' delimiters; parsed available fields",
                            }
                        )
                        purchases.append(parsed)
                        if rest:
                            unparsed_blocks.append(rest)
                    continue
            if any(c.isalnum() for c in cleaned) and not cleaned.startswith("```") and cleaned.strip("_* ").lower() not in (
                "purchase inbox",
                "no unprocessed purchases.",
            ):
                unparsed_blocks.append(line.strip())

        elif section == "recently_logged":
            stripped = line.strip()
            m = LOGGED_LINE_RE.match(stripped)
            if m:
                gd = m.groupdict()
                amt_raw = gd["amount"].strip().replace("$", "").replace(",", "")
                try:
                    amt_num: float | str = round(float(amt_raw), 2)
                except ValueError:
                    amt_num = gd["amount"].strip()
                existing_logged.append(
                    {
                        "date": gd["date"],
                        "entry_id": gd["entry_id"].strip(),
                        "merchant": gd["merchant"].strip(),
                        "category": gd["category"].strip(),
                        "amount": amt_num,
                        "payment_method": gd["payment_method"].strip(),
                        "line": stripped,
                    }
                )

        i += 1

    return {
        "unprocessed_count": len(purchases),
        "purchases": purchases,
        "parse_errors": parse_errors,
        "unparsed_blocks": unparsed_blocks,
        "existing_logged": existing_logged,
    }


def format_currency(val: float | None) -> str:
    if val is None:
        return "—"
    if val < 0:
        return f"-${abs(val):,.2f}"
    return f"${val:,.2f}"


def format_pct(val: float | None) -> str:
    if val is None:
        return "—"
    return f"{val * 100:.1f}%"


def format_purchase_block(item: dict) -> str:
    amt = item.get("amount")
    if isinstance(amt, (int, float)):
        amt_str = f"{float(amt):.2f}"
    elif amt is None:
        amt_str = ""
    else:
        amt_str = str(amt)

    lines = [
        "PURCHASE_LOG",
        "---",
        f"entry_id: {item.get('entry_id', '')}",
        f"date: {item.get('date', '')}",
        f"merchant: {item.get('merchant', '')}",
        f"category: {item.get('category', 'Unreviewed')}",
        f"description: {item.get('description', '')}",
        f"amount: {amt_str}",
        f"payment_method: {item.get('payment_method', 'Unspecified')}",
        f"notes: {item.get('notes', '')}".rstrip(),
        f"confidence: {item.get('confidence', 'high')}",
        "---",
    ]
    return "\n".join(lines)


def format_logged_line(item: dict) -> str:
    amt = item.get("amount")
    if isinstance(amt, (int, float)):
        amt_f = float(amt)
        amt_str = f"-${abs(amt_f):.2f}" if amt_f < 0 else f"${amt_f:.2f}"
    else:
        amt_str = f"${amt}"
    return (
        f"- [LOGGED] {item.get('date', '')} | "
        f"{item.get('entry_id', '')} | "
        f"{item.get('merchant', '')} | "
        f"{item.get('category', '')} | "
        f"{amt_str} | "
        f"{item.get('payment_method', 'Unspecified')}"
    )


def render_inbox_markdown(
    snapshot_data: dict,
    committed_data: dict,
    existing_doc_text: str,
    tz_name: str = "America/New_York",
    retention_days: int = 14,
) -> str:
    now_dt = datetime.now(ZoneInfo(tz_name))
    today_date = now_dt.date()
    ts_str = now_dt.strftime("%Y-%m-%d %I:%M %p %Z")

    parsed_existing = parse_inbox_text(existing_doc_text, tz_name=tz_name)

    committed_list = committed_data.get("committed", [])
    skipped_list = committed_data.get("skipped_duplicates", [])
    held_raw = committed_data.get("held_items", [])

    handled_ids = {
        str(x.get("entry_id", "")).strip()
        for x in (committed_list + skipped_list)
        if x.get("entry_id")
    }

    # Build retained UNPROCESSED blocks: held items + any existing unprocessed not yet committed/skipped
    retained_blocks: list[dict] = []
    seen_unprocessed_ids: set[str] = set()

    for h in held_raw:
        item = h.get("item", h) if isinstance(h, dict) else {}
        if not isinstance(item, dict) or not item:
            continue
        eid = str(item.get("entry_id") or "").strip()
        if eid and eid in seen_unprocessed_ids:
            continue
        if eid:
            seen_unprocessed_ids.add(eid)
        reason = h.get("reason", "") if isinstance(h, dict) else ""
        item_copy = dict(item)
        if reason and reason not in str(item_copy.get("notes", "")):
            prev_notes = str(item_copy.get("notes") or "").strip()
            item_copy["notes"] = f"{prev_notes}; HELD: {reason}".lstrip("; ")
        retained_blocks.append(item_copy)

    for p in parsed_existing["purchases"]:
        eid = str(p.get("entry_id") or "").strip()
        if eid in handled_ids or eid in seen_unprocessed_ids:
            continue
        if eid:
            seen_unprocessed_ids.add(eid)
        retained_blocks.append(p)

    # Build RECENTLY LOGGED lines (prepend new, keep existing within retention window)
    cutoff_date = today_date - timedelta(days=retention_days)
    logged_lines: list[str] = []
    seen_logged_ids: set[str] = set()

    for c in committed_list:
        eid = str(c.get("entry_id") or "").strip()
        if eid and eid in seen_logged_ids:
            continue
        if eid:
            seen_logged_ids.add(eid)
        logged_lines.append(format_logged_line(c))

    for ex in parsed_existing["existing_logged"]:
        eid = str(ex.get("entry_id") or "").strip()
        if eid and eid in seen_logged_ids:
            continue
        try:
            ex_date = datetime.strptime(ex["date"], "%Y-%m-%d").date()
        except ValueError:
            continue
        if ex_date < cutoff_date:
            continue
        if eid:
            seen_logged_ids.add(eid)
        logged_lines.append(format_logged_line(ex))

    # Build LIVE BUDGET SNAPSHOT section
    active_month = snapshot_data.get("active_month") or snapshot_data.get(
        "summary", {}
    ).get("active_month", today_date.strftime("%Y-%m"))
    summary = snapshot_data.get("summary", {})
    unreviewed_count = summary.get("unreviewed_count", 0)
    alerts = snapshot_data.get("alerts", [])
    snapshot_rows = snapshot_data.get("snapshot", [])

    alert_parts: list[str] = []
    for a in alerts:
        lvl = a.get("level")
        cat = a.get("category")
        if lvl == "OVER_BUDGET":
            alert_parts.append(
                f"OVER BUDGET: {cat} ({format_pct(a.get('pct_used'))}, {format_currency(a.get('mtd_spent'))} / {format_currency(a.get('cap'))})"
            )
        elif lvl == "WATCH":
            alert_parts.append(
                f"WATCH: {cat} ({format_pct(a.get('pct_used'))}, {format_currency(a.get('mtd_spent'))} / {format_currency(a.get('cap'))})"
            )
        elif lvl == "UNREVIEWED":
            alert_parts.append(f"NEEDS REVIEW: {a.get('count', 0)} Unreviewed item(s)")

    alerts_text = "; ".join(alert_parts) if alert_parts else "None (All tracked categories on track)"

    out_lines: list[str] = [
        "# Purchase Inbox",
        "",
        "## LIVE BUDGET SNAPSHOT (Auto-Updated)",
        f"- **Last Updated:** {ts_str}",
        f"- **Active Month:** {active_month}",
        f"- **Alerts:** {alerts_text}",
        f"- **Unreviewed Count:** {unreviewed_count}",
        "",
        "| Category | Monthly Cap | MTD Spent | Remaining | % Used | Status |",
        "| --- | ---: | ---: | ---: | ---: | --- |",
    ]

    for row in snapshot_rows:
        out_lines.append(
            f"| {row['category']} | {format_currency(row.get('cap'))} | "
            f"{format_currency(row.get('mtd_spent'))} | {format_currency(row.get('remaining'))} | "
            f"{format_pct(row.get('pct_used'))} | {row.get('status', '')} |"
        )

    out_lines.extend(["", "## UNPROCESSED"])
    if retained_blocks:
        for blk in retained_blocks:
            out_lines.append("")
            out_lines.append(format_purchase_block(blk))
    for text in parsed_existing["unparsed_blocks"]:
        out_lines.extend(["", text])
    if not retained_blocks and not parsed_existing["unparsed_blocks"]:
        out_lines.append("")
        out_lines.append("_No unprocessed purchases._")

    out_lines.extend(["", f"## RECENTLY LOGGED (Last {retention_days} Days)"])
    if logged_lines:
        out_lines.append("")
        out_lines.extend(logged_lines)
    else:
        out_lines.append("")
        out_lines.append("_No recent logged purchases._")

    out_lines.append("")
    return "\n".join(out_lines)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Parse and render the Purchase Inbox Google Doc."
    )
    parser.add_argument(
        "--config",
        default=str(DEFAULT_CONFIG_PATH),
        help="Path to config.json",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    parse_p = subparsers.add_parser(
        "parse", help="Parse Purchase Inbox markdown/text into JSON"
    )
    parse_p.add_argument(
        "--config",
        default=argparse.SUPPRESS,
        help="Path to config.json",
    )
    parse_p.add_argument(
        "--input",
        required=True,
        help="Path to exported Purchase Inbox markdown/text file (or '-' for stdin)",
    )
    parse_p.add_argument(
        "--output",
        default="",
        help="Optional path to also write parsed JSON output (avoids shell '>' redirection)",
    )

    render_p = subparsers.add_parser(
        "render", help="Render updated Purchase Inbox markdown"
    )
    render_p.add_argument(
        "--config",
        default=argparse.SUPPRESS,
        help="Path to config.json",
    )
    render_p.add_argument(
        "--snapshot-json",
        required=True,
        help="Path to JSON output from log_purchases.py containing snapshot & alerts",
    )
    render_p.add_argument(
        "--existing-doc",
        default="",
        help="Path to existing Purchase Inbox markdown/text file",
    )
    render_p.add_argument(
        "--committed-json",
        default="",
        help="Path to JSON output with committed/skipped/held items (defaults to --snapshot-json)",
    )
    render_p.add_argument(
        "--output",
        required=True,
        help="Output markdown file path (or '-' for stdout)",
    )
    render_p.add_argument(
        "--retention-days",
        type=int,
        default=None,
        help="Override snapshot_retention_days from config.json",
    )

    args = parser.parse_args()
    config = load_config(Path(args.config))
    tz_name = config.get("timezone", "America/New_York")

    if args.command == "parse":
        if args.input == "-":
            raw_text = sys.stdin.read()
        else:
            with open(args.input, "r", encoding="utf-8") as f:
                raw_text = f.read()
        result = parse_inbox_text(raw_text, tz_name=tz_name)
        rendered_json = json.dumps(result, indent=2)
        if args.output:
            with open(args.output, "w", encoding="utf-8") as f:
                f.write(rendered_json + "\n")
        print(rendered_json)
        return 0

    with open(args.snapshot_json, "r", encoding="utf-8") as f:
        snapshot_data = json.load(f)
    committed_path = args.committed_json or args.snapshot_json
    with open(committed_path, "r", encoding="utf-8") as f:
        committed_data = json.load(f)
    existing_text = ""
    if args.existing_doc:
        with open(args.existing_doc, "r", encoding="utf-8") as f:
            existing_text = f.read()
    retention_days = (
        args.retention_days
        if args.retention_days is not None
        else int(config.get("snapshot_retention_days", 14))
    )
    rendered = render_inbox_markdown(
        snapshot_data=snapshot_data,
        committed_data=committed_data,
        existing_doc_text=existing_text,
        tz_name=tz_name,
        retention_days=retention_days,
    )
    if args.output == "-":
        sys.stdout.write(rendered)
    else:
        with open(args.output, "w", encoding="utf-8") as f:
            f.write(rendered)
    return 0


if __name__ == "__main__":
    sys.exit(main())
