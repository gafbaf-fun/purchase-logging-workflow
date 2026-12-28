#!/usr/bin/env python3
"""Deterministic Excel backend for the Dynamic Purchase Tracker & Active Budget.

Workbook layout (per year, e.g. 2026 / 2027):
  - ``Budget+Expenses {year}``  -> budget table ``O1:T15`` with monthly caps in ``P3:P13``
  - ``Purchase Tracker {year}`` -> Excel Table ``PurchaseLog{year}`` (headers ``A2:I2``,
    data from row 3, category DataValidation on ``E3:E5000``)
  - ``Cash Flow Dashboard 2026`` -> charts ``xl/charts/chart1.xml`` / ``chart2.xml``

Each purchase is routed to the tracker sheet for its own calendar year; a single
invocation may write to several trackers in one atomic save. Years that are not
configured (or whose tracker sheet is missing) are returned in ``held_items``.
"""

from __future__ import annotations

import argparse
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime
import json
import math
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from zoneinfo import ZoneInfo

import openpyxl
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation

from inbox_parser import DEFAULT_CONFIG_PATH, load_config, make_deterministic_entry_id

DASHBOARD_SHEET = "Cash Flow Dashboard 2026"
DASHBOARD_CHART_PARTS = ("xl/charts/chart1.xml", "xl/charts/chart2.xml")
REQUIRED_CHART_FORMULAS = (
    "'Cash Flow Dashboard 2026'!$B$3:$M$3",
    "'Cash Flow Dashboard 2026'!$B$6:$M$6",
    "'Cash Flow Dashboard 2026'!$B$13:$M$13",
    "'Cash Flow Dashboard 2026'!$B$16:$M$16",
)

# Tracker layout defaults (overridable via config.json tracker_* keys)
TABLE_HEADER_ROW = 2
FIRST_DATA_ROW = 3
DATA_VALIDATION_SQREF = "E3:E5000"
NUM_COLS = 9
LAST_COL_LETTER = get_column_letter(NUM_COLS)  # "I"

# Budget sheet layout: categories in O3:O13, monthly caps in P3:P13
BUDGET_CAP_FIRST_ROW = 3
BUDGET_CAP_COL = 16  # Column P

DEFAULT_YEARS: dict[str, dict[str, str]] = {"2026": {}, "2027": {}}

TABLE_PART_RE = re.compile(r"^xl/tables/table\d+\.xml$")
MONTH_RE = re.compile(r"^\d{4}-(0[1-9]|1[0-2])$")


@dataclass(frozen=True)
class Layout:
    header_row: int
    first_data_row: int
    validation_sqref: str
    years: dict[str, dict[str, str]]


def default_year_spec(year_str: str) -> dict[str, str]:
    return {
        "budget_sheet": f"Budget+Expenses {year_str}",
        "tracker_sheet": f"Purchase Tracker {year_str}",
        "table_name": f"PurchaseLog{year_str}",
    }


def resolve_layout(config: dict) -> Layout:
    """Resolve tracker row constants and year routing from config with safe defaults."""
    header_row = int(config.get("tracker_header_row", TABLE_HEADER_ROW))
    first_data_row = int(config.get("tracker_first_data_row", FIRST_DATA_ROW))
    validation_sqref = str(
        config.get("tracker_validation_sqref") or DATA_VALIDATION_SQREF
    ).strip()

    raw_years = config.get("years")
    if not isinstance(raw_years, dict) or not raw_years:
        raw_years = DEFAULT_YEARS

    years: dict[str, dict[str, str]] = {}
    for raw_year, spec in raw_years.items():
        year_str = str(raw_year).strip()
        defaults = default_year_spec(year_str)
        spec = spec if isinstance(spec, dict) else {}
        years[year_str] = {
            key: str(spec.get(key) or defaults[key]) for key in defaults
        }
    return Layout(header_row, first_data_row, validation_sqref, years)


def check_master_protection(workbook_path: str, config: dict) -> None:
    """Abort with exit code 3 if target is Master or filename contains 'Master'."""
    raw_name = os.path.basename(workbook_path)
    real_target = os.path.realpath(workbook_path)
    real_name = os.path.basename(real_target)
    master_cfg = config.get("master_path")
    real_master = os.path.realpath(master_cfg) if master_cfg else None

    if (
        "master" in raw_name.lower()
        or "master" in real_name.lower()
        or (real_master is not None and real_target == real_master)
    ):
        payload = {
            "status": "ERROR_MASTER_PROTECTED",
            "error": "Refusing to target Master workbook (strictly read-only).",
            "workbook": workbook_path,
        }
        print(json.dumps(payload, indent=2))
        sys.exit(3)


def check_workbook_lock(workbook_path: str) -> None:
    """Abort with exit code 2 if Excel lock file or open OS handle is detected."""
    abs_path = os.path.abspath(workbook_path)
    parent_dir = os.path.dirname(abs_path)
    base_name = os.path.basename(abs_path)
    lock_file = os.path.join(parent_dir, f"~${base_name}")

    if os.path.exists(lock_file):
        payload = {
            "status": "DEFERRED_LOCKED",
            "reason": f"Excel lock file present: {lock_file}",
            "workbook": workbook_path,
        }
        print(json.dumps(payload, indent=2))
        sys.exit(2)

    real_path = os.path.realpath(abs_path)
    if os.path.exists(real_path):
        try:
            proc = subprocess.run(
                ["lsof", "-F", "p", "--", real_path],
                capture_output=True,
                text=True,
                timeout=5,
                check=False,
            )
            if proc.returncode == 0 and proc.stdout.strip():
                pids = [
                    line[1:]
                    for line in proc.stdout.splitlines()
                    if line.startswith("p")
                ]
                payload = {
                    "status": "DEFERRED_LOCKED",
                    "reason": f"Workbook currently open by process PID(s): {', '.join(pids)}",
                    "workbook": workbook_path,
                }
                print(json.dumps(payload, indent=2))
                sys.exit(2)
        except (FileNotFoundError, subprocess.TimeoutExpired):
            pass


def create_backup(workbook_path: str, backups_dir: str, max_backups: int) -> str:
    """Create a timestamped backup and prune this script's oldest backups beyond max_backups.

    Only `<stem>.backup.<timestamp>.xlsx` files are pruned: the folder also holds the
    read-only Old Master workbook and hand-made snapshots, which must never be deleted.
    """
    os.makedirs(backups_dir, exist_ok=True)
    stem = Path(workbook_path).stem
    ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    backup_name = f"{stem}.backup.{ts}.xlsx"
    backup_path = os.path.join(backups_dir, backup_name)
    shutil.copy2(workbook_path, backup_path)

    own_backup = re.compile(re.escape(stem) + r"\.backup\.\d{8}_\d{6}(_\d{6})?\.xlsx")
    backups = sorted(
        (
            os.path.join(backups_dir, f)
            for f in os.listdir(backups_dir)
            if own_backup.fullmatch(f)
        ),
        # By the timestamp in the name: copy2 keeps the workbook's older mtime.
    )
    while len(backups) > max_backups:
        oldest = backups.pop(0)
        try:
            os.remove(oldest)
        except OSError:
            pass
    return backup_path


def _formula_texts(root: ET.Element) -> list[str]:
    return [
        el.text
        for el in root.iter()
        if (el.tag.endswith("}f") or el.tag == "f") and el.text
    ]


def extract_chart_formulas(xlsx_path: str) -> dict[str, list[str]]:
    """Read <f> formula texts from xl/charts/chart*.xml."""
    result: dict[str, list[str]] = {}
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        for name in sorted(zf.namelist()):
            if name.startswith("xl/charts/chart") and name.endswith(".xml"):
                result[name] = _formula_texts(ET.fromstring(zf.read(name)))
    return result


def chart_source_warnings(expected_charts: dict[str, list[str]]) -> list[str]:
    """Flag dashboard charts that are missing or already broken in the source workbook."""
    warnings: list[str] = []
    for part in DASHBOARD_CHART_PARTS:
        if part not in expected_charts:
            warnings.append(
                f"Chart integrity: {part} ({DASHBOARD_SHEET}) not present in source workbook."
            )
            continue
        missing = [f for f in REQUIRED_CHART_FORMULAS if f not in expected_charts[part]]
        if missing:
            warnings.append(
                f"Chart integrity: {part} missing required references {missing} in source workbook."
            )
    return warnings


def index_table_parts(zf: zipfile.ZipFile) -> dict[str, tuple[str, ET.Element]]:
    """Index every xl/tables/table*.xml part by its root ``name`` attribute."""
    indexed: dict[str, tuple[str, ET.Element]] = {}
    for part in sorted(zf.namelist()):
        if not TABLE_PART_RE.match(part):
            continue
        root = ET.fromstring(zf.read(part))
        tname = root.attrib.get("name") or root.attrib.get("displayName")
        if not tname:
            raise ValueError(f"{part} has no table name attribute.")
        if tname in indexed:
            raise ValueError(
                f"Duplicate table name {tname!r} in {indexed[tname][0]} and {part}."
            )
        indexed[tname] = (part, root)
    return indexed


def ensure_category_validation(
    ws, budget_sheet: str, validation_sqref: str
) -> None:
    """Ensure category dropdown DataValidation exists on the tracker sheet.

    Microsoft Excel rewrites cross-sheet list validations into ``x14:dataValidation``
    extensions on save, which openpyxl strips when loading. Re-attaching the standard
    list validation keeps dropdowns working across Excel <-> openpyxl round-trips.
    """
    existing = [
        rng for dv in ws.data_validations.dataValidation for rng in _sqref_ranges(dv)
    ]
    if validation_sqref in existing:
        return
    dv = DataValidation(
        type="list",
        formula1=f"'{budget_sheet}'!$O$3:$O$13",
        allow_blank=True,
    )
    dv.add(validation_sqref)
    ws.add_data_validation(dv)


def _sqref_ranges(dv) -> list[str]:
    return str(dv.sqref).split()


def verify_written_workbook(
    tmp_path: str,
    expected_tables: dict[str, dict[str, str]],
    expected_charts: dict[str, list[str]],
    validation_sqref: str,
) -> None:
    """Reload saved workbook and verify every modified tracker table, DV, and chart.

    ``expected_tables`` maps year -> {"tracker_sheet", "table_name", "ref"}.
    """
    wb = openpyxl.load_workbook(tmp_path, data_only=False)
    for year_str, exp in expected_tables.items():
        sheet = exp["tracker_sheet"]
        tname = exp["table_name"]
        ref = exp["ref"]
        if sheet not in wb.sheetnames:
            raise ValueError(f"Missing worksheet {sheet!r} after save ({year_str}).")
        ws = wb[sheet]
        if tname not in ws.tables:
            raise ValueError(f"Missing table {tname!r} on {sheet!r} after save.")
        tbl = ws.tables[tname]
        if tbl.ref != ref:
            raise ValueError(
                f"Table {tname} ref mismatch: expected {ref}, got {tbl.ref}"
            )
        if tbl.autoFilter and tbl.autoFilter.ref != ref:
            raise ValueError(
                f"Table {tname} autoFilter ref mismatch: expected {ref}, got {tbl.autoFilter.ref}"
            )
        dv_ranges = [
            rng for dv in ws.data_validations.dataValidation for rng in _sqref_ranges(dv)
        ]
        if validation_sqref not in dv_ranges:
            raise ValueError(
                f"DataValidation {validation_sqref} missing on {sheet!r} after save: {dv_ranges}"
            )

    with zipfile.ZipFile(tmp_path, "r") as zf:
        names = set(zf.namelist())
        tables_by_name = index_table_parts(zf)
        for exp in expected_tables.values():
            tname = exp["table_name"]
            if tname not in tables_by_name:
                raise ValueError(
                    f"No xl/tables/table*.xml part named {tname!r} in workbook archive "
                    f"(found {sorted(tables_by_name)})."
                )
            part, table_root = tables_by_name[tname]
            if table_root.attrib.get("ref") != exp["ref"]:
                raise ValueError(
                    f"{part} ({tname}) ref attribute mismatch: expected {exp['ref']}, "
                    f"got {table_root.attrib.get('ref')}"
                )
            cols = [
                el
                for el in table_root.iter()
                if el.tag.endswith("}tableColumn") or el.tag == "tableColumn"
            ]
            if len(cols) != NUM_COLS:
                raise ValueError(
                    f"{part} ({tname}): expected {NUM_COLS} tableColumn elements, found {len(cols)}"
                )

        for chart_name, expected_fs in expected_charts.items():
            if chart_name not in names:
                raise ValueError(f"Chart XML {chart_name} stripped during save!")
            actual_fs = _formula_texts(ET.fromstring(zf.read(chart_name)))
            if actual_fs != expected_fs:
                raise ValueError(
                    f"Chart {chart_name} formulas altered: expected {expected_fs}, got {actual_fs}"
                )


def parse_amount(raw_val) -> float | None:
    if raw_val is None or isinstance(raw_val, bool):
        return None
    if isinstance(raw_val, (int, float)):
        val = float(raw_val)
    elif isinstance(raw_val, str):
        cleaned = raw_val.strip().replace("$", "").replace(",", "")
        if not cleaned:
            return None
        try:
            val = float(cleaned)
        except ValueError:
            return None
    else:
        return None
    if math.isnan(val) or math.isinf(val):
        return None
    return round(val, 2)


def parse_purchase_date(raw_date, tz_name: str) -> tuple[date | None, str | None]:
    if raw_date is None or (isinstance(raw_date, str) and not raw_date.strip()):
        today = datetime.now(ZoneInfo(tz_name)).date()
        return today, "Defaulted missing date to today"
    if isinstance(raw_date, datetime):
        return raw_date.date(), None
    if isinstance(raw_date, date):
        return raw_date, None
    if isinstance(raw_date, str):
        parsed = _parse_date_text(raw_date)
        if parsed is not None:
            return parsed, None
    return None, f"Invalid date format: {raw_date!r}"


def _parse_date_text(text: str) -> date | None:
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(text.strip(), fmt).date()
        except ValueError:
            continue
    return None


def normalize_merchant(merchant: str) -> str:
    return re.sub(r"\s+", " ", (merchant or "").strip().lower())


def is_row_empty(ws, row_idx: int) -> bool:
    return all(ws.cell(row_idx, c).value in (None, "") for c in (1, 2, 4, 7))


def _row_date_str(dt_val) -> str:
    if isinstance(dt_val, datetime):
        return dt_val.date().isoformat()
    if isinstance(dt_val, date):
        return dt_val.isoformat()
    if dt_val is not None:
        text = str(dt_val).strip()
        parsed = _parse_date_text(text)
        return parsed.isoformat() if parsed is not None else text[:10]
    return ""


def find_existing_rows(
    ws, first_data_row: int = FIRST_DATA_ROW
) -> tuple[int, set[str], set[tuple[str, str, float]]]:
    """Scan tracker rows >= first_data_row for last populated row, entry_ids, and soft-dup keys."""
    existing_ids: set[str] = set()
    existing_sigs: set[tuple[str, str, float]] = set()
    last_populated = first_data_row - 1

    for r in range(first_data_row, ws.max_row + 1):
        if is_row_empty(ws, r):
            continue
        last_populated = r
        eid = ws.cell(r, 1).value
        if eid is not None and str(eid).strip():
            existing_ids.add(str(eid).strip())

        dt_str = _row_date_str(ws.cell(r, 2).value)
        merch = normalize_merchant(str(ws.cell(r, 4).value or ""))
        amt = parse_amount(ws.cell(r, 7).value)
        if dt_str and merch and amt is not None:
            existing_sigs.add((dt_str, merch, round(amt, 2)))

    return last_populated, existing_ids, existing_sigs


def capture_row_styles(ws, template_row: int) -> list[dict]:
    styles = []
    for c in range(1, NUM_COLS + 1):
        cell = ws.cell(template_row, c)
        styles.append(
            {
                "font": copy(cell.font),
                "fill": copy(cell.fill),
                "border": copy(cell.border),
                "alignment": copy(cell.alignment),
                "number_format": cell.number_format,
            }
        )
    return styles


def apply_row_styles(ws, row_idx: int, styles: list[dict]) -> None:
    for c in range(1, NUM_COLS + 1):
        cell = ws.cell(row_idx, c)
        st = styles[c - 1]
        cell.font = copy(st["font"])
        cell.fill = copy(st["fill"])
        cell.border = copy(st["border"])
        cell.alignment = copy(st["alignment"])
        cell.number_format = st["number_format"]


def load_tracker_states(wb, layout: Layout) -> dict[str, dict]:
    """Scan every configured year's tracker sheet that exists in the workbook."""
    states: dict[str, dict] = {}
    for year_str, spec in layout.years.items():
        if spec["tracker_sheet"] not in wb.sheetnames:
            continue
        ws = wb[spec["tracker_sheet"]]
        last_populated, ids, sigs = find_existing_rows(ws, layout.first_data_row)
        states[year_str] = {
            "year": year_str,
            **spec,
            "ws": ws,
            "has_table": spec["table_name"] in ws.tables,
            "last_populated": last_populated,
            "ids": ids,
            "sigs": sigs,
            "entries": [],
        }
    return states


def compute_snapshot(
    wb,
    active_month: str,
    config: dict,
    layout: Layout,
    extra_rows: list[dict] | None = None,
) -> tuple[list[dict], list[dict], dict]:
    """Compute MTD spend per category, remaining, % used, status, and alerts.

    Caps come from ``Budget+Expenses {year}!P3:P13`` and transactions from
    ``Purchase Tracker {year}`` (rows >= first data row), where ``year`` is the
    active month's year. Missing sheets are reported (never coerced to $0).
    """
    snapshot_year = active_month[:4]
    spec = layout.years.get(snapshot_year) or default_year_spec(snapshot_year)
    budget_sheet = spec["budget_sheet"]
    tracker_sheet = spec["tracker_sheet"]

    categories: list[str] = config["categories"]
    watch_pct = float(config.get("alert_thresholds", {}).get("watch_pct", 0.8))
    over_pct = float(config.get("alert_thresholds", {}).get("over_pct", 1.0))

    budget_ws = wb[budget_sheet] if budget_sheet in wb.sheetnames else None
    tracker_ws = wb[tracker_sheet] if tracker_sheet in wb.sheetnames else None
    data_gaps: list[str] = []
    if budget_ws is None:
        data_gaps.append(f"Budget sheet {budget_sheet!r} missing; caps unavailable.")
    if tracker_ws is None:
        data_gaps.append(
            f"Tracker sheet {tracker_sheet!r} missing; MTD spend unavailable."
        )

    totals: dict[str, float] = {cat: 0.0 for cat in categories}
    unreviewed_count = 0

    if tracker_ws is not None:
        unreadable_rows: list[int] = []
        for r in range(layout.first_data_row, tracker_ws.max_row + 1):
            if is_row_empty(tracker_ws, r):
                continue
            row_date = _row_date_str(tracker_ws.cell(r, 2).value)
            if _parse_date_text(row_date) is None:
                unreadable_rows.append(r)
                continue
            if row_date[:7] != active_month:
                continue
            amt = parse_amount(tracker_ws.cell(r, 7).value)
            if amt is None:
                unreadable_rows.append(r)
                continue
            cat = str(tracker_ws.cell(r, 5).value or "Unreviewed").strip()
            if cat not in totals:
                cat = "Unreviewed"
            totals[cat] = round(totals[cat] + amt, 2)
            if cat == "Unreviewed":
                unreviewed_count += 1
        if unreadable_rows:
            data_gaps.append(
                f"{tracker_sheet} row(s) {', '.join(map(str, unreadable_rows))}: the date or "
                "amount is missing, text or a formula, so they are not counted."
            )

    if extra_rows:
        for item in extra_rows:
            if str(item.get("date", ""))[:7] != active_month:
                continue
            cat = item["category"] if item["category"] in totals else "Unreviewed"
            totals[cat] = round(totals[cat] + float(item["amount"]), 2)
            if cat == "Unreviewed":
                unreviewed_count += 1

    has_tracker_data = tracker_ws is not None

    snapshot_rows: list[dict] = []
    alerts: list[dict] = []

    for idx, cat in enumerate(categories):
        cap = None
        if budget_ws is not None:
            cap = parse_amount(
                budget_ws.cell(BUDGET_CAP_FIRST_ROW + idx, BUDGET_CAP_COL).value
            )
            if cap is not None and cap <= 0:
                cap = None
        mtd = round(totals[cat], 2) if has_tracker_data else None

        if mtd is None:
            remaining = None
            pct_used = None
            status = f"NO DATA (missing {tracker_sheet})"
        elif cat == "Unreviewed":
            remaining = None
            pct_used = None
            status = (
                f"NEEDS REVIEW ({unreviewed_count})"
                if unreviewed_count > 0
                else "Clear"
            )
            if unreviewed_count > 0:
                alerts.append(
                    {
                        "level": "UNREVIEWED",
                        "category": cat,
                        "count": unreviewed_count,
                        "mtd_spent": mtd,
                    }
                )
        elif cap is None:
            remaining = None
            pct_used = None
            status = "Tracked (SE)" if cat == "SE / Business Expense" else "Set Cap"
        else:
            remaining = round(cap - mtd, 2)
            pct_used = round(mtd / cap, 4)
            if pct_used >= over_pct:
                status = "OVER BUDGET"
                alerts.append(
                    {
                        "level": "OVER_BUDGET",
                        "category": cat,
                        "pct_used": pct_used,
                        "mtd_spent": mtd,
                        "cap": cap,
                    }
                )
            elif pct_used >= watch_pct:
                status = "WATCH (>=80%)"
                alerts.append(
                    {
                        "level": "WATCH",
                        "category": cat,
                        "pct_used": pct_used,
                        "mtd_spent": mtd,
                        "cap": cap,
                    }
                )
            else:
                status = "ON TRACK"

        snapshot_rows.append(
            {
                "category": cat,
                "cap": cap,
                "mtd_spent": mtd,
                "remaining": remaining,
                "pct_used": pct_used,
                "status": status,
            }
        )

    def _sum(vals: list[float | None]) -> float | None:
        present = [v for v in vals if v is not None]
        return round(sum(present), 2) if present else None

    personal_caps = [r["cap"] for r in snapshot_rows[:9] if r["cap"] is not None]
    total_caps = [r["cap"] for r in snapshot_rows[:10] if r["cap"] is not None]

    summary = {
        "active_month": active_month,
        "snapshot_year": snapshot_year,
        "budget_sheet": budget_sheet,
        "tracker_sheet": tracker_sheet,
        "unreviewed_count": unreviewed_count,
        "personal_variable_cap": round(sum(personal_caps), 2) if personal_caps else 0.0,
        "personal_variable_mtd": _sum([r["mtd_spent"] for r in snapshot_rows[:9]]),
        "total_cap": round(sum(total_caps), 2) if total_caps else 0.0,
        "total_mtd": _sum([r["mtd_spent"] for r in snapshot_rows]),
        "data_gaps": data_gaps,
    }
    return snapshot_rows, alerts, summary


def load_input_purchases(input_arg: str) -> list[dict]:
    if input_arg == "-":
        raw = sys.stdin.read()
    else:
        with open(input_arg, "r", encoding="utf-8") as f:
            raw = f.read()
    data = json.loads(raw)
    if isinstance(data, list):
        return data
    if isinstance(data, dict) and isinstance(data.get("purchases"), list):
        return data["purchases"]
    raise ValueError("Input JSON must be a list or an object with a 'purchases' list.")


def emit_json(payload: dict, output_path: str | None) -> None:
    rendered = json.dumps(payload, indent=2)
    if output_path:
        with open(output_path, "w", encoding="utf-8") as f:
            f.write(rendered + "\n")
    print(rendered)


def clean_entries(committed: list[dict]) -> list[dict]:
    return [{k: v for k, v in c.items() if not k.startswith("_")} for c in committed]


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Log validated purchases to the configured editable budget Excel workbook"
    )
    parser.add_argument(
        "--input",
        help="Path to JSON file (or '-' for stdin) containing purchases array or {'purchases': [...]}",
    )
    parser.add_argument(
        "--output",
        default="",
        help="Optional path to also write result JSON (avoids shell '>' redirection)",
    )
    parser.add_argument(
        "--workbook",
        help="Target Excel workbook path (defaults to config.json workbook_path)",
    )
    parser.add_argument(
        "--month",
        help="Active month override YYYY-MM for snapshot (defaults to current month in America/New_York)",
    )
    parser.add_argument(
        "--config",
        default=str(DEFAULT_CONFIG_PATH),
        help="Path to config.json",
    )
    parser.add_argument(
        "--backups-dir",
        help="Override backups directory (defaults to config.json backups_dir for default workbook)",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Validate and compute projected snapshot without writing workbook or backup",
    )
    parser.add_argument(
        "--snapshot-only",
        action="store_true",
        help="Compute live budget snapshot from workbook without writing",
    )
    parser.add_argument(
        "--recategorize",
        help="Path to JSON file (or '-' for stdin) with list of {'entry_id', 'category'} updates",
    )
    args = parser.parse_args()

    config = load_config(Path(args.config))
    layout = resolve_layout(config)
    workbook_path = args.workbook or config["workbook_path"]
    tz_name = config.get("timezone", "America/New_York")
    active_month = args.month or datetime.now(ZoneInfo(tz_name)).strftime("%Y-%m")

    # Guard 1: Master protection (exit code 3)
    check_master_protection(workbook_path, config)

    if not MONTH_RE.match(active_month):
        parser.error(f"--month must be YYYY-MM, got {active_month!r}.")
    if sum(bool(x) for x in (args.snapshot_only, args.input, args.recategorize)) != 1:
        parser.error("Provide exactly one of --input, --recategorize, or --snapshot-only.")

    # Guard 2: Lock check before any write operation (exit code 2)
    if not args.snapshot_only and not args.dry_run:
        check_workbook_lock(workbook_path)

    if args.recategorize:
        if args.recategorize == "-":
            raw_updates = json.loads(sys.stdin.read())
        else:
            with open(args.recategorize, "r", encoding="utf-8") as f:
                raw_updates = json.load(f)
        if isinstance(raw_updates, dict) and isinstance(raw_updates.get("updates"), list):
            updates_list = raw_updates["updates"]
        elif isinstance(raw_updates, list):
            updates_list = raw_updates
        else:
            raise ValueError(
                "Recategorize JSON must be a list or {'updates': [{'entry_id', 'category'}, ...]}."
            )

        valid_categories = set(config["categories"])
        wb = openpyxl.load_workbook(workbook_path, data_only=False)
        states = load_tracker_states(wb, layout)

        row_index: dict[str, tuple[str, int]] = {}
        for year_str, st in states.items():
            ws = st["ws"]
            for r in range(layout.first_data_row, ws.max_row + 1):
                if is_row_empty(ws, r):
                    continue
                eid = str(ws.cell(r, 1).value or "").strip()
                if eid:
                    row_index[eid] = (year_str, r)

        updated: list[dict] = []
        not_found: list[str] = []
        invalid_updates: list[dict] = []
        touched_years: set[str] = set()

        for upd in updates_list:
            if not isinstance(upd, dict):
                invalid_updates.append({"item": upd, "reason": "invalid_update_type"})
                continue
            eid = str(upd.get("entry_id") or "").strip()
            new_cat = str(upd.get("category") or "").strip()
            if not eid or new_cat not in valid_categories:
                invalid_updates.append(
                    {"entry_id": eid, "category": new_cat, "reason": "invalid_entry_id_or_category"}
                )
                continue
            if eid not in row_index:
                not_found.append(eid)
                continue
            year_str, r = row_index[eid]
            ws = states[year_str]["ws"]
            old_cat = str(ws.cell(r, 5).value or "").strip()
            if old_cat == new_cat:
                continue
            ws.cell(r, 5).value = new_cat
            touched_years.add(year_str)
            updated.append(
                {
                    "entry_id": eid,
                    "year": year_str,
                    "sheet": states[year_str]["tracker_sheet"],
                    "row": r,
                    "merchant": str(ws.cell(r, 4).value or "").strip(),
                    "old_category": old_cat,
                    "new_category": new_cat,
                }
            )

        if args.dry_run or not updated:
            snapshot_rows, alerts, summary = compute_snapshot(
                wb, active_month, config, layout
            )
            emit_json(
                {
                    "status": "DRY_RUN" if args.dry_run else "NO_CHANGES",
                    "workbook": workbook_path,
                    "active_month": active_month,
                    "updated": updated,
                    "not_found": not_found,
                    "invalid_updates": invalid_updates,
                    "warnings": list(summary["data_gaps"]),
                    "backup_path": None,
                    "snapshot": snapshot_rows,
                    "alerts": alerts,
                    "summary": summary,
                },
                args.output,
            )
            return 0

        if args.backups_dir:
            backups_dir = args.backups_dir
        elif os.path.realpath(workbook_path) == os.path.realpath(config["workbook_path"]):
            backups_dir = config["backups_dir"]
        else:
            backups_dir = os.path.join(
                os.path.dirname(os.path.abspath(workbook_path)), "backups"
            )

        expected_charts = extract_chart_formulas(workbook_path)
        recat_warnings = chart_source_warnings(expected_charts)
        backup_path = create_backup(
            workbook_path, backups_dir, int(config.get("max_backups", 30))
        )

        expected_tables: dict[str, dict[str, str]] = {}
        for year_str in sorted(touched_years):
            st = states[year_str]
            ws = st["ws"]
            ensure_category_validation(ws, st["budget_sheet"], layout.validation_sqref)
            tbl = ws.tables[st["table_name"]]
            expected_tables[year_str] = {
                "tracker_sheet": st["tracker_sheet"],
                "table_name": st["table_name"],
                "ref": tbl.ref,
            }

        wb_dir = os.path.dirname(os.path.abspath(workbook_path))
        fd, tmp_path = tempfile.mkstemp(dir=wb_dir, prefix=".tmp_budget_", suffix=".xlsx")
        os.close(fd)
        try:
            wb.save(tmp_path)
            verify_written_workbook(
                tmp_path, expected_tables, expected_charts, layout.validation_sqref
            )
            os.replace(tmp_path, workbook_path)
        except Exception:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
            raise

        snapshot_rows, alerts, summary = compute_snapshot(
            wb, active_month, config, layout
        )
        emit_json(
            {
                "status": "OK",
                "workbook": workbook_path,
                "active_month": active_month,
                "updated": updated,
                "not_found": not_found,
                "invalid_updates": invalid_updates,
                "warnings": recat_warnings + summary["data_gaps"],
                "backup_path": backup_path,
                "table_refs": {y: exp["ref"] for y, exp in expected_tables.items()},
                "snapshot": snapshot_rows,
                "alerts": alerts,
                "summary": summary,
            },
            args.output,
        )
        return 0

    if args.snapshot_only:
        wb = openpyxl.load_workbook(workbook_path, data_only=False)
        snapshot_rows, alerts, summary = compute_snapshot(
            wb, active_month, config, layout
        )
        emit_json(
            {
                "status": "SNAPSHOT_ONLY",
                "workbook": workbook_path,
                "active_month": active_month,
                "committed": [],
                "skipped_duplicates": [],
                "held_items": [],
                "warnings": list(summary["data_gaps"]),
                "backup_path": None,
                "snapshot": snapshot_rows,
                "alerts": alerts,
                "summary": summary,
            },
            args.output,
        )
        return 0

    raw_purchases = load_input_purchases(args.input)
    wb = openpyxl.load_workbook(workbook_path, data_only=False)
    states = load_tracker_states(wb, layout)

    # entry_id dedup spans every tracker sheet; soft-dup is per target year.
    all_ids: set[str] = set()
    for st in states.values():
        all_ids |= st["ids"]

    valid_categories = set(config["categories"])
    valid_payment_methods = set(config.get("payment_methods", []))

    committed: list[dict] = []
    skipped_duplicates: list[dict] = []
    held_items: list[dict] = []
    warnings: list[str] = []

    for item in raw_purchases:
        if not isinstance(item, dict):
            held_items.append({"item": item, "reason": "invalid_item_type"})
            continue

        amount = parse_amount(item.get("amount"))
        if amount is None:
            held_items.append(
                {
                    "item": item,
                    "reason": "missing_or_invalid_amount",
                }
            )
            continue

        dt_obj, dt_note = parse_purchase_date(item.get("date"), tz_name)
        if dt_obj is None:
            held_items.append(
                {
                    "item": item,
                    "reason": dt_note or "invalid_date",
                }
            )
            continue

        year_str = str(dt_obj.year)
        state = states.get(year_str)
        if year_str not in layout.years or state is None:
            held_items.append(
                {
                    "item": item,
                    "reason": f"unsupported_year_{dt_obj.year}",
                }
            )
            continue
        if not state["has_table"]:
            held_items.append(
                {
                    "item": item,
                    "reason": f"missing_table_{state['table_name']}",
                }
            )
            warnings.append(
                f"Tracker {state['tracker_sheet']!r} has no Excel Table {state['table_name']!r}; held purchase."
            )
            continue

        merchant = str(item.get("merchant") or "").strip() or "Unknown Merchant"
        description = str(item.get("description") or "").strip()
        raw_eid = str(item.get("entry_id") or "").strip()
        entry_id = raw_eid or make_deterministic_entry_id(
            dt_obj.isoformat(), merchant, f"{amount:.2f}", description
        )

        if entry_id in all_ids:
            skipped_duplicates.append(
                {
                    "entry_id": entry_id,
                    "date": dt_obj.isoformat(),
                    "merchant": merchant,
                    "amount": amount,
                    "reason": "duplicate_entry_id",
                }
            )
            continue

        notes_parts: list[str] = []
        raw_notes = str(item.get("notes") or "").strip()
        if raw_notes:
            notes_parts.append(raw_notes)
        if dt_note:
            notes_parts.append(dt_note)

        raw_cat = str(item.get("category") or "").strip()
        confidence = str(item.get("confidence") or "high").strip().lower()
        if not raw_cat or raw_cat not in valid_categories:
            category = "Unreviewed"
            notes_parts.append(
                f"Coerced invalid/missing category {raw_cat!r} to Unreviewed"
            )
        # Gemini sometimes runs on after the last field: "low Let me know if ...".
        elif re.match(r"low\b", confidence):
            category = "Unreviewed"
            notes_parts.append("Low confidence; needs review")
        else:
            category = raw_cat

        raw_pm = str(item.get("payment_method") or "").strip()
        if not raw_pm:
            payment_method = "Unspecified"
        elif valid_payment_methods and raw_pm not in valid_payment_methods:
            payment_method = raw_pm
            warnings.append(
                f"Entry {entry_id} uses non-standard payment_method {raw_pm!r}."
            )
        else:
            payment_method = raw_pm

        sig = (dt_obj.isoformat(), normalize_merchant(merchant), round(amount, 2))
        if sig in state["sigs"]:
            warnings.append(
                f"Potential soft-duplicate: {entry_id} ({dt_obj.isoformat()}, {merchant}, ${amount:.2f}) matches an existing row in {state['tracker_sheet']}."
            )

        all_ids.add(entry_id)
        state["sigs"].add(sig)

        entry = {
            "entry_id": entry_id,
            "date": dt_obj.isoformat(),
            "_date_obj": dt_obj,
            "merchant": merchant,
            "category": category,
            "description": description,
            "amount": amount,
            "payment_method": payment_method,
            "notes": "; ".join(notes_parts),
            "confidence": confidence,
            "year": year_str,
            "sheet": state["tracker_sheet"],
        }
        committed.append(entry)
        state["entries"].append(entry)

    if args.dry_run or not committed:
        snapshot_rows, alerts, summary = compute_snapshot(
            wb, active_month, config, layout, extra_rows=committed
        )
        emit_json(
            {
                "status": "DRY_RUN" if args.dry_run else "NO_CHANGES",
                "workbook": workbook_path,
                "active_month": active_month,
                "committed": clean_entries(committed),
                "skipped_duplicates": skipped_duplicates,
                "held_items": held_items,
                "warnings": warnings + summary["data_gaps"],
                "backup_path": None,
                "snapshot": snapshot_rows,
                "alerts": alerts,
                "summary": summary,
            },
            args.output,
        )
        return 0

    # Determine backups_dir: avoid polluting real backups/ when testing on /tmp workbooks
    if args.backups_dir:
        backups_dir = args.backups_dir
    elif os.path.realpath(workbook_path) == os.path.realpath(config["workbook_path"]):
        backups_dir = config["backups_dir"]
    else:
        backups_dir = os.path.join(
            os.path.dirname(os.path.abspath(workbook_path)), "backups"
        )

    expected_charts = extract_chart_formulas(workbook_path)
    warnings.extend(chart_source_warnings(expected_charts))
    backup_path = create_backup(
        workbook_path, backups_dir, int(config.get("max_backups", 30))
    )

    first_row = layout.first_data_row
    expected_tables: dict[str, dict[str, str]] = {}
    for year_str, st in states.items():
        entries = st["entries"]
        if not entries:
            continue
        ws = st["ws"]
        template_styles = capture_row_styles(ws, first_row)
        # Fill the first data row when the tracker is empty, else append after last row.
        next_row = first_row if st["last_populated"] < first_row else st["last_populated"] + 1

        for idx, entry in enumerate(entries):
            r = next_row + idx
            apply_row_styles(ws, r, template_styles)
            ws.cell(r, 1).value = entry["entry_id"]
            ws.cell(r, 2).value = entry["_date_obj"]
            ws.cell(r, 3).value = f'=IF(B{r}="","",TEXT(B{r},"yyyy-mm"))'
            ws.cell(r, 4).value = entry["merchant"]
            ws.cell(r, 5).value = entry["category"]
            ws.cell(r, 6).value = entry["description"]
            ws.cell(r, 7).value = float(entry["amount"])
            ws.cell(r, 8).value = entry["payment_method"]
            ws.cell(r, 9).value = entry["notes"] if entry["notes"] else None
            entry["row"] = r

        tbl = ws.tables[st["table_name"]]
        _, _, _, current_end = range_boundaries(tbl.ref)
        # Never shrink an existing table (it may contain pre-styled blank rows).
        last_row = max(first_row, next_row + len(entries) - 1, current_end or 0)
        new_ref = f"A{layout.header_row}:{LAST_COL_LETTER}{last_row}"
        tbl.ref = new_ref
        if tbl.autoFilter:
            tbl.autoFilter.ref = new_ref
        ensure_category_validation(ws, st["budget_sheet"], layout.validation_sqref)
        expected_tables[year_str] = {
            "tracker_sheet": st["tracker_sheet"],
            "table_name": st["table_name"],
            "ref": new_ref,
        }

    wb_dir = os.path.dirname(os.path.abspath(workbook_path))
    fd, tmp_path = tempfile.mkstemp(dir=wb_dir, prefix=".tmp_budget_", suffix=".xlsx")
    os.close(fd)
    try:
        wb.save(tmp_path)
        verify_written_workbook(
            tmp_path, expected_tables, expected_charts, layout.validation_sqref
        )
        os.replace(tmp_path, workbook_path)
    except Exception:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)
        raise

    snapshot_rows, alerts, summary = compute_snapshot(wb, active_month, config, layout)
    table_refs = {y: exp["ref"] for y, exp in expected_tables.items()}
    active_year = active_month[:4]
    table_ref = table_refs.get(active_year) or next(iter(table_refs.values()))
    emit_json(
        {
            "status": "OK",
            "workbook": workbook_path,
            "active_month": active_month,
            "committed": clean_entries(committed),
            "skipped_duplicates": skipped_duplicates,
            "held_items": held_items,
            "warnings": warnings + summary["data_gaps"],
            "backup_path": backup_path,
            "table_ref": table_ref,
            "table_refs": table_refs,
            "snapshot": snapshot_rows,
            "alerts": alerts,
            "summary": summary,
        },
        args.output,
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
