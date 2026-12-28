#!/usr/bin/env python3
"""Unit and integration tests for the Dynamic Purchase Tracker & Active Budget pipeline.

All tests operate strictly on disposable synthetic copies in /tmp and never touch
any real workbooks.
"""

from __future__ import annotations

from datetime import date, datetime, timedelta
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

import openpyxl
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import range_boundaries
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT_DIR = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT_DIR / "scripts"
CONFIG_PATH = ROOT_DIR / "config.example.json"
LOG_SCRIPT = SCRIPTS_DIR / "log_purchases.py"
PARSER_SCRIPT = SCRIPTS_DIR / "inbox_parser.py"

sys.path.insert(0, str(SCRIPTS_DIR))
import log_purchases as lp  # noqa: E402

DASHBOARD = "Cash Flow Dashboard 2026"
TRACKER = {"2026": "Purchase Tracker 2026", "2027": "Purchase Tracker 2027"}
BUDGET = {"2026": "Budget+Expenses 2026", "2027": "Budget+Expenses 2027"}
TABLE = {"2026": "PurchaseLog2026", "2027": "PurchaseLog2027"}
HEADER_ROW = 2
FIRST_ROW = 3
DV_SQREF = "E3:E5000"
HEADERS = [
    "Entry ID",
    "Date",
    "Month",
    "Merchant",
    "Category",
    "Description",
    "Amount",
    "Payment Method",
    "Notes",
]
CATEGORIES = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))["categories"]
MONTH_FORMULA = '=IF(B{r}="","",TEXT(B{r},"yyyy-mm"))'


def source_is_usable(path: Path) -> bool:
    """True for a yearly-layout workbook whose 2027 tracker is still empty, as the tests expect."""
    if not path.exists():
        return False
    wb = openpyxl.load_workbook(path)
    try:
        if not all(s in wb.sheetnames for s in (*TRACKER.values(), *BUDGET.values())):
            return False
        return lp.find_existing_rows(wb[TRACKER["2027"]], FIRST_ROW)[0] < FIRST_ROW
    finally:
        wb.close()


def build_synthetic_workbook(path: Path) -> None:
    """Generate a workbook honoring the yearly-layout schema contract."""
    wb = openpyxl.Workbook()
    dash = wb.active
    dash.title = DASHBOARD
    dash["A1"] = "Cash Flow Dashboard 2026"
    for r in range(3, 17):
        for c in range(2, 14):
            dash.cell(r, c).value = float(r * 100 + c)
    for anchor in ("A20", "J20"):
        chart = BarChart()
        for row in (3, 6, 13, 16):
            ref = Reference(dash, min_col=2, max_col=13, min_row=row, max_row=row)
            chart.series.append(Series(ref))
        dash.add_chart(chart, anchor)

    header_font = Font(bold=True)
    body_fill = PatternFill("solid", fgColor="FFF2F2F2")
    sample_2026 = [
        ("2026-09-03", "Trader Joe's", "Groceries", 54.10),
        ("2026-09-14", "Shell", "Gas & Transit", 41.00),
        ("2026-10-02", "Blue Bottle", "Dining & Coffee", 6.75),
        ("2026-10-11", "Target", "Shopping & Personal", 88.20),
        ("2026-10-25", "AMC", "Entertainment & Social", 32.00),
        ("2026-11-01", "Whole Foods", "Groceries", 73.45),
        ("2026-11-04", "Equinox", "Health & Fitness", 40.00),
        ("2026-11-09", "Cursor AI", "SE / Business Expense", 20.00),
        ("2026-11-17", "Mystery Vendor", "Unreviewed", 12.00),
        ("2026-11-21", "Sweetgreen", "Dining & Coffee", 16.40),
        ("2026-12-01", "Trader Joe's", "Groceries", 61.30),
        ("2026-12-02", "Delta", "Travel & Vacation", 312.00),
        ("2026-12-04", "Home Depot", "Home & Household", 47.85),
        ("2026-12-06", "Etsy", "Gifts & Misc", 29.99),
    ]

    for year in ("2026", "2027"):
        bws = wb.create_sheet(BUDGET[year])
        bws["O1"] = f"Monthly Budget {year}"
        for col, label in zip("OPQRST", ["Category", "Monthly Cap", "MTD", "Remaining", "% Used", "Status"]):
            bws[f"{col}2"] = label
        caps = [400, 250, 150, 200, 150, 300, 100, 120, 100, None, None]
        for idx, cat in enumerate(CATEGORIES):
            bws.cell(3 + idx, 15).value = cat
            bws.cell(3 + idx, 16).value = caps[idx]
        bws["O14"] = "Total"
        bws["O15"] = "Notes"

        tws = wb.create_sheet(TRACKER[year])
        tws["A1"] = f"Purchase Tracker {year}"
        for c, h in enumerate(HEADERS, start=1):
            tws.cell(HEADER_ROW, c).value = h
            tws.cell(HEADER_ROW, c).font = header_font
        for c in range(1, 10):
            cell = tws.cell(FIRST_ROW, c)
            cell.fill = body_fill
        tws.cell(FIRST_ROW, 2).number_format = "yyyy-mm-dd"
        tws.cell(FIRST_ROW, 7).number_format = '"$"#,##0.00'

        rows = sample_2026 if year == "2026" else []
        for i, (d, merch, cat, amt) in enumerate(rows):
            r = FIRST_ROW + i
            for c in range(1, 10):
                tws.cell(r, c).fill = body_fill
            tws.cell(r, 1).value = f"PL-{d.replace('-', '')}-s{i:03d}"
            tws.cell(r, 2).value = datetime.strptime(d, "%Y-%m-%d")
            tws.cell(r, 2).number_format = "yyyy-mm-dd"
            tws.cell(r, 3).value = MONTH_FORMULA.format(r=r)
            tws.cell(r, 4).value = merch
            tws.cell(r, 5).value = cat
            tws.cell(r, 6).value = "seed"
            tws.cell(r, 7).value = amt
            tws.cell(r, 7).number_format = '"$"#,##0.00'
            tws.cell(r, 8).value = "Primary Card"
        if not rows:
            tws.cell(FIRST_ROW, 3).value = MONTH_FORMULA.format(r=FIRST_ROW)

        last = FIRST_ROW + max(len(rows), 1) - 1
        ref = f"A{HEADER_ROW}:I{last}"
        table = Table(name=TABLE[year], displayName=TABLE[year], ref=ref)
        table.autoFilter = AutoFilter(ref=ref)
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        tws.add_table(table)

        dv = DataValidation(
            type="list",
            formula1=f"'{BUDGET[year]}'!$O$3:$O$13",
            allow_blank=True,
        )
        dv.add(DV_SQREF)
        tws.add_data_validation(dv)

    for year in ("2026", "2027"):
        ws = wb.create_sheet(f"Taxes+Earnings {year}")
        ws["A1"] = f"Taxes & Earnings {year}"

    wb.save(path)


def chart_formulas(xlsx_path: Path) -> dict[str, list[str]]:
    out: dict[str, list[str]] = {}
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        for name in sorted(zf.namelist()):
            if name.startswith("xl/charts/chart") and name.endswith(".xml"):
                root = ET.fromstring(zf.read(name))
                out[name] = [el.text for el in root.iter() if el.tag.endswith("}f") and el.text]
    return out


def table_parts_by_name(xlsx_path: Path) -> dict[str, ET.Element]:
    out: dict[str, ET.Element] = {}
    with zipfile.ZipFile(xlsx_path, "r") as zf:
        for name in zf.namelist():
            if name.startswith("xl/tables/table") and name.endswith(".xml"):
                root = ET.fromstring(zf.read(name))
                out[root.attrib.get("name")] = root
    return out


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


class TestBudgetPipeline(unittest.TestCase):
    fixture_path: Path
    fixture_kind: str
    _fixture_dir: tempfile.TemporaryDirectory

    @classmethod
    def setUpClass(cls) -> None:
        cls._fixture_dir = tempfile.TemporaryDirectory(dir="/tmp", prefix="budget_fixture_")
        fixture_dir = Path(cls._fixture_dir.name)
        cls.fixture_path = fixture_dir / "synthetic.xlsx"
        build_synthetic_workbook(cls.fixture_path)
        cls.fixture_kind = "synthetic"
        print(f"\n[fixture] {cls.fixture_kind}: {cls.fixture_path}", file=sys.stderr)

    @classmethod
    def tearDownClass(cls) -> None:
        cls._fixture_dir.cleanup()

    def setUp(self) -> None:
        self.tmpdir = tempfile.TemporaryDirectory(dir="/tmp", prefix="budget_qa_")
        self.tmp_path = Path(self.tmpdir.name)
        self.wb_path = self.tmp_path / "test_budget.xlsx"
        self.backups_dir = self.tmp_path / "backups"
        shutil.copy2(self.fixture_path, self.wb_path)

    def tearDown(self) -> None:
        self.tmpdir.cleanup()

    def _run_log(
        self,
        purchases: list[dict],
        extra_args: list[str] | None = None,
        month: str = "2026-11",
        config: Path | None = None,
    ) -> subprocess.CompletedProcess:
        in_file = self.tmp_path / "input.json"
        in_file.write_text(json.dumps({"purchases": purchases}), encoding="utf-8")
        cmd = [
            sys.executable,
            str(LOG_SCRIPT),
            "--input",
            str(in_file),
            "--workbook",
            str(self.wb_path),
            "--backups-dir",
            str(self.backups_dir),
            "--month",
            month,
            "--config",
            str(config if config is not None else CONFIG_PATH),
        ]
        if extra_args:
            cmd.extend(extra_args)
        return subprocess.run(cmd, capture_output=True, text=True, check=False)

    def _run_snapshot(self, month: str) -> dict:
        proc = subprocess.run(
            [
                sys.executable,
                str(LOG_SCRIPT),
                "--snapshot-only",
                "--config",
                str(CONFIG_PATH),
                "--workbook",
                str(self.wb_path),
                "--month",
                month,
            ],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(proc.returncode, 0, msg=proc.stderr + proc.stdout)
        return json.loads(proc.stdout)

    def _tracker_state(self, year: str) -> tuple[int, int]:
        """Return (expected next write row, current table end row) for a year's tracker."""
        wb = openpyxl.load_workbook(self.wb_path)
        ws = wb[TRACKER[year]]
        last_populated, _, _ = lp.find_existing_rows(ws, FIRST_ROW)
        _, _, _, table_end = range_boundaries(ws.tables[TABLE[year]].ref)
        next_row = FIRST_ROW if last_populated < FIRST_ROW else last_populated + 1
        return next_row, table_end

    def _set_caps(self, year: str, caps: dict[str, float]) -> None:
        wb = openpyxl.load_workbook(self.wb_path)
        ws = wb[BUDGET[year]]
        for cat, cap in caps.items():
            ws.cell(3 + CATEGORIES.index(cat), 16).value = cap
        wb.save(self.wb_path)

    def _assert_table(self, year: str, expected_ref: str) -> None:
        wb = openpyxl.load_workbook(self.wb_path)
        ws = wb[TRACKER[year]]
        tbl = ws.tables[TABLE[year]]
        self.assertEqual(tbl.ref, expected_ref)
        if tbl.autoFilter:
            self.assertEqual(tbl.autoFilter.ref, expected_ref)
        dv_ranges = [rng for dv in ws.data_validations.dataValidation for rng in str(dv.sqref).split()]
        self.assertIn(DV_SQREF, dv_ranges)
        parts = table_parts_by_name(self.wb_path)
        self.assertIn(TABLE[year], parts)
        self.assertEqual(parts[TABLE[year]].attrib.get("ref"), expected_ref)
        cols = [el for el in parts[TABLE[year]].iter() if el.tag.endswith("}tableColumn")]
        self.assertEqual(len(cols), 9)

    def _assert_charts_intact(self, before: dict[str, list[str]]) -> None:
        after = chart_formulas(self.wb_path)
        for part in ("xl/charts/chart1.xml", "xl/charts/chart2.xml"):
            self.assertIn(part, after)
            for req in lp.REQUIRED_CHART_FORMULAS:
                self.assertIn(req, after[part])
        self.assertEqual(before, after)

    @staticmethod
    def _snap(out: dict, cat: str) -> dict:
        return next(r for r in out["snapshot"] if r["category"] == cat)

    def test_00_fixture_matches_schema_contract(self) -> None:
        wb = openpyxl.load_workbook(self.wb_path)
        for year in ("2026", "2027"):
            self.assertIn(BUDGET[year], wb.sheetnames)
            ws = wb[TRACKER[year]]
            self.assertIn(TABLE[year], ws.tables)
            self.assertEqual(ws.cell(HEADER_ROW, 1).value is not None, True)
            self.assertNotIn("PurchaseLog", wb[BUDGET[year]].tables)
        self.assertIn(DASHBOARD, wb.sheetnames)
        next_2027, _ = self._tracker_state("2027")
        self.assertEqual(next_2027, FIRST_ROW, "Purchase Tracker 2027 should start empty")

    def test_01_append_2026_multi_row_table_xml_and_snapshot(self) -> None:
        start, table_end = self._tracker_state("2026")
        baseline = self._run_snapshot("2026-11")
        base_groc = self._snap(baseline, "Groceries")["mtd_spent"]
        base_se = self._snap(baseline, "SE / Business Expense")["mtd_spent"]
        charts_before = chart_formulas(self.wb_path)
        ref_2027_before = openpyxl.load_workbook(self.wb_path)[TRACKER["2027"]].tables[TABLE["2027"]].ref

        items = [
            {
                "entry_id": "PL-20261130-a1b2",
                "date": "2026-11-30",
                "merchant": "Trader Joe's",
                "category": "Groceries",
                "description": "Weekly produce",
                "amount": 64.20,
                "payment_method": "Primary Card",
                "notes": "",
                "confidence": "high",
            },
            {
                "entry_id": "PL-20261130-c3d4",
                "date": "2026-11-30",
                "merchant": "Whole Foods",
                "category": "Groceries",
                "description": "Refund spoiled berries",
                "amount": -12.50,
                "payment_method": "Primary Card",
                "notes": "Refund",
                "confidence": "high",
            },
            {
                "entry_id": "PL-20261130-e5f6",
                "date": "2026-11-30",
                "merchant": "Cursor AI",
                "category": "SE / Business Expense",
                "description": "Monthly IDE sub",
                "amount": 20.00,
                "payment_method": "Secondary Card",
                "notes": "Software",
                "confidence": "high",
            },
        ]
        proc = self._run_log(items)
        self.assertEqual(proc.returncode, 0, msg=proc.stderr + proc.stdout)
        out = json.loads(proc.stdout)
        self.assertEqual(out["status"], "OK")
        self.assertEqual(len(out["committed"]), 3)
        expected_ref = f"A2:I{max(start + 2, table_end)}"
        self.assertEqual(out["table_ref"], expected_ref)
        self.assertEqual(out["table_refs"], {"2026": expected_ref})
        self.assertTrue(os.path.exists(out["backup_path"]))
        for c, row in zip(out["committed"], (start, start + 1, start + 2)):
            self.assertEqual(c["sheet"], TRACKER["2026"])
            self.assertEqual(c["year"], "2026")
            self.assertEqual(c["row"], row)

        wb = openpyxl.load_workbook(self.wb_path, data_only=False)
        ws = wb[TRACKER["2026"]]
        r0, r1, r2 = start, start + 1, start + 2
        self.assertEqual(ws[f"A{r0}"].value, "PL-20261130-a1b2")
        self.assertIsInstance(ws[f"B{r0}"].value, (date, datetime))
        self.assertEqual(ws[f"C{r0}"].value, MONTH_FORMULA.format(r=r0))
        self.assertEqual(ws[f"G{r0}"].value, 64.20)
        self.assertEqual(ws[f"A{r1}"].value, "PL-20261130-c3d4")
        self.assertEqual(ws[f"G{r1}"].value, -12.50)
        self.assertEqual(ws[f"A{r2}"].value, "PL-20261130-e5f6")
        self.assertEqual(ws[f"E{r2}"].value, "SE / Business Expense")
        self.assertEqual(ws[f"C{r2}"].value, MONTH_FORMULA.format(r=r2))
        # Styles cloned from the first data row (row 3)
        for col in ("B", "G"):
            self.assertEqual(ws[f"{col}{r2}"].number_format, ws[f"{col}3"].number_format)
        self.assertEqual(ws[f"A{r2}"].fill.fgColor.rgb, ws["A3"].fill.fgColor.rgb)
        self.assertEqual(ws[f"A{r2}"].font.b, ws["A3"].font.b)

        self._assert_table("2026", expected_ref)
        self._assert_table("2027", ref_2027_before)  # untouched
        self._assert_charts_intact(charts_before)

        groc = self._snap(out, "Groceries")
        self.assertAlmostEqual(groc["mtd_spent"], round(base_groc + 51.70, 2), places=2)
        se = self._snap(out, "SE / Business Expense")
        self.assertAlmostEqual(se["mtd_spent"], round(base_se + 20.00, 2), places=2)
        self.assertEqual(out["summary"]["budget_sheet"], BUDGET["2026"])
        self.assertEqual(out["summary"]["tracker_sheet"], TRACKER["2026"])

    def test_02_log_2027_fills_row3_and_uses_2027_caps(self) -> None:
        self._set_caps("2027", {"Groceries": 200.0})
        self._set_caps("2026", {"Groceries": 999.0})
        charts_before = chart_formulas(self.wb_path)
        items = [
            {
                "entry_id": "PL-20270105-0001",
                "date": "2027-01-05",
                "merchant": "Trader Joe's",
                "category": "Groceries",
                "description": "New year stock-up",
                "amount": 100.00,
                "payment_method": "Primary Card",
            },
            {
                "entry_id": "PL-20270112-0002",
                "date": "2027-01-12",
                "merchant": "Whole Foods",
                "category": "Groceries",
                "amount": 50.00,
                "payment_method": "Primary Card",
            },
        ]
        proc = self._run_log(items, month="2027-01")
        self.assertEqual(proc.returncode, 0, msg=proc.stderr + proc.stdout)
        out = json.loads(proc.stdout)
        self.assertEqual(out["status"], "OK")
        self.assertEqual(out["table_ref"], "A2:I4")
        self.assertEqual(out["table_refs"], {"2027": "A2:I4"})
        self.assertEqual([c["row"] for c in out["committed"]], [3, 4])
        self.assertTrue(all(c["sheet"] == TRACKER["2027"] for c in out["committed"]))

        ws = openpyxl.load_workbook(self.wb_path)[TRACKER["2027"]]
        self.assertEqual(ws["A3"].value, "PL-20270105-0001")
        self.assertEqual(ws["C3"].value, MONTH_FORMULA.format(r=3))
        self.assertEqual(ws["A4"].value, "PL-20270112-0002")
        self.assertEqual(ws["C4"].value, MONTH_FORMULA.format(r=4))
        self.assertEqual(ws["G4"].number_format, ws["G3"].number_format)
        self._assert_table("2027", "A2:I4")
        self._assert_charts_intact(charts_before)

        groc = self._snap(out, "Groceries")
        self.assertEqual(groc["cap"], 200.0)
        self.assertEqual(groc["mtd_spent"], 150.0)
        self.assertEqual(groc["pct_used"], 0.75)
        self.assertEqual(groc["status"], "ON TRACK")
        self.assertEqual(out["summary"]["budget_sheet"], BUDGET["2027"])
        self.assertEqual(out["summary"]["tracker_sheet"], TRACKER["2027"])

    def test_03_mixed_year_batch_single_atomic_save(self) -> None:
        start_2026, end_2026 = self._tracker_state("2026")
        charts_before = chart_formulas(self.wb_path)
        items = [
            {
                "entry_id": "PL-20261215-mix1",
                "date": "2026-12-15",
                "merchant": "Blue Bottle",
                "category": "Dining & Coffee",
                "amount": 7.25,
                "payment_method": "Primary Card",
            },
            {
                "entry_id": "PL-20270102-mix2",
                "date": "2027-01-02",
                "merchant": "Shell",
                "category": "Gas & Transit",
                "amount": 45.00,
                "payment_method": "Travel Card",
            },
        ]
        proc = self._run_log(items, month="2026-12")
        self.assertEqual(proc.returncode, 0, msg=proc.stderr + proc.stdout)
        out = json.loads(proc.stdout)
        self.assertEqual(out["status"], "OK")
        ref_2026 = f"A2:I{max(start_2026, end_2026)}"
        self.assertEqual(out["table_refs"], {"2026": ref_2026, "2027": "A2:I3"})
        self.assertEqual(out["table_ref"], ref_2026)  # active month year
        by_id = {c["entry_id"]: c for c in out["committed"]}
        self.assertEqual(by_id["PL-20261215-mix1"]["sheet"], TRACKER["2026"])
        self.assertEqual(by_id["PL-20261215-mix1"]["row"], start_2026)
        self.assertEqual(by_id["PL-20270102-mix2"]["sheet"], TRACKER["2027"])
        self.assertEqual(by_id["PL-20270102-mix2"]["row"], 3)

        wb = openpyxl.load_workbook(self.wb_path)
        self.assertEqual(wb[TRACKER["2026"]][f"A{start_2026}"].value, "PL-20261215-mix1")
        self.assertEqual(wb[TRACKER["2027"]]["A3"].value, "PL-20270102-mix2")
        self._assert_table("2026", ref_2026)
        self._assert_table("2027", "A2:I3")
        self._assert_charts_intact(charts_before)
        # Only one backup for the single atomic save
        self.assertEqual(len(list(self.backups_dir.glob("*.xlsx"))), 1)

    def test_04_unsupported_year_held_and_minimal_config_defaults(self) -> None:
        cfg = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        cfg["years"]["2028"] = {
            "budget_sheet": "Budget+Expenses 2028",
            "tracker_sheet": "Purchase Tracker 2028",
            "table_name": "PurchaseLog2028",
        }
        cfg_path = self.tmp_path / "config_2028.json"
        cfg_path.write_text(json.dumps(cfg), encoding="utf-8")
        items = [
            {"entry_id": "PL-20290501-u001", "date": "2029-05-01", "merchant": "Future", "category": "Groceries", "amount": 10.0},
            {"entry_id": "PL-20280301-u002", "date": "2028-03-01", "merchant": "NoSheet", "category": "Groceries", "amount": 11.0},
            {"entry_id": "PL-20261129-ok01", "date": "2026-11-29", "merchant": "Valid", "category": "Groceries", "amount": 12.0},
        ]
        proc = self._run_log(items, config=cfg_path)
        self.assertEqual(proc.returncode, 0, msg=proc.stderr + proc.stdout)
        out = json.loads(proc.stdout)
        reasons = {h["item"]["entry_id"]: h["reason"] for h in out["held_items"]}
        self.assertEqual(reasons["PL-20290501-u001"], "unsupported_year_2029")
        self.assertEqual(reasons["PL-20280301-u002"], "unsupported_year_2028")
        self.assertEqual([c["entry_id"] for c in out["committed"]], ["PL-20261129-ok01"])

        # Minimal config (no years / tracker_* keys) falls back to built-in defaults
        minimal = {k: v for k, v in cfg.items() if k != "years" and not k.startswith("tracker_")}
        min_path = self.tmp_path / "config_min.json"
        min_path.write_text(json.dumps(minimal), encoding="utf-8")
        proc2 = self._run_log(
            [{"entry_id": "PL-20270201-min1", "date": "2027-02-01", "merchant": "Min", "category": "Groceries", "amount": 5.0}],
            month="2027-02",
            config=min_path,
        )
        self.assertEqual(proc2.returncode, 0, msg=proc2.stderr + proc2.stdout)
        out2 = json.loads(proc2.stdout)
        self.assertEqual(out2["committed"][0]["sheet"], TRACKER["2027"])
        self.assertEqual(out2["table_refs"], {"2027": "A2:I3"})

    def test_05_low_confidence_missing_amount_dedup_and_soft_dup(self) -> None:
        batch1 = [
            {
                "entry_id": "PL-20261130-1111",
                "date": "2026-11-30",
                "merchant": "Corner Bodega",
                "category": "Groceries",
                "description": "Unclear receipt",
                "amount": 18.50,
                "payment_method": "Debit/Cash",
                "notes": "",
                "confidence": "low",
            },
            {
                "entry_id": "PL-20261130-2222",
                "date": "2026-11-30",
                "merchant": "Mystery Shop",
                "category": "Shopping & Personal",
                "description": "Blurry total",
                "amount": None,
                "payment_method": "Unspecified",
                "notes": "",
                "confidence": "low",
            },
        ]
        proc1 = self._run_log(batch1)
        self.assertEqual(proc1.returncode, 0, msg=proc1.stderr + proc1.stdout)
        out1 = json.loads(proc1.stdout)
        self.assertEqual(len(out1["committed"]), 1)
        self.assertEqual(out1["committed"][0]["category"], "Unreviewed")
        self.assertIn("Low confidence", out1["committed"][0]["notes"])
        self.assertEqual(len(out1["held_items"]), 1)
        self.assertEqual(out1["held_items"][0]["reason"], "missing_or_invalid_amount")

        # Re-run same entry_id + a soft-duplicate with different entry_id
        # + the same entry_id dated 2027 (cross-tracker entry_id dedup)
        batch2 = [
            batch1[0],
            {
                "entry_id": "PL-20261130-9999",
                "date": "2026-11-30",
                "merchant": "  corner   bodega ",
                "category": "Dining & Coffee",
                "description": "Soft dup test",
                "amount": 18.50,
                "payment_method": "Debit/Cash",
                "notes": "",
                "confidence": "high",
            },
            dict(batch1[0], date="2027-01-03"),
        ]
        proc2 = self._run_log(batch2)
        self.assertEqual(proc2.returncode, 0, msg=proc2.stderr + proc2.stdout)
        out2 = json.loads(proc2.stdout)
        self.assertEqual(len(out2["skipped_duplicates"]), 2)
        self.assertTrue(all(s["entry_id"] == "PL-20261130-1111" for s in out2["skipped_duplicates"]))
        self.assertEqual(len(out2["committed"]), 1)
        self.assertTrue(any("soft-duplicate" in w.lower() for w in out2["warnings"]))

    def test_15_text_after_low_confidence_still_needs_review(self) -> None:
        purchase = {
            "entry_id": "PL-20261130-3333",
            "date": "2026-11-30",
            "merchant": "Corner Bodega",
            "category": "Groceries",
            "description": "",
            "amount": 5.0,
            "payment_method": "Debit/Cash",
            "notes": "",
            "confidence": "low Let me know if you want changes!",
        }
        proc = self._run_log([purchase])
        self.assertEqual(proc.returncode, 0, msg=proc.stderr + proc.stdout)
        self.assertEqual(json.loads(proc.stdout)["committed"][0]["category"], "Unreviewed")

    def test_16_unreadable_tracker_rows_are_reported(self) -> None:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Purchase Tracker 2026"
        first = lp.FIRST_DATA_ROW
        rows = [
            (date(2026, 11, 2), 10.0),  # counted
            ("11/03/2026", 5.0),  # a date typed as text is still a date
            (date(2026, 11, 4), "=10+5"),
            ("last Tuesday", 7.0),
            (date(2026, 10, 4), "=1+1"),  # another month: not this snapshot's problem
        ]
        config = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        cat = config["categories"][0]
        for i, (day, amount) in enumerate(rows):
            ws.cell(first + i, 1).value = f"PL-{i}"
            ws.cell(first + i, 2).value = day
            ws.cell(first + i, 5).value = cat
            ws.cell(first + i, 7).value = amount
        layout = lp.Layout(first - 1, first, "", {})
        snapshot, _, summary = lp.compute_snapshot(wb, "2026-11", config, layout)
        self.assertEqual(self._snap({"snapshot": snapshot}, cat)["mtd_spent"], 15.0)
        gaps = [g for g in summary["data_gaps"] if "row(s)" in g]
        self.assertEqual(len(gaps), 1)
        self.assertIn(f"row(s) {first + 2}, {first + 3}:", gaps[0])

    def test_06_master_protection_exit_3(self) -> None:
        master_copy = self.tmp_path / "Master-Budget.xlsx"
        shutil.copy2(self.fixture_path, master_copy)
        before = sha256(master_copy)
        in_file = self.tmp_path / "in.json"
        in_file.write_text("[]", encoding="utf-8")
        proc = subprocess.run(
            [
                sys.executable,
                str(LOG_SCRIPT),
                "--config",
                str(CONFIG_PATH),
                "--input",
                str(in_file),
                "--workbook",
                str(master_copy),
            ],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(proc.returncode, 3)
        out = json.loads(proc.stdout)
        self.assertEqual(out["status"], "ERROR_MASTER_PROTECTED")
        self.assertEqual(sha256(master_copy), before)

    def test_07_lock_file_deferral_exit_2(self) -> None:
        lock_file = self.tmp_path / f"~${self.wb_path.name}"
        lock_file.write_text("locked", encoding="utf-8")
        before = sha256(self.wb_path)
        proc = self._run_log(
            [
                {
                    "entry_id": "PL-20261130-7777",
                    "date": "2026-11-30",
                    "merchant": "Test",
                    "category": "Groceries",
                    "amount": 10.0,
                }
            ]
        )
        self.assertEqual(proc.returncode, 2)
        out = json.loads(proc.stdout)
        self.assertEqual(out["status"], "DEFERRED_LOCKED")
        self.assertEqual(sha256(self.wb_path), before)
        self.assertFalse(self.backups_dir.exists())

    def test_08_dry_run_and_snapshot_alerts(self) -> None:
        baseline = self._run_snapshot("2026-11")
        base_groc = self._snap(baseline, "Groceries")["mtd_spent"]
        base_dining = self._snap(baseline, "Dining & Coffee")["mtd_spent"]
        base_unrev = baseline["summary"]["unreviewed_count"]
        # Caps chosen so projected spend is 85% (WATCH) and 110% (OVER BUDGET)
        self._set_caps(
            "2026",
            {
                "Groceries": round((base_groc + 85.0) / 0.85, 2),
                "Dining & Coffee": round((base_dining + 110.0) / 1.10, 2),
            },
        )
        before = sha256(self.wb_path)

        items = [
            {"entry_id": "PL-20261130-aa01", "date": "2026-11-30", "merchant": "TJ", "category": "Groceries", "amount": 85.00, "confidence": "high"},
            {"entry_id": "PL-20261130-aa02", "date": "2026-11-30", "merchant": "Sweetgreen", "category": "Dining & Coffee", "amount": 110.00, "confidence": "high"},
            {"entry_id": "PL-20261130-aa03", "date": "2026-11-30", "merchant": "Mystery", "category": "Unknown", "amount": 15.00, "confidence": "high"},
            # Different month: must NOT affect the 2026-11 projection
            {"entry_id": "PL-20270110-aa04", "date": "2027-01-10", "merchant": "TJ", "category": "Groceries", "amount": 500.00, "confidence": "high"},
        ]
        dry_proc = self._run_log(items, extra_args=["--dry-run"])
        self.assertEqual(dry_proc.returncode, 0, msg=dry_proc.stderr + dry_proc.stdout)
        dry_out = json.loads(dry_proc.stdout)
        self.assertEqual(dry_out["status"], "DRY_RUN")
        self.assertEqual(len(dry_out["committed"]), 4)
        levels = {}
        for a in dry_out["alerts"]:
            levels.setdefault(a["level"], []).append(a)
        self.assertIn("Groceries", [a["category"] for a in levels.get("WATCH", [])])
        self.assertIn("Dining & Coffee", [a["category"] for a in levels.get("OVER_BUDGET", [])])
        self.assertEqual(levels["UNREVIEWED"][0]["count"], base_unrev + 1)
        self.assertAlmostEqual(
            self._snap(dry_out, "Groceries")["mtd_spent"], round(base_groc + 85.0, 2), places=2
        )

        # Workbook untouched by dry-run
        self.assertEqual(sha256(self.wb_path), before)
        self.assertFalse(self.backups_dir.exists())

    def test_09_snapshot_missing_year_is_reported_not_zeroed(self) -> None:
        out = self._run_snapshot("2028-03")
        self.assertEqual(out["status"], "SNAPSHOT_ONLY")
        self.assertTrue(all(r["mtd_spent"] is None for r in out["snapshot"]))
        self.assertTrue(all(r["cap"] is None for r in out["snapshot"]))
        self.assertEqual(len(out["summary"]["data_gaps"]), 2)
        self.assertTrue(any("Purchase Tracker 2028" in w for w in out["warnings"]))

    def test_10_inbox_parser_escapes_and_render_pruning(self) -> None:
        today = date.today()
        recent_date = (today - timedelta(days=3)).isoformat()
        old_date = (today - timedelta(days=20)).isoformat()

        escaped_doc = f"""# Purchase Inbox

## LIVE BUDGET SNAPSHOT (Auto-Updated)
- **Last Updated:** 2026-11-29 08:00 AM EST

## UNPROCESSED

**PURCHASE\\_LOG**
\\---
**entry\\_id:** PL-20261130-f00d
date: 2026-11-30
merchant: Trader Joe's
category: Groceries
description: Apples and oats
amount: 42.50
payment\\_method: Primary Card
notes:
confidence: high
\\---

PURCHASE\\_LOG
\\---
date: 2026-11-30
merchant: Blurry Cafe
category: Dining & Coffee
description: Missing total
amount:
payment\\_method: Unspecified
notes:
confidence: low
\\---

## RECENTLY LOGGED (Last 14 Days)

- \\[LOGGED\\] {recent_date} | PL-recent-0001 | Shell | Gas & Transit | $35.00 | Travel Card
- \\[LOGGED\\] {old_date} | PL-old-9999 | Old Store | Groceries | $99.00 | Primary Card
"""
        doc_file = self.tmp_path / "inbox.md"
        doc_file.write_text(escaped_doc, encoding="utf-8")

        parse_proc = subprocess.run(
            [sys.executable, str(PARSER_SCRIPT), "--config", str(CONFIG_PATH), "parse", "--input", str(doc_file)],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(parse_proc.returncode, 0, msg=parse_proc.stderr + parse_proc.stdout)
        parsed = json.loads(parse_proc.stdout)
        self.assertEqual(parsed["unprocessed_count"], 2)
        self.assertEqual(parsed["purchases"][0]["entry_id"], "PL-20261130-f00d")
        self.assertEqual(parsed["purchases"][0]["payment_method"], "Primary Card")
        self.assertEqual(parsed["purchases"][0]["amount"], 42.50)
        self.assertTrue(parsed["purchases"][1]["entry_id"].startswith("PL-20261130-"))
        self.assertIsNone(parsed["purchases"][1]["amount"])
        self.assertEqual(len(parsed["existing_logged"]), 2)

        log_proc = self._run_log(parsed["purchases"])
        self.assertEqual(log_proc.returncode, 0, msg=log_proc.stderr + log_proc.stdout)
        log_out = json.loads(log_proc.stdout)
        self.assertEqual(log_out["committed"][0]["sheet"], TRACKER["2026"])
        log_json_file = self.tmp_path / "log_out.json"
        log_json_file.write_text(log_proc.stdout, encoding="utf-8")

        rendered_file = self.tmp_path / "rendered_inbox.md"
        render_proc = subprocess.run(
            [
                sys.executable,
                str(PARSER_SCRIPT),
                "--config",
                str(CONFIG_PATH),
                "render",
                "--snapshot-json",
                str(log_json_file),
                "--existing-doc",
                str(doc_file),
                "--committed-json",
                str(log_json_file),
                "--output",
                str(rendered_file),
            ],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(render_proc.returncode, 0, msg=render_proc.stderr + render_proc.stdout)
        rendered = rendered_file.read_text(encoding="utf-8")

        # Held item (Blurry Cafe) must stay in UNPROCESSED; committed (Trader Joe's) moves to RECENTLY LOGGED
        self.assertIn("Blurry Cafe", rendered)
        self.assertIn("- [LOGGED] 2026-11-30 | PL-20261130-f00d | Trader Joe's", rendered)
        # Recent logged retained, 20-day-old logged pruned
        self.assertIn("PL-recent-0001", rendered)
        self.assertNotIn("PL-old-9999", rendered)
        self.assertIn("| Groceries |", rendered)

    def test_11_parser_reads_star_bullet_logged_lines(self) -> None:
        """Google Docs txt export renders bullets as '* '; they must still count as logged history."""
        import inbox_parser
        for bullet in ("-", "*"):
            text = (
                "## RECENTLY LOGGED (Last 14 Days)\n"
                f"{bullet} [LOGGED] 2026-12-08 | PL-20261208-3a54 | Microsoft | "
                "Entertainment & Social | $16.23 | Secondary Card\n"
            )
            parsed = inbox_parser.parse_inbox_text(text)
            self.assertEqual(
                [e["entry_id"] for e in parsed["existing_logged"]],
                ["PL-20261208-3a54"],
                msg=f"bullet {bullet!r}",
            )

    def test_12_block_without_delimiters_is_never_lost(self) -> None:
        import inbox_parser
        doc = (
            "# Purchase Inbox\n\n## UNPROCESSED\n\n"
            "PURCHASE_LOG\ndate: 2026-12-20\nmerchant: Corner Deli\n"
            "category: Dining & Coffee\namount: 9.75\n\n"
            "PURCHASE_LOG\nTaxi about 20 dollars\n\n"
            "PURCHASE_LOG lunch with Sam\n\n"
            "Remember the dentist bill\n\n"
            "PURCHASE_LOG\n---\nnotes: receipt is blurry\n---\n\n"
            "PURCHASE_LOG\n---\ndate: 2026-12-21\nmerchant: Shell\namount: 30.00\n---\n\n"
            "## RECENTLY LOGGED (Last 14 Days)\n\n_No recent logged purchases._\n"
        )
        parsed = inbox_parser.parse_inbox_text(doc)
        self.assertEqual([p["merchant"] for p in parsed["purchases"]], ["Corner Deli", "Shell"])
        self.assertEqual(parsed["purchases"][0]["amount"], 9.75)
        self.assertEqual(parsed["purchases"][0]["date"], "2026-12-20")

        committed = {"committed": parsed["purchases"]}
        rendered = inbox_parser.render_inbox_markdown({}, committed, doc)
        unprocessed = rendered.split("## UNPROCESSED")[1].split("## RECENTLY LOGGED")[0]
        kept = ("Taxi about 20 dollars", "lunch with Sam", "Remember the dentist bill", "receipt is blurry")
        for text in kept:
            self.assertEqual(unprocessed.count(text), 1, msg=text)
        self.assertNotIn("Corner Deli", unprocessed)
        self.assertNotIn("No unprocessed purchases", unprocessed)
        # A second sync must neither drop nor duplicate the kept text.
        again = inbox_parser.render_inbox_markdown({}, {}, rendered)
        again = again.split("## UNPROCESSED")[1].split("## RECENTLY LOGGED")[0]
        self.assertEqual(again, unprocessed)

    def test_14_text_around_imperfect_blocks_is_kept(self) -> None:
        import inbox_parser
        deli = "date: 2026-12-20\nmerchant: Corner Deli\namount: 9.75\n"
        shell = "date: 2026-12-21\nmerchant: Shell\namount: 30.00\n"
        # (UNPROCESSED text, purchases read, text that must still be there after the sync)
        cases = [
            (f"PURCHASE_LOG\n{deli}\n{shell}", [("Corner Deli", 9.75)], ["merchant: Shell", "amount: 30.00"]),
            (
                f"PURCHASE_LOG\n---\n{deli}\nRemember dentist\n\n"
                "PURCHASE_LOG date: 2026-12-21 merchant: Shell amount: 30.00\n",
                [("Corner Deli", 9.75), ("Shell", 30.0)], ["Remember dentist"],
            ),
            (f"PURCHASE_LOG\n---\n{deli}split with Sam\n---\n", [("Corner Deli", 9.75)], ["split with Sam"]),
            (f"PURCHASE_LOG\n```\nnotes: blurry\n```\n", [], ["notes: blurry"]),
            ("PURCHASE_LOG\n- merchant: Corner Deli\n- category: Dining & Coffee\n- amount: 9.75\n", [("Corner Deli", 9.75)], []),
            ("PURCHASE_LOG\n**merchant:** **Corner Deli**\n**amount:** **$9.75**\n", [("Corner Deli", 9.75)], []),
        ]
        for body, expected, kept in cases:
            with self.subTest(body=body):
                doc = f"## UNPROCESSED\n\n{body}\n## RECENTLY LOGGED (Last 14 Days)\n"
                parsed = inbox_parser.parse_inbox_text(doc)
                self.assertEqual([(p["merchant"], p["amount"]) for p in parsed["purchases"]], expected)
                rendered = inbox_parser.render_inbox_markdown({}, {"committed": parsed["purchases"]}, doc)
                unprocessed = rendered.split("## UNPROCESSED")[1].split("## RECENTLY LOGGED")[0]
                for text in kept:
                    self.assertEqual(unprocessed.count(text), 1, msg=text)
                self.assertNotIn("```", unprocessed)
                self.assertEqual("No unprocessed purchases" in unprocessed, not kept)

    def test_13_backup_pruning_only_touches_own_backups(self) -> None:
        self.backups_dir.mkdir()
        protected = [
            self.backups_dir / "Old Master Budget.xlsx",
            self.backups_dir / "test_budget_20261209_manual_snapshot.xlsx",
            self.backups_dir / "test_budget.backup.0_manual.xlsx",
        ]
        own = [self.backups_dir / f"test_budget.backup.2026120{d}_160000_000000.xlsx" for d in range(1, 5)]
        for path in protected + own:
            path.write_bytes(b"x")
        for path in protected:
            os.utime(path, (1, 1))
        os.utime(self.wb_path, (2, 2))  # an old workbook mtime must not get the new backup pruned
        new = lp.create_backup(str(self.wb_path), str(self.backups_dir), 3)
        self.assertEqual(
            sorted(p.name for p in self.backups_dir.iterdir()),
            sorted(p.name for p in [*protected, *own[2:], Path(new)]),
        )

    def test_17_recategorize_existing_rows(self) -> None:
        charts_before = chart_formulas(self.wb_path)
        wb_before = openpyxl.load_workbook(self.wb_path)
        ws_before = wb_before[TRACKER["2026"]]
        ref_before = ws_before.tables[TABLE["2026"]].ref
        target_eid = str(ws_before["A3"].value)
        old_cat = str(ws_before["E3"].value)
        new_cat = "Shopping & Personal" if old_cat != "Shopping & Personal" else "Gifts & Misc"
        wb_before.close()

        upd_file = self.tmp_path / "recat.json"
        upd_file.write_text(
            json.dumps(
                [
                    {"entry_id": target_eid, "category": new_cat},
                    {"entry_id": "PL-99999999-miss", "category": new_cat},
                    {"entry_id": target_eid, "category": "Not A Category"},
                ]
            ),
            encoding="utf-8",
        )
        proc = subprocess.run(
            [
                sys.executable,
                str(LOG_SCRIPT),
                "--config",
                str(CONFIG_PATH),
                "--recategorize",
                str(upd_file),
                "--workbook",
                str(self.wb_path),
                "--backups-dir",
                str(self.backups_dir),
                "--month",
                "2026-11",
            ],
            capture_output=True,
            text=True,
            check=False,
        )
        self.assertEqual(proc.returncode, 0, msg=proc.stderr + proc.stdout)
        out = json.loads(proc.stdout)
        self.assertEqual(out["status"], "OK")
        self.assertEqual(len(out["updated"]), 1)
        self.assertEqual(out["updated"][0]["entry_id"], target_eid)
        self.assertEqual(out["updated"][0]["old_category"], old_cat)
        self.assertEqual(out["updated"][0]["new_category"], new_cat)
        self.assertEqual(out["not_found"], ["PL-99999999-miss"])
        self.assertEqual(len(out["invalid_updates"]), 1)
        self.assertTrue(os.path.exists(out["backup_path"]))

        wb_after = openpyxl.load_workbook(self.wb_path)
        self.assertEqual(wb_after[TRACKER["2026"]]["E3"].value, new_cat)
        wb_after.close()
        self._assert_table("2026", ref_before)
        self._assert_charts_intact(charts_before)


if __name__ == "__main__":
    unittest.main(verbosity=2)
