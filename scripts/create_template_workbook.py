#!/usr/bin/env python3
"""Generate a blank starter Excel workbook matching the log_purchases.py schema contract."""

from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys

import openpyxl
from openpyxl.chart import BarChart, Reference, Series
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT_DIR = Path(__file__).resolve().parent.parent
DEFAULT_CONFIG = ROOT_DIR / "config.example.json"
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
MONTH_FORMULA = '=IF(B{r}="","",TEXT(B{r},"yyyy-mm"))'


def build_template_workbook(output_path: Path, config: dict) -> None:
    wb = openpyxl.Workbook()
    dash = wb.active
    dash.title = "Cash Flow Dashboard 2026"
    dash["A1"] = "Cash Flow Dashboard 2026"
    for r in range(3, 17):
        for c in range(2, 14):
            dash.cell(r, c).value = 0.0
    for anchor in ("A20", "J20"):
        chart = BarChart()
        for row in (3, 6, 13, 16):
            ref = Reference(dash, min_col=2, max_col=13, min_row=row, max_row=row)
            chart.series.append(Series(ref))
        dash.add_chart(chart, anchor)

    header_font = Font(bold=True)
    body_fill = PatternFill("solid", fgColor="FFF2F2F2")
    categories = config["categories"]
    header_row = int(config.get("tracker_header_row", 2))
    first_row = int(config.get("tracker_first_data_row", 3))
    dv_sqref = config.get("tracker_validation_sqref", "E3:E5000")

    for year, spec in config["years"].items():
        bws = wb.create_sheet(spec["budget_sheet"])
        bws["O1"] = f"Monthly Budget {year}"
        for col, label in zip("OPQRST", ["Category", "Monthly Cap", "MTD", "Remaining", "% Used", "Status"]):
            bws[f"{col}2"] = label
        for idx, cat in enumerate(categories):
            bws.cell(3 + idx, 15).value = cat
            bws.cell(3 + idx, 16).value = None
        bws["O14"] = "Total"
        bws["O15"] = "Notes"

        tws = wb.create_sheet(spec["tracker_sheet"])
        tws["A1"] = spec["tracker_sheet"]
        for c, label in enumerate(HEADERS, start=1):
            tws.cell(header_row, c).value = label
            tws.cell(header_row, c).font = header_font
        for c in range(1, len(HEADERS) + 1):
            tws.cell(first_row, c).fill = body_fill
        tws.cell(first_row, 2).number_format = "yyyy-mm-dd"
        tws.cell(first_row, 3).value = MONTH_FORMULA.format(r=first_row)
        tws.cell(first_row, 7).number_format = '"$"#,##0.00'
        tws.freeze_panes = f"A{first_row}"

        ref = f"A{header_row}:I{first_row}"
        table = Table(name=spec["table_name"], displayName=spec["table_name"], ref=ref)
        table.autoFilter = AutoFilter(ref=ref)
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        tws.add_table(table)

        dv = DataValidation(
            type="list",
            formula1=f"'{spec['budget_sheet']}'!$O$3:$O$13",
            allow_blank=True,
        )
        dv.add(dv_sqref)
        tws.add_data_validation(dv)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)


def main() -> int:
    parser = argparse.ArgumentParser(description="Create a blank starter budget Excel workbook.")
    parser.add_argument("--output", default="Budget-Editable.xlsx", help="Output .xlsx path")
    parser.add_argument("--config", default=str(DEFAULT_CONFIG), help="Path to config.json or config.example.json")
    args = parser.parse_args()

    config = json.loads(Path(args.config).read_text(encoding="utf-8"))
    out = Path(args.output)
    build_template_workbook(out, config)
    print(f"Created template workbook at {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
