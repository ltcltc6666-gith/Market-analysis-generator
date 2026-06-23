#!/usr/bin/env python3
"""Validate the generated market-analysis workbook."""

from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[2]
DEFAULT_INPUT = ROOT / "数据表" / "市场分析表6.23.xlsx"
DATED_INPUT_PATTERN = "市场分析表*.xlsx"

EXPECTED_SHEETS = [
    "滚搓-实时价差分析",
    "边界&天气对比",
    "分时边界条件分析",
    "天气分析",
    "分日价格分析",
    "分时市场披露",
    "天气",
    "滚搓市场成交均价",
    "出清价格",
]

FORMULA_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NULL!", "#NUM!")


def default_input_path() -> Path:
    data_dir = ROOT / "数据表"
    dated_files = sorted(data_dir.glob(DATED_INPUT_PATTERN), key=lambda p: p.stat().st_mtime)
    if dated_files:
        return dated_files[-1]
    return DEFAULT_INPUT


def main() -> int:
    input_path = Path(sys.argv[1]) if len(sys.argv) > 1 else default_input_path()
    wb = load_workbook(input_path, data_only=False)
    errors = []

    print(f"validate market-analysis workbook: {input_path}")

    for sheet_name in EXPECTED_SHEETS:
        if sheet_name not in wb.sheetnames:
            errors.append(f"missing sheet: {sheet_name}")
            continue
        ws = wb[sheet_name]
        print(f"- {sheet_name}: rows={ws.max_row}, cols={ws.max_column}, freeze={ws.freeze_panes}")
        if ws.max_row <= 1 or ws.max_column <= 1:
            errors.append(f"{sheet_name}: sheet appears empty")

    for sheet_name in EXPECTED_SHEETS[:4]:
        if sheet_name in wb.sheetnames and wb[sheet_name].freeze_panes is None:
            errors.append(f"{sheet_name}: expected frozen first column")
    if "分日价格分析" in wb.sheetnames and wb["分日价格分析"].freeze_panes is None:
        errors.append("分日价格分析: expected frozen first row")

    formula_error_hits = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and any(term in value for term in FORMULA_ERRORS):
                    formula_error_hits.append(f"{ws.title}!{cell.coordinate}={value}")

    if formula_error_hits:
        errors.append(f"formula errors={len(formula_error_hits)}")
        for hit in formula_error_hits[:20]:
            print(f"  formula error: {hit}")

    if errors:
        print("FAILED")
        for error in errors:
            print(f"- {error}")
        return 1

    print("PASSED")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
