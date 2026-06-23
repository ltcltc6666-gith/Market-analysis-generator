#!/usr/bin/env python3
"""Combine generated database source sheets into one raw-data workbook."""

from __future__ import annotations

import sys
from copy import copy
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook

from probe_database_sources import ENV_PATH, load_env


ROOT = Path(__file__).resolve().parents[2]
DATA_DIR = ROOT / "数据表"


def get_raw_data_date_suffix() -> str:
    """Get date suffix for output filename from RAW_DATA_D env var, or today if not set."""
    env = {**__import__("os").environ, **load_env(ENV_PATH)}
    raw_data_d = env.get("RAW_DATA_D", "").strip()
    if raw_data_d:
        # Convert YYYY-MM-DD to M.DD format (e.g., 2026-06-23 -> 6.23)
        try:
            d = date.fromisoformat(raw_data_d)
            return f"{d.month}.{d.day:02d}"
        except (ValueError, TypeError):
            pass
    # Fallback to today
    today = date.today()
    return f"{today.month}.{today.day:02d}"


def get_output_path() -> Path:
    """Get output path with date suffix."""
    suffix = get_raw_data_date_suffix()
    return DATA_DIR / f"数据库获取_原始数据合并_{suffix}.xlsx"

INPUTS = [
    ("数据表/数据库获取_分时市场披露.xlsx", "分时市场披露"),
    ("数据表/数据库获取_天气.xlsx", "天气"),
    ("数据表/数据库获取_滚搓市场成交均价.xlsx", "滚搓市场成交均价"),
    ("数据表/数据库获取_出清价格.xlsx", "出清价格"),
    ("数据表/数据库获取_分日价格分析.xlsx", "分日价格分析"),
]


def copy_sheet(src_ws, dst_ws):
    for row in src_ws.iter_rows():
        for src_cell in row:
            dst_cell = dst_ws[src_cell.coordinate]
            dst_cell.value = src_cell.value
            if src_cell.has_style:
                dst_cell.font = copy(src_cell.font)
                dst_cell.fill = copy(src_cell.fill)
                dst_cell.border = copy(src_cell.border)
                dst_cell.alignment = copy(src_cell.alignment)
                dst_cell.number_format = src_cell.number_format
                dst_cell.protection = copy(src_cell.protection)

    for col_letter, dim in src_ws.column_dimensions.items():
        dst_ws.column_dimensions[col_letter].width = dim.width
        dst_ws.column_dimensions[col_letter].hidden = dim.hidden

    for row_idx, dim in src_ws.row_dimensions.items():
        dst_ws.row_dimensions[row_idx].height = dim.height

    dst_ws.freeze_panes = src_ws.freeze_panes
    dst_ws.sheet_view.zoomScale = src_ws.sheet_view.zoomScale


def main() -> int:
    # Ensure "数据表" directory exists
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    output = get_output_path()
    wb_out = Workbook()
    wb_out.remove(wb_out.active)

    for rel_path, sheet_name in INPUTS:
        src_path = ROOT / rel_path
        wb_src = load_workbook(src_path)
        src_ws = wb_src[sheet_name]
        dst_ws = wb_out.create_sheet(sheet_name)
        copy_sheet(src_ws, dst_ws)

    wb_out.save(output)
    print(f"saved: {output}")
    print(f"sheets: {wb_out.sheetnames}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
