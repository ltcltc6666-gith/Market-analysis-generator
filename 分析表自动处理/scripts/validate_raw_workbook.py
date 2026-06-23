#!/usr/bin/env python3
"""Validate the database-generated raw-data workbook."""

from __future__ import annotations

import sys
from collections import defaultdict
from datetime import date, datetime, time
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[2]
DEFAULT_INPUT = ROOT / "数据表" / "数据库获取_原始数据合并.xlsx"
DATED_INPUT_PATTERN = "数据库获取_原始数据合并_*.xlsx"

EXPECTED_HEADERS = {
    "分时市场披露": [
        "日期", "时间", "竞价空间", "开机容量预测", "机组负载率预测",
        "日前发电总出力预测", "日前新能源出力预测", "日前联络线计划",
        "日前负荷预测", "日前风电出力预测", "日前光伏出力预测",
        "日前抽水蓄能", "非市场化机组出力值", "日前电力电量供需平衡预测",
    ],
    "天气": ["日期", "时间", "风速", "光照", "温度", "降水"],
    "滚搓市场成交均价": [
        "交易日期", "标的开始日期", "标的结束日期", "时段",
        "总成交电量（日均）", "最高价", "最低价", "加权价格", "中位数价格",
    ],
    "出清价格": ["标的日期", "时间", "日前价格", "实时价格"],
    "分日价格分析": [
        "日期", "日前价格", "日前竞价空间", "负载率计算", "日前开机容量",
        "日前负荷", "日前风电", "日前光伏", "日前联络线", "日前水电",
    ],
}

KEY_COLS = {
    "分时市场披露": [1, 2],
    "天气": [1, 2],
    "滚搓市场成交均价": [1, 2, 3, 4],
    "出清价格": [1, 2],
    "分日价格分析": [1],
}


def normalize(value: Any) -> str:
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return value.strftime("%H:%M")
    if value is None:
        return ""
    return str(value).strip()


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

    print(f"validate raw workbook: {input_path}")

    for sheet_name, expected_headers in EXPECTED_HEADERS.items():
        if sheet_name not in wb.sheetnames:
            errors.append(f"missing sheet: {sheet_name}")
            continue

        ws = wb[sheet_name]
        actual_headers = [ws.cell(1, c).value for c in range(1, len(expected_headers) + 1)]
        if actual_headers != expected_headers:
            errors.append(f"{sheet_name}: header mismatch")

        keys = set()
        duplicate_keys = defaultdict(int)
        blank_rows = 0
        missing_by_col = defaultdict(int)

        for row_idx in range(2, ws.max_row + 1):
            row = [ws.cell(row_idx, c).value for c in range(1, len(expected_headers) + 1)]
            if all(v is None for v in row):
                blank_rows += 1
                continue

            key = tuple(normalize(row[c - 1]) for c in KEY_COLS[sheet_name])
            if key in keys:
                duplicate_keys[key] += 1
            keys.add(key)

            for col_idx, value in enumerate(row, start=1):
                if value is None:
                    missing_by_col[expected_headers[col_idx - 1]] += 1

        print(
            f"- {sheet_name}: rows={ws.max_row - 1}, cols={ws.max_column}, "
            f"duplicate_keys={len(duplicate_keys)}, blank_rows={blank_rows}"
        )
        if missing_by_col:
            print(f"  missing cells: {dict(missing_by_col)}")
        if duplicate_keys:
            errors.append(f"{sheet_name}: duplicate keys={len(duplicate_keys)}")
        if blank_rows:
            errors.append(f"{sheet_name}: blank rows={blank_rows}")

    if errors:
        print("FAILED")
        for error in errors:
            print(f"- {error}")
        return 1

    print("PASSED")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
