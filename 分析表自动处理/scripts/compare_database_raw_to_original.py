#!/usr/bin/env python3
"""Compare combined database raw workbook with the original raw workbook."""

from __future__ import annotations

import math
from collections import defaultdict
from datetime import date, datetime, time
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[2]
ORIGINAL = ROOT / "数据表" / "原始数据6.23.xlsx"
GENERATED = ROOT / "数据表" / "数据库获取_原始数据合并.xlsx"
REPORT = ROOT / "数据表" / "数据库获取_原始数据对比报告.txt"

SHEETS = [
    "分时市场披露",
    "天气",
    "滚搓市场成交均价",
    "出清价格",
    "分日价格分析",
]

COMPARE_COLS = {
    "分时市场披露": 14,
    "天气": 6,
    "滚搓市场成交均价": 9,
    "出清价格": 4,
    "分日价格分析": 10,
}

KEY_COLS = {
    "分时市场披露": [1, 2],
    "天气": [1, 2],
    "滚搓市场成交均价": [1, 2, 3, 4],
    "出清价格": [1, 2],
    "分日价格分析": [1],
}

IGNORE_VALUE_COLUMNS = {
    "天气": {"降水"},
}

TOLERANCE = 1e-2
MAX_SAMPLES = 12


def normalize_date(value: Any, date_style: str = "iso") -> str:
    if isinstance(value, datetime):
        d = value.date()
    elif isinstance(value, date):
        d = value
    else:
        text = str(value).strip()
        for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%m/%d"):
            try:
                parsed = datetime.strptime(text, fmt)
                if fmt == "%m/%d":
                    return f"{parsed.month:02d}/{parsed.day:02d}"
                d = parsed.date()
                break
            except ValueError:
                continue
        else:
            return text

    if date_style == "md":
        return f"{d.month:02d}/{d.day:02d}"
    if date_style == "slash":
        return f"{d.year}/{d.month}/{d.day}"
    return d.isoformat()


def normalize_time(value: Any, weather=False) -> str:
    if value is None:
        return ""
    if weather:
        if isinstance(value, (int, float)):
            return str(int(value))
        text = str(value).strip()
        if ":" in text:
            hour = int(text.split(":", 1)[0])
            return str(hour + 1)
        return str(int(float(text)))

    if isinstance(value, time):
        hour = value.hour
    elif isinstance(value, datetime):
        hour = value.hour
    elif isinstance(value, (int, float)):
        hour = int(value)
    else:
        text = str(value).strip()
        if ":" in text:
            hour = int(text.split(":", 1)[0])
        else:
            hour = int(float(text))

    if hour == 24:
        hour = 0
    return f"{hour:02d}:00"


def normalize_key(sheet: str, values: list[Any]) -> tuple:
    if sheet == "分时市场披露":
        return (normalize_date(values[0]), normalize_time(values[1]))
    if sheet == "天气":
        return (normalize_date(values[0], "md"), normalize_time(values[1], weather=True))
    if sheet == "滚搓市场成交均价":
        return (
            normalize_date(values[0]),
            normalize_date(values[1]),
            normalize_date(values[2]),
            normalize_time(values[3]),
        )
    if sheet == "出清价格":
        return (normalize_date(values[0]), normalize_time(values[1]))
    if sheet == "分日价格分析":
        return (normalize_date(values[0], "slash"),)
    raise ValueError(sheet)


def comparable_value(value: Any):
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, time):
        return normalize_time(value)
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return None
        return text
    return value


def values_equal(a: Any, b: Any) -> bool:
    a = comparable_value(a)
    b = comparable_value(b)
    if a is None and b is None:
        return True
    if a is None or b is None:
        return False
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        if math.isnan(a) and math.isnan(b):
            return True
        return abs(float(a) - float(b)) <= TOLERANCE
    return str(a) == str(b)


def load_sheet_records(ws, sheet: str):
    n_cols = COMPARE_COLS[sheet]
    key_cols = KEY_COLS[sheet]
    headers = [ws.cell(1, c).value for c in range(1, n_cols + 1)]
    records = {}
    duplicates = defaultdict(int)

    for r in range(2, ws.max_row + 1):
        row = [ws.cell(r, c).value for c in range(1, n_cols + 1)]
        if all(v is None for v in row):
            continue
        key = normalize_key(sheet, [row[c - 1] for c in key_cols])
        if key in records:
            duplicates[key] += 1
        records[key] = row

    return headers, records, duplicates


def summarize_sheet(original_ws, generated_ws, sheet: str):
    headers, original, original_dups = load_sheet_records(original_ws, sheet)
    _, generated, generated_dups = load_sheet_records(generated_ws, sheet)

    original_keys = set(original)
    generated_keys = set(generated)
    missing_keys = sorted(original_keys - generated_keys)
    extra_keys = sorted(generated_keys - original_keys)
    common_keys = sorted(original_keys & generated_keys)

    diff_by_col = defaultdict(int)
    samples = []

    for key in common_keys:
        a = original[key]
        b = generated[key]
        key_col_set = set(KEY_COLS[sheet])
        for idx, (av, bv) in enumerate(zip(a, b), start=1):
            col_name = headers[idx - 1] or f"col{idx}"
            if idx in key_col_set or col_name in IGNORE_VALUE_COLUMNS.get(sheet, set()):
                continue
            if not values_equal(av, bv):
                diff_by_col[col_name] += 1
                if len(samples) < MAX_SAMPLES:
                    samples.append((key, col_name, comparable_value(av), comparable_value(bv)))

    return {
        "headers": headers,
        "original_rows": len(original),
        "generated_rows": len(generated),
        "common": len(common_keys),
        "missing": missing_keys,
        "extra": extra_keys,
        "diff_by_col": dict(diff_by_col),
        "samples": samples,
        "original_duplicates": dict(original_dups),
        "generated_duplicates": dict(generated_dups),
    }


def format_key(key: tuple) -> str:
    return " | ".join(map(str, key))


def main() -> int:
    wb_original = load_workbook(ORIGINAL, data_only=True)
    wb_generated = load_workbook(GENERATED, data_only=True)

    lines = []
    lines.append(f"original: {ORIGINAL}")
    lines.append(f"generated: {GENERATED}")
    lines.append("")

    for sheet in SHEETS:
        summary = summarize_sheet(wb_original[sheet], wb_generated[sheet], sheet)
        lines.append(f"== {sheet} ==")
        lines.append(f"original rows: {summary['original_rows']}")
        lines.append(f"generated rows: {summary['generated_rows']}")
        lines.append(f"common keys: {summary['common']}")
        lines.append(f"missing keys in generated: {len(summary['missing'])}")
        if summary["missing"]:
            for key in summary["missing"][:MAX_SAMPLES]:
                lines.append(f"  missing sample: {format_key(key)}")
        lines.append(f"extra keys in generated: {len(summary['extra'])}")
        if summary["extra"]:
            for key in summary["extra"][:MAX_SAMPLES]:
                lines.append(f"  extra sample: {format_key(key)}")
        lines.append(f"value differences by column: {summary['diff_by_col']}")
        if summary["samples"]:
            lines.append("value difference samples:")
            for key, col, original_value, generated_value in summary["samples"]:
                lines.append(f"  {format_key(key)} | {col}: original={original_value!r}, generated={generated_value!r}")
        if summary["original_duplicates"]:
            lines.append(f"original duplicate keys: {len(summary['original_duplicates'])}")
        if summary["generated_duplicates"]:
            lines.append(f"generated duplicate keys: {len(summary['generated_duplicates'])}")
        lines.append("")

    REPORT.write_text("\n".join(lines), encoding="utf-8")
    print("\n".join(lines))
    print(f"report saved: {REPORT}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
