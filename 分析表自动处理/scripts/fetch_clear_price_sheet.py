#!/usr/bin/env python3
"""Fetch the fourth raw-data sheet (出清价格) from province DB."""

from __future__ import annotations

from collections import defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from fetch_market_disclosure_sheet import (
    expand_dates,
    parse_date_ranges,
    quarter_time_to_hour,
)
from probe_database_sources import ENV_PATH, connect, fetch_all, load_env


ROOT = Path(__file__).resolve().parents[2]
DEFAULT_OUTPUT = ROOT / "数据表" / "数据库获取_出清价格.xlsx"

HEADERS = ["标的日期", "时间", "日前价格", "实时价格"]


def to_float(value) -> float | None:
    if value is None:
        return None
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    if not text:
        return None
    return float(text)


def fetch_price_data(conn, ranges: list[tuple[date, date]], price_type: str):
    buckets: dict[tuple[date, int], dict[str, float]] = defaultdict(
        lambda: {"weighted_cost": 0.0, "energy": 0.0}
    )

    for start, end in ranges:
        rows = fetch_all(
            conn,
            """
            SELECT info_date, time_point, price, energy
            FROM t_public_clear_elec_amt_price
            WHERE info_date BETWEEN %s AND %s
              AND type = %s
            ORDER BY info_date, time_point
            """,
            (start, end, price_type),
        )
        for row in rows:
            hour = quarter_time_to_hour(row["time_point"])
            price = to_float(row["price"])
            energy = to_float(row["energy"])
            if hour is not None and price is not None and energy is not None:
                bucket = buckets[(row["info_date"], hour)]
                bucket["weighted_cost"] += price * energy
                bucket["energy"] += energy

    return {
        key: values["weighted_cost"] / values["energy"]
        for key, values in buckets.items()
        if values["energy"] > 0
    }


def build_rows(dates: list[date], day_ahead: dict, realtime: dict):
    rows = []
    for d in dates:
        for hour in range(1, 25):
            rows.append([
                d.isoformat(),
                f"{hour:02d}:00" if hour < 24 else "00:00",
                day_ahead.get((d, hour)),
                realtime.get((d, hour)),
            ])
    return rows


def write_workbook(rows, output_path: Path):
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "出清价格"
    ws.append(HEADERS)
    for row in rows:
        ws.append(row)

    font = Font(name="宋体", size=11)
    align = Alignment(horizontal="center", vertical="center")
    border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    header_fill = PatternFill(fill_type="solid", fgColor="FFD9E1F4")

    for row in ws.iter_rows():
        for cell in row:
            cell.font = font
            cell.alignment = align
            cell.border = border
            if cell.row == 1:
                cell.fill = header_fill
            elif isinstance(cell.value, (int, float)) and cell.column >= 3:
                cell.number_format = "0.0000"

    widths = [12, 10, 12, 12]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, idx).column_letter].width = width

    ws.freeze_panes = "A2"
    wb.save(output_path)


def main() -> int:
    env = load_env(ENV_PATH)
    day_ahead_ranges = parse_date_ranges(env, "CLEAR_DAYAHEAD_DATE_RANGES")
    realtime_ranges = parse_date_ranges(env, "CLEAR_REALTIME_DATE_RANGES")
    day_ahead_dates = expand_dates(day_ahead_ranges)
    output_path = Path(env.get("CLEAR_PRICE_OUTPUT", DEFAULT_OUTPUT))
    # Ensure "数据表" directory exists
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with connect("PROVINCE", env) as conn:
        day_ahead = fetch_price_data(conn, day_ahead_ranges, "日前")
        realtime = fetch_price_data(conn, realtime_ranges, "实时")

    rows = build_rows(day_ahead_dates, day_ahead, realtime)
    write_workbook(rows, output_path)

    print(f"day_ahead_ranges: {', '.join(f'{s.isoformat()}:{e.isoformat()}' for s, e in day_ahead_ranges)}")
    print(f"realtime_ranges: {', '.join(f'{s.isoformat()}:{e.isoformat()}' for s, e in realtime_ranges)}")
    print(f"dates: {len(day_ahead_dates)}")
    print(f"rows: {len(rows)}")
    print(f"日前价格: {len(day_ahead)} hourly points")
    print(f"实时价格: {len(realtime)} hourly points")
    print(f"saved: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
