#!/usr/bin/env python3
"""Fetch the daily raw-data sheet (分日价格分析) from existing source tables."""

from __future__ import annotations

from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from fetch_clear_price_sheet import fetch_price_data
from fetch_market_disclosure_sheet import (
    NEW_ENERGY_TYPES,
    SOURCES,
    expand_dates,
    fetch_all_metrics,
    fetch_quarterly_source,
    parse_date_ranges,
)
from probe_database_sources import ENV_PATH, connect, load_env


ROOT = Path(__file__).resolve().parents[2]
DEFAULT_OUTPUT = ROOT / "数据表" / "数据库获取_分日价格分析.xlsx"

HEADERS = [
    "日期",
    "日前价格",
    "日前竞价空间",
    "负载率计算",
    "日前开机容量",
    "日前负荷",
    "日前风电",
    "日前光伏",
    "日前联络线",
    "日前水电",
]


def daily_average(hourly_data: dict, d: date) -> float | None:
    values = [
        hourly_data.get((d, hour))
        for hour in range(1, 25)
        if hourly_data.get((d, hour)) is not None
    ]
    if not values:
        return None
    return sum(values) / len(values)


def fmt_date(d: date) -> str:
    return f"{d.year}/{d.month}/{d.day}"


def build_rows(dates: list[date], market_data: dict, day_ahead_price: dict):
    rows = []
    for d in dates:
        price = daily_average(day_ahead_price, d)
        load = daily_average(market_data["日前负荷预测"], d)
        wind = daily_average(market_data["日前风电出力预测"], d)
        photovoltaic = daily_average(market_data["日前光伏出力预测"], d)
        tie_line = daily_average(market_data["日前联络线计划"], d)
        pumped = daily_average(market_data["日前抽水蓄能"], d)
        new_energy = daily_average(market_data["日前新能源出力预测"], d)
        non_market = daily_average(market_data["非市场化机组出力值"], d)
        balance = daily_average(market_data["日前电力电量供需平衡预测"], d)

        bid_space = None
        if None not in (load, tie_line, new_energy, pumped):
            bid_space = load - tie_line - new_energy - pumped

        capacity = None
        if None not in (balance, load, new_energy, non_market, tie_line):
            capacity = balance + load - new_energy - non_market - tie_line

        load_rate = None
        if capacity not in (None, 0) and bid_space is not None:
            load_rate = bid_space / capacity

        rows.append([
            fmt_date(d),
            price,
            bid_space,
            load_rate,
            capacity,
            load,
            wind,
            photovoltaic,
            tie_line,
            pumped,
        ])
    return rows


def write_workbook(rows, output_path: Path):
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "分日价格分析"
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
            elif cell.column == 4 and isinstance(cell.value, (int, float)):
                cell.number_format = "0.0%"
            elif cell.column > 1 and isinstance(cell.value, (int, float)):
                cell.number_format = "0.0"

    widths = [12, 12, 14, 12, 14, 12, 12, 12, 12, 12]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, idx).column_letter].width = width

    ws.freeze_panes = "A2"
    ws.sheet_view.zoomScale = 85
    wb.save(output_path)


def main() -> int:
    env = load_env(ENV_PATH)
    ranges = parse_date_ranges(env, "DAILY_PRICE_DATE_RANGES")
    dates = expand_dates(ranges)
    output_path = Path(env.get("DAILY_PRICE_OUTPUT", DEFAULT_OUTPUT))
    # Ensure "数据表" directory exists
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with connect("PROVINCE", env) as conn:
        market_data = fetch_all_metrics(conn, ranges)
        day_ahead_price = fetch_price_data(conn, ranges, "日前")

    rows = build_rows(dates, market_data, day_ahead_price)
    write_workbook(rows, output_path)

    print(f"date_ranges: {', '.join(f'{s.isoformat()}:{e.isoformat()}' for s, e in ranges)}")
    print(f"dates: {len(dates)}")
    print(f"rows: {len(rows)}")
    print(f"日前价格: {len(day_ahead_price)} hourly points")
    for name in [
        "日前负荷预测",
        "日前风电出力预测",
        "日前光伏出力预测",
        "日前联络线计划",
        "日前抽水蓄能",
        "日前新能源出力预测",
        "非市场化机组出力值",
        "日前电力电量供需平衡预测",
    ]:
        print(f"{name}: {len(market_data.get(name, {}))} hourly points")
    print(f"saved: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
