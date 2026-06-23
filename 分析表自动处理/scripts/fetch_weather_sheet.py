#!/usr/bin/env python3
"""Fetch the second raw-data sheet (天气) from weather DB."""

from __future__ import annotations

from collections import defaultdict
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from fetch_market_disclosure_sheet import expand_dates, parse_date_ranges
from probe_database_sources import ENV_PATH, connect, fetch_all, load_env


ROOT = Path(__file__).resolve().parents[2]
DEFAULT_OUTPUT = ROOT / "数据表" / "数据库获取_天气.xlsx"

HEADERS = ["日期", "时间", "风速", "光照", "温度", "降水"]

WEATHER_NAME_MAP = {
    "风速": "风速_城市加权",
    "光照": "地表短波辐射_城市加权",
    "温度": "温度_省内",
    "降水": "地表总降水_城市加权",
}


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


def parse_hour(value) -> int | None:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        hour = int(value)
    else:
        text = str(value).strip()
        if not text:
            return None
        if ":" in text:
            hour = int(text.split(":", 1)[0])
            return hour + 1
        else:
            hour = int(text)
    return 24 if hour == 0 else hour


def fetch_weather_data(conn, dates: list[date], province_id: int):
    wanted_names = tuple(WEATHER_NAME_MAP.values())
    placeholders = ", ".join(["%s"] * len(wanted_names))
    result: dict[str, dict[tuple[date, int], float]] = {
        metric: {} for metric in WEATHER_NAME_MAP
    }
    buckets: dict[str, dict[tuple[date, int], list[float]]] = {
        metric: defaultdict(list) for metric in WEATHER_NAME_MAP
    }
    reverse_map = {source_name: metric for metric, source_name in WEATHER_NAME_MAP.items()}

    for current_date in dates:
        rows = fetch_all(
            conn,
            f"""
            SELECT info_date, time_24, weather_name, value
            FROM weather_feature_ec_app
            WHERE province_id = %s
              AND info_date = %s
              AND is_recent = 1
              AND weather_name IN ({placeholders})
            ORDER BY info_date, time_24, weather_name
            """,
            (province_id, current_date, *wanted_names),
        )
        for row in rows:
            metric = reverse_map.get(row["weather_name"])
            hour = parse_hour(row["time_24"])
            value = to_float(row["value"])
            if metric and hour is not None and value is not None:
                buckets[metric][(row["info_date"], hour)].append(value)

    for metric, metric_buckets in buckets.items():
        result[metric] = {
            key: sum(values) / len(values)
            for key, values in metric_buckets.items()
            if values
        }
    return result


def build_rows(dates: list[date], data: dict[str, dict[tuple[date, int], float]]):
    rows = []
    for d in dates:
        for hour in range(1, 25):
            rows.append([
                d.strftime("%m/%d"),
                hour,
                data["风速"].get((d, hour)),
                data["光照"].get((d, hour)),
                data["温度"].get((d, hour)),
                data["降水"].get((d, hour)),
            ])
    return rows


def write_workbook(rows, output_path: Path):
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "天气"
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
                cell.number_format = "0.000"

    widths = [10, 8, 12, 12, 12, 12]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, idx).column_letter].width = width

    ws.freeze_panes = "A2"
    wb.save(output_path)


def main() -> int:
    env = load_env(ENV_PATH)
    date_range_key = "WEATHER_DATE_RANGES" if env.get("WEATHER_DATE_RANGES") else "MARKET_DISCLOSURE_DATE_RANGES"
    ranges = parse_date_ranges(env, date_range_key)
    dates = expand_dates(ranges)
    province_id = int(env.get("PROVINCE_ID", "12"))
    output_path = Path(env.get("WEATHER_OUTPUT", DEFAULT_OUTPUT))
    # Ensure "数据表" directory exists
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with connect("WEATHER", env) as conn:
        data = fetch_weather_data(conn, dates, province_id)

    rows = build_rows(dates, data)
    write_workbook(rows, output_path)

    print(f"province_id: {province_id}")
    print(f"date_range_key: {date_range_key}")
    print(f"date_ranges: {', '.join(f'{s.isoformat()}:{e.isoformat()}' for s, e in ranges)}")
    print(f"dates: {len(dates)}")
    print(f"rows: {len(rows)}")
    for metric in HEADERS[2:]:
        print(f"{metric}: {len(data.get(metric, {}))} hourly points")
    print(f"saved: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
