#!/usr/bin/env python3
"""Fetch the first raw-data sheet (分时市场披露) from province DB."""

from __future__ import annotations

from collections import defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from probe_database_sources import ENV_PATH, connect, fetch_all, load_env


ROOT = Path(__file__).resolve().parents[2]
DEFAULT_OUTPUT = ROOT / "数据表" / "数据库获取_分时市场披露.xlsx"

HEADERS = [
    "日期",
    "时间",
    "竞价空间",
    "开机容量预测",
    "机组负载率预测",
    "日前发电总出力预测",
    "日前新能源出力预测",
    "日前联络线计划",
    "日前负荷预测",
    "日前风电出力预测",
    "日前光伏出力预测",
    "日前抽水蓄能",
    "非市场化机组出力值",
    "日前电力电量供需平衡预测",
]

SOURCES = {
    "日前发电总出力预测": {
        "table": "t_public_gen_elec_predict",
        "date_col": "info_date",
        "time_col": "time_point",
        "value_col": "value",
        "deleted_col": "deleted",
    },
    "日前负荷预测": {
        "table": "t_public_load_predict",
        "date_col": "info_date",
        "time_col": "time_point",
        "value_col": "value",
    },
    "日前联络线计划": {
        "table": "t_public_tie_line",
        "date_col": "info_date",
        "time_col": "time_point",
        "value_col": "value",
    },
    "日前抽水蓄能": {
        "table": "t_public_recently_pumped_storage",
        "date_col": "info_date",
        "time_col": "time_point",
        "value_col": "value",
    },
    "非市场化机组出力值": {
        "table": "t_public_non_market_machine",
        "date_col": "info_date",
        "time_col": "time_point",
        "value_col": "value",
    },
    "日前电力电量供需平衡预测": {
        "table": "n_pub_dayahead_power_energy_supply_demand_balance_forecast",
        "date_col": "target_date",
        "time_col": "time_period",
        "value_col": "balance_forecast",
    },
}

NEW_ENERGY_TYPES = {
    "日前新能源出力预测": "新能源",
    "日前风电出力预测": "风电",
    "日前光伏出力预测": "光电",
}


def parse_anchor_date(env: dict[str, str]) -> date:
    raw = env.get("RAW_DATA_D")
    if raw:
        return datetime.strptime(raw, "%Y-%m-%d").date()
    return date.today()


def parse_date_expr(expr: str, anchor: date) -> date:
    expr = expr.strip()
    if expr == "D":
        return anchor
    if expr.startswith("D+") or expr.startswith("D-"):
        sign = 1 if expr[1] == "+" else -1
        return anchor + timedelta(days=sign * int(expr[2:]))
    return datetime.strptime(expr, "%Y-%m-%d").date()


def parse_date_ranges(env: dict[str, str], key: str = "MARKET_DISCLOSURE_DATE_RANGES") -> list[tuple[date, date]]:
    anchor = parse_anchor_date(env)
    raw = env[key]
    ranges = []
    for item in raw.split(","):
        start_raw, end_raw = item.split(":", 1)
        start = parse_date_expr(start_raw, anchor)
        end = parse_date_expr(end_raw, anchor)
        if end < start:
            raise ValueError(f"Invalid date range: {item}")
        ranges.append((start, end))
    return ranges


def expand_dates(ranges: list[tuple[date, date]]) -> list[date]:
    dates = []
    seen = set()
    for start, end in ranges:
        cur = start
        while cur <= end:
            if cur not in seen:
                seen.add(cur)
                dates.append(cur)
            cur += timedelta(days=1)
    return dates


def quarter_time_to_hour(value) -> int | None:
    if value is None:
        return None
    if hasattr(value, "hour"):
        hour = value.hour
        minute = value.minute
    else:
        text = str(value).strip()
        if not text:
            return None
        hour_raw, minute_raw = text.split(":")[:2]
        hour = int(hour_raw)
        minute = int(minute_raw)

    if minute not in (0, 15, 30, 45):
        return None
    if hour == 0 and minute == 0:
        return 24
    if minute == 0:
        return hour
    return hour + 1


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


def fetch_quarterly_source(conn, source: dict, ranges: list[tuple[date, date]], extra_where="", extra_params=()):
    result: dict[tuple[date, int], list[float]] = defaultdict(list)
    where_deleted = f" AND {source['deleted_col']} = 0" if source.get("deleted_col") else ""

    for start, end in ranges:
        sql = f"""
            SELECT
                {source['date_col']} AS info_date,
                {source['time_col']} AS time_point,
                {source['value_col']} AS value
            FROM `{source['table']}`
            WHERE {source['date_col']} BETWEEN %s AND %s
            {where_deleted}
            {extra_where}
            ORDER BY {source['date_col']}, {source['time_col']}
        """
        rows = fetch_all(conn, sql, (start, end, *extra_params))
        for row in rows:
            hour = quarter_time_to_hour(row["time_point"])
            value = to_float(row["value"])
            if hour is not None and value is not None:
                result[(row["info_date"], hour)].append(value)

    return {
        key: sum(values) / len(values)
        for key, values in result.items()
        if values
    }


def fetch_all_metrics(conn, ranges: list[tuple[date, date]]):
    data = {}
    for metric, source in SOURCES.items():
        data[metric] = fetch_quarterly_source(conn, source, ranges)

    new_energy_source = {
        "table": "t_public_new_energy",
        "date_col": "info_date",
        "time_col": "time_point",
        "value_col": "value",
    }
    for metric, energy_type in NEW_ENERGY_TYPES.items():
        data[metric] = fetch_quarterly_source(
            conn,
            new_energy_source,
            ranges,
            extra_where="AND type = %s",
            extra_params=(energy_type,),
        )
    return data


def metric(data: dict, name: str, d: date, hour: int) -> float | None:
    return data.get(name, {}).get((d, hour))


def calc_rows(dates: list[date], data: dict):
    rows = []
    for d in dates:
        for hour in range(1, 25):
            gen = metric(data, "日前发电总出力预测", d, hour)
            new_energy = metric(data, "日前新能源出力预测", d, hour)
            tie_line = metric(data, "日前联络线计划", d, hour)
            load = metric(data, "日前负荷预测", d, hour)
            wind = metric(data, "日前风电出力预测", d, hour)
            photovoltaic = metric(data, "日前光伏出力预测", d, hour)
            pumped = metric(data, "日前抽水蓄能", d, hour)
            non_market = metric(data, "非市场化机组出力值", d, hour)
            balance = metric(data, "日前电力电量供需平衡预测", d, hour)

            capacity = None
            if None not in (balance, load, new_energy, non_market, tie_line):
                capacity = balance + load - new_energy - non_market - tie_line

            bid_space = None
            if None not in (load, tie_line, new_energy, pumped):
                bid_space = load - tie_line - new_energy - pumped

            load_rate = None
            if capacity not in (None, 0) and bid_space is not None:
                load_rate = bid_space / capacity

            rows.append([
                d.isoformat(),
                f"{hour:02d}:00" if hour < 24 else "00:00",
                bid_space,
                capacity,
                load_rate,
                gen,
                new_energy,
                tie_line,
                load,
                wind,
                photovoltaic,
                pumped,
                non_market,
                balance,
            ])
    return rows


def write_workbook(rows, output_path: Path):
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "分时市场披露"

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
            elif isinstance(cell.value, (int, float)):
                cell.number_format = "0.0%" if cell.column == 5 else "0.0"

    widths = [12, 10, 14, 14, 14, 18, 18, 16, 14, 16, 16, 14, 18, 24]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, idx).column_letter].width = width

    ws.freeze_panes = "A2"
    wb.save(output_path)


def main() -> int:
    env = load_env(ENV_PATH)
    ranges = parse_date_ranges(env)
    dates = expand_dates(ranges)
    output_path = Path(env.get("MARKET_DISCLOSURE_OUTPUT", DEFAULT_OUTPUT))
    # Ensure "数据表" directory exists
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with connect("PROVINCE", env) as conn:
        data = fetch_all_metrics(conn, ranges)

    rows = calc_rows(dates, data)
    write_workbook(rows, output_path)

    print(f"date_ranges: {', '.join(f'{s.isoformat()}:{e.isoformat()}' for s, e in ranges)}")
    print(f"dates: {len(dates)}")
    print(f"rows: {len(rows)}")
    for name in [
        "日前发电总出力预测",
        "日前新能源出力预测",
        "日前风电出力预测",
        "日前光伏出力预测",
        "日前负荷预测",
        "日前联络线计划",
        "日前抽水蓄能",
        "非市场化机组出力值",
        "日前电力电量供需平衡预测",
    ]:
        print(f"{name}: {len(data.get(name, {}))} hourly points")
    print(f"saved: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
