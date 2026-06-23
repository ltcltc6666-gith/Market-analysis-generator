#!/usr/bin/env python3
"""Fetch the third raw-data sheet (滚搓市场成交均价) from trade DB."""

from __future__ import annotations

from datetime import date, datetime, timedelta
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from fetch_market_disclosure_sheet import parse_anchor_date
from probe_database_sources import ENV_PATH, connect, fetch_all, load_env


ROOT = Path(__file__).resolve().parents[2]
DEFAULT_OUTPUT = ROOT / "数据表" / "数据库获取_滚搓市场成交均价.xlsx"

HEADERS = [
    "交易日期",
    "标的开始日期",
    "标的结束日期",
    "时段",
    "总成交电量（日均）",
    "最高价",
    "最低价",
    "加权价格",
    "中位数价格",
]


def parse_date_expr(expr: str, anchor: date, latest: date) -> date:
    expr = expr.strip()
    if expr == "LATEST":
        return latest
    if expr == "D":
        return anchor
    if expr.startswith("D+") or expr.startswith("D-"):
        sign = 1 if expr[1] == "+" else -1
        return anchor + timedelta(days=sign * int(expr[2:]))
    return datetime.strptime(expr, "%Y-%m-%d").date()


def parse_rollmatch_ranges(env: dict[str, str], latest: date) -> list[tuple[date, date]]:
    anchor = parse_anchor_date(env)
    raw = env["ROLLMATCH_DATE_RANGES"]
    ranges = []
    for item in raw.split(","):
        start_raw, end_raw = item.split(":", 1)
        start = parse_date_expr(start_raw, anchor, latest)
        end = parse_date_expr(end_raw, anchor, latest)
        if end < start:
            raise ValueError(f"Invalid date range: {item}")
        ranges.append((start, end))
    return ranges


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


def fetch_latest_target_date(conn, province_id: int) -> date:
    rows = fetch_all(
        conn,
        """
        SELECT MAX(target_start_date) AS latest_date
        FROM t_pub_rollmatch_deal_total
        WHERE province_id = %s
        """,
        (province_id,),
    )
    latest = rows[0]["latest_date"]
    if latest is None:
        raise ValueError(f"No rollmatch data found for province_id={province_id}")
    return latest


def fetch_rows(conn, province_id: int, ranges: list[tuple[date, date]]):
    output_rows = []
    for start, end in ranges:
        rows = fetch_all(
            conn,
            """
            SELECT
                transaction_date,
                target_start_date,
                target_end_date,
                timeperiod,
                deal_energy_total,
                deal_price_max,
                deal_price_min,
                deal_price_avg,
                deal_price_median
            FROM t_pub_rollmatch_deal_total
            WHERE province_id = %s
              AND target_start_date BETWEEN %s AND %s
            ORDER BY target_start_date, transaction_date, timeperiod
            """,
            (province_id, start, end),
        )
        for row in rows:
            output_rows.append([
                row["transaction_date"],
                row["target_start_date"],
                row["target_end_date"],
                row["timeperiod"],
                to_float(row["deal_energy_total"]),
                to_float(row["deal_price_max"]),
                to_float(row["deal_price_min"]),
                to_float(row["deal_price_avg"]),
                to_float(row["deal_price_median"]),
            ])
    return output_rows


def write_workbook(rows, output_path: Path):
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "滚搓市场成交均价"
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
            elif cell.column in (1, 2, 3):
                cell.number_format = "yyyy-mm-dd"
            elif isinstance(cell.value, (int, float)) and cell.column >= 5:
                cell.number_format = "0.000"

    widths = [12, 14, 14, 10, 18, 12, 12, 12, 12]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, idx).column_letter].width = width

    ws.freeze_panes = "A2"
    wb.save(output_path)


def main() -> int:
    env = load_env(ENV_PATH)
    province_id = int(env.get("ROLLMATCH_PROVINCE_ID", "9"))
    output_path = Path(env.get("ROLLMATCH_OUTPUT", DEFAULT_OUTPUT))
    # Ensure "数据表" directory exists
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with connect("TARGET", env) as conn:
        latest = fetch_latest_target_date(conn, province_id)
        ranges = parse_rollmatch_ranges(env, latest)
        rows = fetch_rows(conn, province_id, ranges)

    write_workbook(rows, output_path)

    print(f"province_id: {province_id}")
    print(f"latest_target_start_date: {latest.isoformat()}")
    print(f"date_ranges: {', '.join(f'{s.isoformat()}:{e.isoformat()}' for s, e in ranges)}")
    print(f"rows: {len(rows)}")
    print(f"saved: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
