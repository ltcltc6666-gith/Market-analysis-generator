#!/usr/bin/env python3
"""Probe configured source databases for tables related to the raw-data workbook."""

from __future__ import annotations

import os
import re
import sys
from pathlib import Path

import pymysql


ROOT = Path(__file__).resolve().parents[2]
ENV_PATH = ROOT / ".env"


def load_env(path: Path) -> dict[str, str]:
    env = {}
    if not path.exists():
        raise FileNotFoundError(f"Missing env file: {path}")

    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        env[key.strip()] = value.strip().strip("'").strip('"')

    # Allow one-off runs to override the D-day anchor without editing .env.
    raw_data_d = os.environ.get("RAW_DATA_D", "").strip()
    if raw_data_d:
        env["RAW_DATA_D"] = raw_data_d
    return env


def connect(prefix: str, env: dict[str, str]):
    return pymysql.connect(
        host=env[f"{prefix}_DB_HOST"],
        port=int(env[f"{prefix}_DB_PORT"]),
        user=env[f"{prefix}_DB_USER"],
        password=env[f"{prefix}_DB_PASSWORD"],
        database=env[f"{prefix}_DB_DATABASE"],
        charset="utf8mb4",
        cursorclass=pymysql.cursors.DictCursor,
        connect_timeout=10,
        read_timeout=20,
    )


def fetch_all(conn, sql: str, params: tuple = ()):
    with conn.cursor() as cursor:
        cursor.execute(sql, params)
        return cursor.fetchall()


def probe_database(label: str, prefix: str, env: dict[str, str], pattern: re.Pattern[str]):
    database = env[f"{prefix}_DB_DATABASE"]
    print(f"\n== {label}: {database} ==")

    with connect(prefix, env) as conn:
        table_rows = fetch_all(
            conn,
            """
            SELECT table_name AS table_name, table_rows AS table_rows
            FROM information_schema.tables
            WHERE table_schema = %s
            ORDER BY table_name
            """,
            (database,),
        )
        print(f"tables: {len(table_rows)}")

        columns = fetch_all(
            conn,
            """
            SELECT
                table_name AS table_name,
                column_name AS column_name,
                data_type AS data_type,
                ordinal_position AS ordinal_position
            FROM information_schema.columns
            WHERE table_schema = %s
            ORDER BY table_name, ordinal_position
            """,
            (database,),
        )

        columns_by_table: dict[str, list[dict]] = {}
        for row in columns:
            columns_by_table.setdefault(row["table_name"], []).append(row)

        candidates = []
        for table in table_rows:
            table_name = table["table_name"]
            col_names = [c["column_name"] for c in columns_by_table.get(table_name, [])]
            haystack = " ".join([table_name, *col_names])
            if pattern.search(haystack):
                candidates.append((table, col_names))

        print(f"candidate_tables: {len(candidates)}")
        for table, col_names in candidates[:80]:
            preview_cols = ", ".join(col_names[:24])
            row_est = table.get("table_rows")
            print(f"- {table['table_name']} rows~{row_est}: {preview_cols}")

        if len(candidates) > 80:
            print(f"... {len(candidates) - 80} more candidate tables omitted")

        province_id = env.get("PROVINCE_ID")
        province_tables = [
            table
            for table, col_names in candidates
            if any(col.lower() == "province_id" for col in col_names)
        ]
        if province_id and province_tables:
            print(f"\nprovince_id={province_id} quick counts:")
            for table in province_tables[:20]:
                table_name = table["table_name"]
                try:
                    rows = fetch_all(
                        conn,
                        f"SELECT COUNT(*) AS cnt FROM `{table_name}` WHERE province_id = %s",
                        (province_id,),
                    )
                    print(f"- {table_name}: {rows[0]['cnt']}")
                except Exception as exc:
                    print(f"- {table_name}: count failed ({type(exc).__name__})")


def main() -> int:
    env = {**os.environ, **load_env(ENV_PATH)}

    province_pattern = re.compile(
        r"price|market|clear|trade|deal|bid|load|forecast|spread|"
        r"日前|实时|出清|价差|分时|披露|交易|成交|均价|竞价|负荷|新能源|联络线|风电|光伏",
        re.IGNORECASE,
    )
    weather_pattern = re.compile(
        r"weather|wind|solar|light|temp|rain|precip|forecast|"
        r"天气|风速|光照|温度|降水|降雨",
        re.IGNORECASE,
    )

    try:
        probe_database("province", "PROVINCE", env, province_pattern)
        probe_database("weather", "WEATHER", env, weather_pattern)
    except pymysql.MySQLError as exc:
        print(f"database probe failed: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 2

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
