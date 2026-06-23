#!/usr/bin/env python3
"""Run the full database-to-market-analysis pipeline."""

from __future__ import annotations

import subprocess
import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parents[2]
SCRIPT_DIR = Path(__file__).resolve().parent
DATA_DIR = ROOT / "数据表"

FETCH_SCRIPTS = [
    "fetch_market_disclosure_sheet.py",
    "fetch_weather_sheet.py",
    "fetch_rollmatch_deal_sheet.py",
    "fetch_clear_price_sheet.py",
    "fetch_daily_price_analysis_sheet.py",
]


def run_step(label: str, args: list[str]) -> None:
    print(f"\n== {label} ==")
    subprocess.run(args, cwd=ROOT, check=True)


def newest(pattern: str) -> Path | None:
    matches = sorted(DATA_DIR.glob(pattern), key=lambda p: p.stat().st_mtime)
    return matches[-1] if matches else None


def main() -> int:
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    python = sys.executable
    for script in FETCH_SCRIPTS:
        run_step(script, [python, str(SCRIPT_DIR / script)])

    run_step("combine raw workbook", [python, str(SCRIPT_DIR / "combine_database_raw_sheets.py")])
    raw_workbook = newest("数据库获取_原始数据合并_*.xlsx")
    if raw_workbook is None:
        raise FileNotFoundError("未找到合并后的原始数据工作簿：数据表/数据库获取_原始数据合并_*.xlsx")

    run_step("validate raw workbook", [python, str(SCRIPT_DIR / "validate_raw_workbook.py"), str(raw_workbook)])

    run_step("generate market analysis workbook", [python, str(SCRIPT_DIR / "generate_market_analysis.py"), str(raw_workbook)])
    market_workbook = newest("市场分析表*.xlsx")
    if market_workbook is None:
        raise FileNotFoundError("未找到生成后的市场分析表：数据表/市场分析表*.xlsx")

    run_step(
        "validate market analysis workbook",
        [python, str(SCRIPT_DIR / "validate_market_analysis_workbook.py"), str(market_workbook)],
    )
    run_step("cleanup process files", [python, str(SCRIPT_DIR / "cleanup_process_files.py")])

    print("\nDONE")
    print(f"raw workbook: {raw_workbook}")
    print(f"market analysis workbook: {market_workbook}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
