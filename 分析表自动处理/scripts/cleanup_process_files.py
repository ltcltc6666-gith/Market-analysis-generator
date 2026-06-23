#!/usr/bin/env python3
"""Clean temporary database source workbooks after successful generation."""

from __future__ import annotations

from pathlib import Path


ROOT = Path(__file__).resolve().parents[2]
DATA_DIR = ROOT / "数据表"

PROCESS_FILES = [
    "数据库获取_分时市场披露.xlsx",
    "数据库获取_天气.xlsx",
    "数据库获取_滚搓市场成交均价.xlsx",
    "数据库获取_出清价格.xlsx",
    "数据库获取_分日价格分析.xlsx",
]


def cleanup_process_files(data_dir: Path = DATA_DIR) -> list[Path]:
    deleted = []
    for filename in PROCESS_FILES:
        path = data_dir / filename
        if path.exists():
            path.unlink()
            deleted.append(path)
    return deleted


def main() -> int:
    deleted = cleanup_process_files()
    if deleted:
        print("deleted process files:")
        for path in deleted:
            print(f"- {path}")
    else:
        print("no process files to delete")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
