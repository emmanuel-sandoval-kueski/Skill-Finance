#!/usr/bin/env python3
"""Inventory VPC Waterfall inputs without modifying files."""

from __future__ import annotations

import argparse
import csv
import json
from pathlib import Path


DEFAULT_MASTER = "Master Kueski Waterfall_Reporting - VPC.xlsx"
DEFAULT_DAILY_DIR = "Daily Portfolio"


def get_openpyxl():
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise SystemExit(
            "openpyxl is required to inspect Excel files. Use Codex bundled Python "
            "or install openpyxl in the Python environment."
        ) from exc
    return load_workbook


def latest_csv(daily_dir: Path) -> Path | None:
    files = sorted(
        daily_dir.glob("*.csv"),
        key=lambda path: (path.stat().st_mtime, path.name),
        reverse=True,
    )
    return files[0] if files else None


def inspect_daily(csv_path: Path | None) -> dict:
    if csv_path is None:
        return {"exists": False}
    with csv_path.open(newline="", encoding="utf-8-sig") as handle:
        reader = csv.reader(handle)
        headers = next(reader, [])
        row_count = sum(1 for _ in reader)
    return {
        "exists": True,
        "path": str(csv_path),
        "name": csv_path.name,
        "row_count": row_count,
        "column_count": len(headers),
        "columns": headers,
    }


def inspect_master(master_path: Path) -> dict:
    if not master_path.exists():
        return {"exists": False, "path": str(master_path)}

    load_workbook = get_openpyxl()
    workbook = load_workbook(master_path, read_only=True, data_only=False)
    try:
        sheets = []
        for worksheet in workbook.worksheets:
            formula_count = 0
            non_empty_count = 0
            for row in worksheet.iter_rows():
                for cell in row:
                    value = cell.value
                    if value is None:
                        continue
                    non_empty_count += 1
                    if isinstance(value, str) and value.startswith("="):
                        formula_count += 1
            sheets.append(
                {
                    "name": worksheet.title,
                    "max_row": worksheet.max_row,
                    "max_column": worksheet.max_column,
                    "non_empty_cells": non_empty_count,
                    "formula_cells": formula_count,
                }
            )
    finally:
        workbook.close()

    return {
        "exists": True,
        "path": str(master_path),
        "sheets": sheets,
    }


def inspect(root: Path, master_name: str, daily_dir_name: str) -> dict:
    master_path = root / master_name
    daily_dir = root / daily_dir_name
    latest_daily = latest_csv(daily_dir) if daily_dir.exists() else None
    return {
        "root": str(root),
        "root_exists": root.exists(),
        "daily_dir": {"exists": daily_dir.exists(), "path": str(daily_dir)},
        "latest_daily_portfolio": inspect_daily(latest_daily),
        "master": inspect_master(master_path),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", required=True, type=Path, help="Waterfall root folder.")
    parser.add_argument("--master", default=DEFAULT_MASTER, help="Master workbook filename.")
    parser.add_argument("--daily-dir", default=DEFAULT_DAILY_DIR, help="Daily Portfolio folder name.")
    parser.add_argument("--pretty", action="store_true", help="Pretty-print JSON.")
    args = parser.parse_args()

    result = inspect(args.root, args.master, args.daily_dir)
    print(json.dumps(result, ensure_ascii=False, indent=2 if args.pretty else None))
    return 0 if result["root_exists"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
