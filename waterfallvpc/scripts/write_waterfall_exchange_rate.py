#!/usr/bin/env python3
"""Write the approved USD/MXN exchange rate into the Master Waterfall workbook."""

from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path

from prepare_waterfall_portfolio_update import MASTER_NAME, SHEET_NAME


EXCHANGE_RATE_ROW = 5


def load_openpyxl():
    try:
        from openpyxl import load_workbook
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise SystemExit("openpyxl is required. Use Codex bundled Python.") from exc
    return load_workbook, get_column_letter


def parse_date(value: str) -> datetime:
    return datetime.strptime(value, "%Y-%m-%d")


def parse_rate(value: str) -> Decimal:
    try:
        rate = Decimal(value.replace(",", "").strip())
    except (InvalidOperation, AttributeError) as exc:
        raise argparse.ArgumentTypeError(f"Invalid exchange rate: {value!r}") from exc
    if rate <= 0:
        raise argparse.ArgumentTypeError("Exchange rate must be greater than zero.")
    return rate


def find_waterfall_column(worksheet, waterfall_date: datetime, get_column_letter) -> dict:
    target_date = waterfall_date.date()
    for cell in next(worksheet.iter_rows(min_row=3, max_row=3)):
        value = cell.value
        if isinstance(value, datetime) and value.date() == target_date:
            return {
                "column_index": cell.column,
                "column_letter": get_column_letter(cell.column),
                "date_cell": cell.coordinate,
                "target_cell": f"{get_column_letter(cell.column)}{EXCHANGE_RATE_ROW}",
            }
    raise ValueError(f"Date {waterfall_date:%Y-%m-%d} was not found in row 3 of {SHEET_NAME}.")


def write_exchange_rate(root: Path, waterfall_date: datetime, exchange_rate: Decimal) -> dict:
    master_path = root / MASTER_NAME
    if not master_path.exists():
        raise FileNotFoundError(f"Master workbook not found: {master_path}")

    source_date = waterfall_date - timedelta(days=1)
    load_workbook, get_column_letter = load_openpyxl()
    workbook = load_workbook(master_path)
    try:
        worksheet = workbook[SHEET_NAME]
        target = find_waterfall_column(worksheet, waterfall_date, get_column_letter)
        target_cell = target["target_cell"]
        before = worksheet[target_cell].value
        before_format = worksheet[target_cell].number_format
        if isinstance(before, str) and before.startswith("="):
            raise ValueError(f"{target_cell} contains a formula; refusing to overwrite it.")
        worksheet[target_cell] = float(exchange_rate)
        worksheet[target_cell].number_format = before_format
        workbook.save(master_path)
    finally:
        workbook.close()

    verify_workbook = load_workbook(master_path, data_only=False)
    try:
        verify_sheet = verify_workbook[SHEET_NAME]
        verified_value = verify_sheet[target_cell].value
        verified_format = verify_sheet[target_cell].number_format
    finally:
        verify_workbook.close()

    return {
        "master": str(master_path),
        "sheet": SHEET_NAME,
        "waterfall_date": waterfall_date.date().isoformat(),
        "exchange_rate_source_date": source_date.date().isoformat(),
        "target_column": target["column_letter"],
        "date_cell": target["date_cell"],
        "target_cell": target_cell,
        "before": before,
        "written_value": str(exchange_rate),
        "verified_value": verified_value,
        "verified_number_format": verified_format,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", required=True, type=Path, help="Waterfall root folder.")
    parser.add_argument("--waterfall-date", required=True, help="Waterfall date, YYYY-MM-DD.")
    parser.add_argument("--exchange-rate", required=True, type=parse_rate, help="Approved USD/MXN rate.")
    parser.add_argument("--pretty", action="store_true", help="Pretty-print JSON.")
    args = parser.parse_args()

    result = write_exchange_rate(args.root, parse_date(args.waterfall_date), args.exchange_rate)
    print(json.dumps(result, ensure_ascii=False, indent=2 if args.pretty else None, default=str))
    return 0


if __name__ == "__main__":
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    raise SystemExit(main())
