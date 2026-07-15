#!/usr/bin/env python3
"""Fetch Banxico/SIE UDI value and write it into the Master Waterfall workbook."""

from __future__ import annotations

import argparse
import csv
import json
import sys
from datetime import datetime, timedelta
from decimal import Decimal, InvalidOperation
from io import StringIO
from pathlib import Path
from urllib.parse import urlencode
from urllib.request import Request, urlopen

from prepare_waterfall_portfolio_update import MASTER_NAME, SHEET_NAME


UDI_ROW = 6
UDI_SERIES = "SP68257"
BANXICO_SIE_CSV_URL = (
    "https://www.banxico.org.mx/SieInternet/consultarDirectorioInternetAction.do"
    "?accion=consultarSeries"
)


def load_openpyxl():
    try:
        from openpyxl import load_workbook
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise SystemExit("openpyxl is required. Use Codex bundled Python.") from exc
    return load_workbook, get_column_letter


def parse_date(value: str) -> datetime:
    return datetime.strptime(value, "%Y-%m-%d")


def parse_decimal(value: str) -> Decimal:
    try:
        number = Decimal(value.replace(",", "").strip())
    except (InvalidOperation, AttributeError) as exc:
        raise argparse.ArgumentTypeError(f"Invalid numeric value: {value!r}") from exc
    if number <= 0:
        raise argparse.ArgumentTypeError("Numeric value must be greater than zero.")
    return number


def find_waterfall_column(worksheet, waterfall_date: datetime, get_column_letter) -> dict:
    target_date = waterfall_date.date()
    for cell in next(worksheet.iter_rows(min_row=3, max_row=3)):
        value = cell.value
        if isinstance(value, datetime) and value.date() == target_date:
            column_letter = get_column_letter(cell.column)
            return {
                "column_index": cell.column,
                "column_letter": column_letter,
                "date_cell": cell.coordinate,
                "target_cell": f"{column_letter}{UDI_ROW}",
            }
    raise ValueError(f"Date {waterfall_date:%Y-%m-%d} was not found in row 3 of {SHEET_NAME}.")


def fetch_banxico_udi(source_date: datetime) -> Decimal:
    form = {
        "idCuadro": "CP150",
        "sector": "8",
        "version": "3",
        "locale": "es",
        "anoInicial": str(source_date.year),
        "anoFinal": str(source_date.year),
        "tipoInformacion": "5,1",
        "formatoHorizontal": "false",
        "metadatosWeb": "true",
        "series": UDI_SERIES,
        "formatoCSV.x": "1",
        "formatoCSV.y": "1",
    }
    body = urlencode(form).encode("ascii")
    request = Request(
        BANXICO_SIE_CSV_URL,
        data=body,
        headers={
            "Content-Type": "application/x-www-form-urlencoded",
            "User-Agent": "Codex Waterfall VPC automation",
        },
        method="POST",
    )
    with urlopen(request, timeout=30) as response:
        content = response.read().decode("iso-8859-1")

    target = source_date.strftime("%d/%m/%Y")
    reader = csv.reader(StringIO(content))
    for row in reader:
        if len(row) >= 2 and row[0].strip() == target:
            return parse_decimal(row[1])

    raise ValueError(
        f"Banxico/SIE series {UDI_SERIES} did not include UDI for {source_date:%Y-%m-%d}."
    )


def write_udi(root: Path, waterfall_date: datetime, udi_value: Decimal | None = None) -> dict:
    master_path = root / MASTER_NAME
    if not master_path.exists():
        raise FileNotFoundError(f"Master workbook not found: {master_path}")

    source_date = waterfall_date - timedelta(days=1)
    source = "manual"
    if udi_value is None:
        udi_value = fetch_banxico_udi(source_date)
        source = "Banxico/SIE CP150 SP68257"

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
        worksheet[target_cell] = float(udi_value)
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
        "udi_source_date": source_date.date().isoformat(),
        "source": source,
        "series": UDI_SERIES,
        "target_column": target["column_letter"],
        "date_cell": target["date_cell"],
        "target_cell": target_cell,
        "before": before,
        "written_value": str(udi_value),
        "verified_value": verified_value,
        "verified_number_format": verified_format,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", required=True, type=Path, help="Waterfall root folder.")
    parser.add_argument("--waterfall-date", required=True, help="Waterfall date, YYYY-MM-DD.")
    parser.add_argument(
        "--udi-value",
        type=parse_decimal,
        help="Optional approved UDI value. If omitted, the value is fetched from Banxico/SIE.",
    )
    parser.add_argument("--pretty", action="store_true", help="Pretty-print JSON.")
    args = parser.parse_args()

    result = write_udi(args.root, parse_date(args.waterfall_date), args.udi_value)
    print(json.dumps(result, ensure_ascii=False, indent=2 if args.pretty else None, default=str))
    return 0


if __name__ == "__main__":
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    raise SystemExit(main())
