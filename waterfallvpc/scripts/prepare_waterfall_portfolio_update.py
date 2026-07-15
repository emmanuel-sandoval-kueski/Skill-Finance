#!/usr/bin/env python3
"""Calculate a read-only Waterfall Reporting row map from Daily Portfolio CSV/XLSX."""

from __future__ import annotations

import argparse
import csv
import json
from collections import defaultdict
from datetime import datetime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path


MASTER_NAME = "Master Kueski Waterfall_Reporting - VPC.xlsx"
SHEET_NAME = "Waterfall Reporting"
DAILY_DIR = "Daily Portfolio"
PRODUCTS = {
    "cash": "Kueski Cash",
    "cash installments": "Kueski Cash Installments",
    "pay": "Kueski Pay",
}
STATUS_ALIASES = {
    "current": "current",
    "past due (1-5)": "pd_1_5",
    "past due (6-29)": "pd_6_29",
    "past due (30-59)": "pd_30_59",
    "past due (60-89)": "pd_60_89",
    "past due (90-179)": "pd_90_179",
}
ACTIVE_PAY_STATUSES = {"current", "pd_1_5", "pd_6_29"}
OPERATIONAL_ROUNDING_TOLERANCE = Decimal("5.00")
ROW_LABELS = {
    18: "Kueski Cash nuevo - Current",
    19: "Kueski Cash nuevo - Past due 1-29",
    20: "Kueski Cash nuevo - 30-59",
    21: "Kueski Cash nuevo - 60-89",
    22: "Kueski Cash nuevo - 90-179",
    27: "Kueski Cash recurrente - Current",
    28: "Kueski Cash recurrente - Past due 1-29",
    29: "Kueski Cash recurrente - 30-59",
    30: "Kueski Cash recurrente - 60-89",
    31: "Kueski Cash recurrente - 90-179",
    38: "Kueski Cash Installments nuevo - Current",
    39: "Kueski Cash Installments nuevo - Past due 1-29",
    40: "Kueski Cash Installments nuevo - 30-59",
    41: "Kueski Cash Installments nuevo - 60-89",
    42: "Kueski Cash Installments nuevo - 90-179",
    47: "Kueski Cash Installments recurrente - Current",
    48: "Kueski Cash Installments recurrente - Past due 1-29",
    49: "Kueski Cash Installments recurrente - 30-59",
    50: "Kueski Cash Installments recurrente - 60-89",
    51: "Kueski Cash Installments recurrente - 90-179",
    73: "Kueski Pay nuevo - Current",
    74: "Kueski Pay nuevo - Past due 1-29 agregado, cero para no duplicar",
    75: "Kueski Pay nuevo - Past due 1-5",
    76: "Kueski Pay nuevo - Past due 6-29",
    77: "Kueski Pay nuevo - 30-59",
    78: "Kueski Pay nuevo - 60-89",
    79: "Kueski Pay nuevo - 90-179",
    83: "Kueski Pay nuevo - monto hasta 5,000",
    84: "Kueski Pay nuevo - monto 5,000 a 10,000",
    85: "Kueski Pay nuevo - monto 10,000 a 15,000",
    86: "Kueski Pay nuevo - monto 15,000 en adelante",
    90: "Kueski Pay nuevo - plazo hasta 60 dias",
    91: "Kueski Pay nuevo - plazo 61 a 90 dias",
    92: "Kueski Pay nuevo - plazo 91 a 150 dias",
    93: "Kueski Pay nuevo - plazo 151 a 180 dias",
    94: "Kueski Pay nuevo - plazo 181 a 200 dias",
    99: "Kueski Pay recurrente - Current",
    100: "Kueski Pay recurrente - Past due 1-29 agregado, cero para no duplicar",
    101: "Kueski Pay recurrente - Past due 1-5",
    102: "Kueski Pay recurrente - Past due 6-29",
    103: "Kueski Pay recurrente - 30-59",
    104: "Kueski Pay recurrente - 60-89",
    105: "Kueski Pay recurrente - 90-179",
    109: "Kueski Pay recurrente - monto hasta 5,000",
    110: "Kueski Pay recurrente - monto 5,000 a 10,000",
    111: "Kueski Pay recurrente - monto 10,000 a 15,000",
    112: "Kueski Pay recurrente - monto 15,000 en adelante",
    116: "Kueski Pay recurrente - plazo hasta 60 dias",
    117: "Kueski Pay recurrente - plazo 61 a 90 dias",
    118: "Kueski Pay recurrente - plazo 91 a 150 dias",
    119: "Kueski Pay recurrente - plazo 151 a 180 dias",
    120: "Kueski Pay recurrente - plazo 181 a 200 dias",
    145: "Kueski Pay nuevo - concentracion plazo 151 a 180 dias",
    146: "Kueski Pay recurrente - concentracion plazo 151 a 180 dias",
    151: "Kueski Pay nuevo - concentracion plazo 180+ dias",
    152: "Kueski Pay recurrente - concentracion plazo 180+ dias",
    170: "Kueski Pay nuevo - cruce >10,000 y plazo 151 a 180 dias",
    171: "Kueski Pay recurrente - cruce >10,000 y plazo 151 a 180 dias",
    173: "Kueski Pay nuevo - cruce >10,000 y plazo 180+ dias",
    174: "Kueski Pay recurrente - cruce >10,000 y plazo 180+ dias",
}


def load_workbook_readonly():
    try:
        from openpyxl import load_workbook
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise SystemExit("openpyxl is required. Use Codex bundled Python.") from exc
    return load_workbook, get_column_letter


def decimal_value(value) -> Decimal:
    if value is None:
        return Decimal("0")
    if isinstance(value, Decimal):
        return value
    if isinstance(value, (int, float)):
        text = str(value)
    else:
        text = str(value).strip().replace(",", "")
    if not text:
        return Decimal("0")
    try:
        return Decimal(text)
    except InvalidOperation as exc:
        raise ValueError(f"Non-numeric value: {value!r}") from exc


def money(value: Decimal) -> str:
    return format(value.quantize(Decimal("0.01")), "f")


def status_key(raw: str) -> str:
    key = (raw or "").strip().lower()
    if key not in STATUS_ALIASES:
        raise ValueError(f"Unknown LOAN_STATUS: {raw!r}")
    return STATUS_ALIASES[key]


def product_key(raw: str) -> str:
    key = (raw or "").strip().lower()
    if key not in PRODUCTS:
        raise ValueError(f"Unknown PRODUCT: {raw!r}")
    return key


def daily_portfolio_path(root: Path, portfolio_date: datetime) -> Path:
    daily_dir = root / DAILY_DIR
    for suffix in (".xlsx", ".csv"):
        expected = daily_dir / f"{portfolio_date:%Y-%m-%d}_part-0{suffix}"
        if expected.exists():
            return expected
    raise FileNotFoundError(
        f"No existe el portafolio exacto de dos días antes en CSV o XLSX: {daily_dir / f'{portfolio_date:%Y-%m-%d}_part-0'}"
    )


def find_waterfall_column(master_path: Path, waterfall_date: datetime) -> dict:
    load_workbook, get_column_letter = load_workbook_readonly()
    wb = load_workbook(master_path, read_only=True, data_only=False)
    try:
        ws = wb[SHEET_NAME]
        target_date = waterfall_date.date()
        for cell in next(ws.iter_rows(min_row=3, max_row=3)):
            value = cell.value
            if isinstance(value, datetime) and value.date() == target_date:
                return {
                    "column_index": cell.column,
                    "column_letter": get_column_letter(cell.column),
                    "cell": cell.coordinate,
                    "date": target_date.isoformat(),
                }
    finally:
        wb.close()
    raise ValueError(
        f"No encontré la fecha {waterfall_date:%Y-%m-%d} en la fila 3 de {SHEET_NAME}."
    )


def read_daily(daily_path: Path) -> list[dict]:
    if daily_path.suffix.lower() == ".csv":
        with daily_path.open(newline="", encoding="utf-8-sig") as handle:
            return list(csv.DictReader(handle))
    if daily_path.suffix.lower() in {".xlsx", ".xlsm"}:
        load_workbook, _ = load_workbook_readonly()
        workbook = load_workbook(daily_path, read_only=True, data_only=True)
        try:
            worksheet = workbook[workbook.sheetnames[0]]
            rows = worksheet.iter_rows(values_only=True)
            headers = [str(value).strip() for value in next(rows)]
            return [
                {headers[index]: value for index, value in enumerate(row)}
                for row in rows
                if any(value is not None for value in row)
            ]
        finally:
            workbook.close()
    raise ValueError(f"Unsupported Daily Portfolio file type: {daily_path}")


def sum_rows(rows: list[dict], product: str, statuses: set[str], column: str) -> Decimal:
    total = Decimal("0")
    for row in rows:
        if product_key(row["PRODUCT"]) != product:
            continue
        if status_key(row["LOAN_STATUS"]) not in statuses:
            continue
        total += decimal_value(row.get(column))
    return total


def summarize(rows: list[dict]) -> tuple[dict[int, Decimal], list[dict]]:
    values: dict[int, Decimal] = {}
    checks: list[dict] = []

    def put(row: int, value: Decimal) -> None:
        values[row] = value

    def check(name: str, calculated: Decimal, source: Decimal) -> None:
        difference = calculated - source
        is_exact = abs(difference) <= Decimal("0.01")
        is_operational_rounding = (
            not is_exact and abs(difference) <= OPERATIONAL_ROUNDING_TOLERANCE
        )
        checks.append(
            {
                "name": name,
                "calculated": money(calculated),
                "source": money(source),
                "difference": money(difference),
                "ok": is_exact or is_operational_rounding,
                "rounding_status": (
                    "exact"
                    if is_exact
                    else "operational_rounding"
                    if is_operational_rounding
                    else "difference"
                ),
            }
        )

    # Cash and Cash Installments delinquency blocks.
    blocks = [
        ("cash", "NEW", {18: "current", 19: "pd_1_29", 20: "pd_30_59", 21: "pd_60_89", 22: "pd_90_179"}),
        ("cash", "RECURRENT", {27: "current", 28: "pd_1_29", 29: "pd_30_59", 30: "pd_60_89", 31: "pd_90_179"}),
        ("cash installments", "NEW", {38: "current", 39: "pd_1_29", 40: "pd_30_59", 41: "pd_60_89", 42: "pd_90_179"}),
        ("cash installments", "RECURRENT", {47: "current", 48: "pd_1_29", 49: "pd_30_59", 50: "pd_60_89", 51: "pd_90_179"}),
    ]
    status_sets = {
        "current": {"current"},
        "pd_1_29": {"pd_1_5", "pd_6_29"},
        "pd_30_59": {"pd_30_59"},
        "pd_60_89": {"pd_60_89"},
        "pd_90_179": {"pd_90_179"},
    }
    for product, customer, row_map in blocks:
        col = f"PENDING_CAPITAL_{customer}"
        total = Decimal("0")
        for row_number, bucket in row_map.items():
            value = sum_rows(rows, product, status_sets[bucket], col)
            put(row_number, value)
            total += value
        source = sum_rows(rows, product, set(STATUS_ALIASES.values()), col)
        check(f"{PRODUCTS[product]} {customer}", total, source)

    # Kueski Pay delinquency blocks.
    pay_blocks = [
        ("NEW", {73: {"current"}, 74: set(), 75: {"pd_1_5"}, 76: {"pd_6_29"}, 77: {"pd_30_59"}, 78: {"pd_60_89"}, 79: {"pd_90_179"}}),
        ("RECURRENT", {99: {"current"}, 100: set(), 101: {"pd_1_5"}, 102: {"pd_6_29"}, 103: {"pd_30_59"}, 104: {"pd_60_89"}, 105: {"pd_90_179"}}),
    ]
    for customer, row_map in pay_blocks:
        col = f"PENDING_CAPITAL_{customer}"
        total = Decimal("0")
        for row_number, statuses in row_map.items():
            value = Decimal("0") if not statuses else sum_rows(rows, "pay", statuses, col)
            put(row_number, value)
            total += value
        source = sum_rows(rows, "pay", set(STATUS_ALIASES.values()), col)
        check(f"Kueski Pay {customer} delinquency", total, source)

    # Kueski Pay size buckets, only Current + 1-5 + 6-29.
    size_blocks = [
        ("NEW", {83: ["LOAN_AMOUNT_NEW_0_5000"], 84: ["LOAN_AMOUNT_NEW_5000_10000"], 85: ["LOAN_AMOUNT_NEW_10000_15000"], 86: ["LOAN_AMOUNT_NEW_15000_21000", "LOAN_AMOUNT_NEW_21000_50000"]}),
        ("RECURRENT", {109: ["LOAN_AMOUNT_RECURRENT_0_5000"], 110: ["LOAN_AMOUNT_RECURRENT_5000_10000"], 111: ["LOAN_AMOUNT_RECURRENT_10000_15000"], 112: ["LOAN_AMOUNT_RECURRENT_15000_21000", "LOAN_AMOUNT_RECURRENT_21000_50000"]}),
    ]
    for customer, row_map in size_blocks:
        total = Decimal("0")
        for row_number, columns in row_map.items():
            value = sum(sum_rows(rows, "pay", ACTIVE_PAY_STATUSES, column) for column in columns)
            put(row_number, value)
            total += value
        source = sum_rows(rows, "pay", ACTIVE_PAY_STATUSES, f"PENDING_CAPITAL_{customer}")
        check(f"Kueski Pay {customer} size buckets", total, source)

    # Kueski Pay initial term buckets, only Current + 1-5 + 6-29.
    term_blocks = [
        ("NEW", {90: ["LOAN_TERM_NEW_1_60"], 91: ["LOAN_TERM_NEW_61_90"], 92: ["LOAN_TERM_NEW_91_150"], 93: ["LOAN_TERM_NEW_151_180"], 94: ["LOAN_TERM_NEW_181_200"]}),
        ("RECURRENT", {116: ["LOAN_TERM_RECURRENT_1_60"], 117: ["LOAN_TERM_RECURRENT_61_90"], 118: ["LOAN_TERM_RECURRENT_91_150"], 119: ["LOAN_TERM_RECURRENT_151_180"], 120: ["LOAN_TERM_RECURRENT_181_200"]}),
    ]
    for customer, row_map in term_blocks:
        total = Decimal("0")
        for row_number, columns in row_map.items():
            value = sum(sum_rows(rows, "pay", ACTIVE_PAY_STATUSES, column) for column in columns)
            put(row_number, value)
            total += value
        source = sum_rows(rows, "pay", ACTIVE_PAY_STATUSES, f"PENDING_CAPITAL_{customer}")
        check(f"Kueski Pay {customer} term buckets", total, source)

    # Kueski Pay term concentration and special crosses.
    special_rows = {
        145: ["LOAN_TERM_NEW_151_180"],
        146: ["LOAN_TERM_RECURRENT_151_180"],
        151: ["LOAN_TERM_NEW_181_200", "LOAN_TERM_NEW_201_365"],
        152: ["LOAN_TERM_RECURRENT_181_200", "LOAN_TERM_RECURRENT_201_365"],
        170: ["LOAN_TERM_NEW_151_180xLOAN_AMOUNT_NEW_10000"],
        171: ["LOAN_TERM_RECURRENT_151_180xLOAN_AMOUNT_RECURRENT_10000"],
        173: ["LOAN_TERM_NEW_180_LOAN_AMOUNT_NEW_10000"],
        174: ["LOAN_TERM_RECURRENT_180_LOAN_AMOUNT_RECURRENT_10000"],
    }
    for row_number, columns in special_rows.items():
        value = sum(sum_rows(rows, "pay", ACTIVE_PAY_STATUSES, column) for column in columns)
        put(row_number, value)

    return values, checks


def build_report(root: Path, waterfall_date: datetime, daily_csv: Path | None = None) -> dict:
    master_path = root / MASTER_NAME
    portfolio_date = waterfall_date - timedelta(days=2)
    csv_path = daily_csv if daily_csv is not None else daily_portfolio_path(root, portfolio_date)
    if not csv_path.exists():
        raise FileNotFoundError(f"Daily Portfolio file not found: {csv_path}")
    target_column = find_waterfall_column(master_path, waterfall_date)
    rows = read_daily(csv_path)
    values, checks = summarize(rows)
    column_letter = target_column["column_letter"]
    return {
        "master": str(master_path),
        "sheet": SHEET_NAME,
        "waterfall_date": waterfall_date.date().isoformat(),
        "portfolio_date": portfolio_date.date().isoformat(),
        "daily_portfolio": str(csv_path),
        "target_column": target_column,
        "row_values": [
            {
                "row": row,
                "cell": f"{column_letter}{row}",
                "label": ROW_LABELS.get(row, ""),
                "value": money(value),
            }
            for row, value in sorted(values.items())
        ],
        "checks": checks,
        "all_checks_ok": all(item["ok"] for item in checks),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", required=True, type=Path, help="Waterfall root folder.")
    parser.add_argument("--waterfall-date", required=True, help="Waterfall date, YYYY-MM-DD.")
    parser.add_argument("--daily-csv", type=Path, help="Optional Daily Portfolio CSV/XLSX override.")
    parser.add_argument("--pretty", action="store_true", help="Pretty-print JSON.")
    args = parser.parse_args()

    waterfall_date = datetime.strptime(args.waterfall_date, "%Y-%m-%d")
    report = build_report(args.root, waterfall_date, args.daily_csv)
    print(json.dumps(report, ensure_ascii=False, indent=2 if args.pretty else None))
    return 0 if report["all_checks_ok"] else 2


if __name__ == "__main__":
    raise SystemExit(main())
