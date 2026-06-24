#!/usr/bin/env python3
"""Calculate all VPC workbook metrics for one monthly LLD folder."""

from __future__ import annotations

import argparse
import csv
import json
from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Dict, Optional, Sequence, Tuple


EXCLUDED_LOAN_STATUSES = {
    "fully paid",
    "sold",
    "past due (180<)",
    "pass due (180<)",
}
VPC_FIDEICOMISO = "Fideicomiso VPC : F/5761"
BBVA_FIDEICOMISO = "Fideicomiso BBVA"
RECURRENCES = ("Nuevo", "Recurrente")
RECURRENCE_KEEP = set(RECURRENCES)
CURRENT_PAR_1_29 = {
    "Par < 0",
    "Par 0",
    "Par 1-3",
    "Par 4-5",
    "Par 6-7",
    "Par 8-14",
    "Par 15-29",
}
PFI_CLASS_STATUSES = {"Current", "Past due (1-5)", "Past due (6-29)"}
PFI_HIGH_TICKET_AMOUNTS = {"10000-15000", "15000-21000", "21000-50000"}


@dataclass(frozen=True)
class ProductConfig:
    name: str
    filename_contains: str
    fideicomisos: Tuple[str, ...]
    status_map: Dict[str, str]


COMMON_STATUS_MAP = {
    "Par < 0": "Current",
    "Par 0": "Current",
    "Par 1-3": "Past due (1-29)",
    "Par 4-5": "Past due (1-29)",
    "Par 6-7": "Past due (1-29)",
    "Par 8-14": "Past due (1-29)",
    "Par 15-29": "Past due (1-29)",
}

PFI_STATUS_MAP = {
    "Par < 0": "Current",
    "Par 0": "Current",
    "Par 1-3": "Past due (1-5)",
    "Par 4-5": "Past due (1-5)",
    "Par 6-7": "Past due (6-29)",
    "Par 8-14": "Past due (6-29)",
    "Par 15-29": "Past due (6-29)",
}

PRODUCTS = (
    ProductConfig("Microloan", "Microloan", (VPC_FIDEICOMISO, BBVA_FIDEICOMISO), COMMON_STATUS_MAP),
    ProductConfig("Cash Installments", "Cash Installments", (VPC_FIDEICOMISO,), COMMON_STATUS_MAP),
    ProductConfig("Purchase Finance Ins", "Purchase Finance Ins", (VPC_FIDEICOMISO,), PFI_STATUS_MAP),
)


def first_existing(fieldnames: Sequence[str], aliases: Sequence[str]) -> Optional[str]:
    normalized = {field.strip(): field for field in fieldnames}
    for alias in aliases:
        if alias in normalized:
            return normalized[alias]
    return None


def parse_decimal(raw: str) -> Decimal:
    value = (raw or "").strip().replace(",", "")
    if not value:
        return Decimal("0")
    return Decimal(value)


def normalize_multiproduct(raw: str) -> str:
    value = (raw or "").strip().lower()
    if value == "true":
        return "Multiproduct"
    if value == "false":
        return "No multiproduct"
    return "(blank)"


def infer_period_from_folder(folder: Path) -> tuple[int, int]:
    parts = folder.name.strip().split()
    if len(parts) >= 2 and parts[0].isdigit() and parts[1].isdigit():
        return int(parts[0]), int(parts[1])
    raise ValueError(f"Could not infer year/month from folder name {folder.name!r}")


class Aggregator:
    def __init__(self) -> None:
        self.balance: Dict[Tuple[str, str, str, str], Decimal] = defaultdict(Decimal)
        self.loans: Dict[Tuple[str, str, str, str], set[str]] = defaultdict(set)
        self.orig_loans: Dict[Tuple[str, str, str, str], set[str]] = defaultdict(set)
        self.orig_capital: Dict[Tuple[str, str, str, str], Dict[str, Decimal]] = defaultdict(dict)
        self.current_par_loans: Dict[Tuple[str, str, str, str], set[str]] = defaultdict(set)
        self.pfi_class: Dict[Tuple[str, str, str, str], Decimal] = defaultdict(Decimal)
        self.files_processed: list[str] = []
        self.warnings: list[str] = []
        self.rows_seen = 0
        self.portfolio_rows_used = 0
        self.origination_rows_used = 0
        self.current_par_rows_used = 0
        self.pfi_class_rows_used = 0
        self.parse_errors = 0


def product_for_file(path: Path) -> Optional[ProductConfig]:
    lower = path.name.lower()
    for product in PRODUCTS:
        if product.filename_contains.lower() in lower:
            return product
    return None


def process_file(path: Path, product: ProductConfig, agg: Aggregator, activity_year: int, activity_month: int) -> None:
    with path.open("r", newline="", encoding="utf-8-sig") as handle:
        reader = csv.DictReader(handle)
        if not reader.fieldnames:
            agg.warnings.append(f"{path.name}: empty CSV or missing header")
            return

        fields = reader.fieldnames
        serial_col = first_existing(fields, ("serial_pagare",))
        fideicomiso_col = first_existing(fields, ("fideicomiso",))
        recurrence_col = first_existing(fields, ("recurrencia_VPC", "recurrencia_vpc"))
        loan_status_col = first_existing(fields, ("loan_status",))
        user_status_col = first_existing(fields, ("user_status",))
        balance_col = first_existing(fields, ("saldo_pendiente_de_capital", "saldo_pendiente_de_capital_capital_en_deuda"))
        multiproduct_col = first_existing(fields, ("is_multiproduct_user",))
        capital_col = first_existing(fields, ("capital_prestado",))
        activity_year_col = first_existing(fields, ("activity_year", "anio_prestamo_depositado"))
        activity_month_col = first_existing(fields, ("activity_month", "mes_prestamo_depositado"))
        amount_class_col = first_existing(fields, ("clasificacion_monto",))
        term_class_col = first_existing(fields, ("clasificacion_plazo",))

        required_portfolio = [serial_col, fideicomiso_col, recurrence_col, loan_status_col, user_status_col, balance_col]
        required_origination = [serial_col, fideicomiso_col, recurrence_col, multiproduct_col, capital_col, activity_year_col, activity_month_col]
        required_current_par = [serial_col, fideicomiso_col, recurrence_col, loan_status_col, user_status_col, multiproduct_col]
        required_pfi_class = [
            loan_status_col,
            fideicomiso_col,
            recurrence_col,
            user_status_col,
            balance_col,
            amount_class_col,
            term_class_col,
        ]

        has_portfolio = all(required_portfolio)
        has_origination = all(required_origination)
        has_current_par = all(required_current_par)
        has_pfi_class = product.name == "Purchase Finance Ins" and all(required_pfi_class)

        if not has_portfolio:
            agg.warnings.append(f"{path.name}: missing columns for portfolio metric")
        if not has_origination:
            agg.warnings.append(f"{path.name}: missing columns for origination metric")
        if not has_current_par:
            agg.warnings.append(f"{path.name}: missing columns for Loans Current + Par 1-29 metric")
        if product.name == "Purchase Finance Ins" and not has_pfi_class:
            agg.warnings.append(f"{path.name}: missing columns for PFI classification metric")

        allowed_fideicomisos = set(product.fideicomisos)
        for row_num, row in enumerate(reader, start=2):
            agg.rows_seen += 1

            serial = (row.get(serial_col) or "").strip() if serial_col else ""
            fideicomiso = (row.get(fideicomiso_col) or "").strip() if fideicomiso_col else ""
            recurrence = (row.get(recurrence_col) or "").strip() if recurrence_col else ""
            loan_status = (row.get(loan_status_col) or "").strip() if loan_status_col else ""
            raw_user_status = (row.get(user_status_col) or "").strip() if user_status_col else ""

            if has_portfolio:
                if loan_status.lower() not in EXCLUDED_LOAN_STATUSES and fideicomiso in allowed_fideicomisos and recurrence in RECURRENCE_KEEP:
                    if serial:
                        try:
                            amount = parse_decimal(row.get(balance_col, ""))
                        except InvalidOperation:
                            agg.parse_errors += 1
                        else:
                            status = product.status_map.get(raw_user_status, raw_user_status or "(blank)")
                            key = (product.name, fideicomiso, recurrence, status)
                            agg.balance[key] += amount
                            agg.loans[key].add(serial)
                            agg.portfolio_rows_used += 1
                    else:
                        agg.warnings.append(f"{path.name}:{row_num}: blank serial_pagare skipped")

            if has_origination:
                row_year = (row.get(activity_year_col) or "").strip()
                row_month = (row.get(activity_month_col) or "").strip()
                if (
                    row_year == str(activity_year)
                    and row_month == str(activity_month)
                    and fideicomiso == VPC_FIDEICOMISO
                    and recurrence in RECURRENCE_KEEP
                ):
                    if serial:
                        multiproduct = normalize_multiproduct(row.get(multiproduct_col, ""))
                        key = (product.name, VPC_FIDEICOMISO, recurrence, multiproduct)
                        try:
                            capital = parse_decimal(row.get(capital_col, ""))
                        except InvalidOperation:
                            agg.parse_errors += 1
                        else:
                            agg.orig_loans[key].add(serial)
                            agg.orig_capital[key].setdefault(serial, capital)
                            agg.origination_rows_used += 1
                    else:
                        agg.warnings.append(f"{path.name}:{row_num}: blank serial_pagare skipped in origination")

            if has_current_par:
                if (
                    loan_status.lower() not in EXCLUDED_LOAN_STATUSES
                    and fideicomiso == VPC_FIDEICOMISO
                    and recurrence in RECURRENCE_KEEP
                    and raw_user_status in CURRENT_PAR_1_29
                ):
                    if serial:
                        multiproduct = normalize_multiproduct(row.get(multiproduct_col, ""))
                        key = (product.name, VPC_FIDEICOMISO, recurrence, multiproduct)
                        agg.current_par_loans[key].add(serial)
                        agg.current_par_rows_used += 1
                    else:
                        agg.warnings.append(f"{path.name}:{row_num}: blank serial_pagare skipped in Current + Par 1-29")

            if has_pfi_class:
                grouped_status = PFI_STATUS_MAP.get(raw_user_status)
                if (
                    loan_status.lower() not in EXCLUDED_LOAN_STATUSES
                    and fideicomiso == VPC_FIDEICOMISO
                    and recurrence in RECURRENCE_KEEP
                    and grouped_status in PFI_CLASS_STATUSES
                ):
                    try:
                        amount = parse_decimal(row.get(balance_col, ""))
                    except InvalidOperation:
                        agg.parse_errors += 1
                    else:
                        amount_class = (row.get(amount_class_col) or "").strip() or "(blank)"
                        term_class = (row.get(term_class_col) or "").strip() or "(blank)"
                        agg.pfi_class[(recurrence, grouped_status, amount_class, term_class)] += amount
                        agg.pfi_class_rows_used += 1

    agg.files_processed.append(path.name)


def build_portfolio_rows(agg: Aggregator) -> dict:
    balance_out: dict[str, str] = {}
    loans_out: dict[str, int] = {}

    def add_row(product: str, fideicomiso: str, recurrence: str, status: str, status_keys: list[str]) -> None:
        amount = sum((agg.balance.get((product, fideicomiso, recurrence, sk), Decimal("0")) for sk in status_keys), Decimal("0"))
        loan_set: set[str] = set()
        for sk in status_keys:
            loan_set.update(agg.loans.get((product, fideicomiso, recurrence, sk), set()))
        key = f"{product}|{fideicomiso}|{recurrence}|{status}"
        balance_out[key] = f"{amount:.2f}"
        loans_out[key] = len(loan_set)

    for product in PRODUCTS:
        statuses = sorted({key[3] for key in agg.balance if key[0] == product.name})
        for fideicomiso in product.fideicomisos:
            for recurrence in RECURRENCES:
                for status in statuses:
                    add_row(product.name, fideicomiso, recurrence, status, [status])
                add_row(product.name, fideicomiso, recurrence, f"Total {recurrence}", statuses)
            all_keys = [(rec, st) for rec in RECURRENCES for st in statuses]
            amount = sum((agg.balance.get((product.name, fideicomiso, rec, st), Decimal("0")) for rec, st in all_keys), Decimal("0"))
            loan_set: set[str] = set()
            for rec, st in all_keys:
                loan_set.update(agg.loans.get((product.name, fideicomiso, rec, st), set()))
            label = "Total fideicomiso" if product.name == "Microloan" and fideicomiso == BBVA_FIDEICOMISO else "TOTAL"
            if product.name != "Microloan":
                label = "Total producto"
            key = f"{product.name}|{fideicomiso}|TOTAL|{label}"
            balance_out[key] = f"{amount:.2f}"
            loans_out[key] = len(loan_set)

    micro_statuses = sorted({key[3] for key in agg.balance if key[0] == "Microloan"})
    micro_amount = Decimal("0")
    micro_loans: set[str] = set()
    for fideicomiso in (VPC_FIDEICOMISO, BBVA_FIDEICOMISO):
        for recurrence in RECURRENCES:
            for status in micro_statuses:
                micro_amount += agg.balance.get(("Microloan", fideicomiso, recurrence, status), Decimal("0"))
                micro_loans.update(agg.loans.get(("Microloan", fideicomiso, recurrence, status), set()))
    balance_out["Microloan|Total combinado|TOTAL|Total producto"] = f"{micro_amount:.2f}"
    loans_out["Microloan|Total combinado|TOTAL|Total producto"] = len(micro_loans)

    return {"balance": balance_out, "loans": loans_out}


def build_origination(agg: Aggregator) -> dict:
    rows: dict[str, dict[str, str | int]] = {}
    for key, loan_set in agg.orig_loans.items():
        capital = sum(agg.orig_capital[key].values(), Decimal("0"))
        rows["|".join(key)] = {"loans": len(loan_set), "capital_prestado": f"{capital:.2f}"}
    return rows


def build_current_par(agg: Aggregator) -> dict:
    return {"|".join(key): len(value) for key, value in agg.current_par_loans.items()}


def build_pfi(agg: Aggregator) -> dict:
    amount_rows: Dict[Tuple[str, str], Decimal] = defaultdict(Decimal)
    term_rows: Dict[Tuple[str, str], Decimal] = defaultdict(Decimal)
    high_ticket_151_180: Dict[Tuple[str, str], Decimal] = defaultdict(Decimal)
    high_ticket_181_200: Dict[Tuple[str, str], Decimal] = defaultdict(Decimal)

    for (recurrence, _status, amount_class, term_class), value in agg.pfi_class.items():
        amount_rows[(recurrence, amount_class)] += value
        term_rows[(recurrence, term_class)] += value
        if amount_class in PFI_HIGH_TICKET_AMOUNTS and term_class == "151-180":
            high_ticket_151_180[(recurrence, amount_class)] += value
        if amount_class in PFI_HIGH_TICKET_AMOUNTS and term_class == "181-200":
            high_ticket_181_200[(recurrence, amount_class)] += value

    def stringify(source: Dict[Tuple[str, str], Decimal]) -> dict[str, str]:
        return {f"{recurrence}|{bucket}": f"{amount:.2f}" for (recurrence, bucket), amount in source.items()}

    return {
        "amount": stringify(amount_rows),
        "term": stringify(term_rows),
        "high_ticket_151_180": stringify(high_ticket_151_180),
        "high_ticket_181_200": stringify(high_ticket_181_200),
    }


def calculate(folder: Path, activity_year: int, activity_month: int) -> dict:
    agg = Aggregator()
    files = sorted(path for path in folder.glob("*.csv") if product_for_file(path))
    if not files:
        agg.warnings.append("No supported product CSV files found")

    for path in files:
        product = product_for_file(path)
        if product is not None:
            process_file(path, product, agg, activity_year, activity_month)

    return {
        "portfolio": build_portfolio_rows(agg),
        "origination": build_origination(agg),
        "current_par_1_29": build_current_par(agg),
        "pfi_classification": build_pfi(agg),
        "validation": {
            "files_processed": agg.files_processed,
            "rows_seen": agg.rows_seen,
            "portfolio_rows_used": agg.portfolio_rows_used,
            "origination_rows_used": agg.origination_rows_used,
            "current_par_rows_used": agg.current_par_rows_used,
            "pfi_class_rows_used": agg.pfi_class_rows_used,
            "parse_errors": agg.parse_errors,
            "warnings": agg.warnings,
            "activity_year": activity_year,
            "activity_month": activity_month,
        },
    }


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Calculate all VPC workbook metrics for one monthly folder.")
    parser.add_argument("folder", type=Path, help="Monthly LLD folder")
    parser.add_argument("--output", type=Path, help="Output JSON path")
    parser.add_argument("--activity-year", type=int, help="Origination year filter. Defaults to year in folder name.")
    parser.add_argument("--activity-month", type=int, help="Origination month filter. Defaults to month in folder name.")
    args = parser.parse_args(argv)

    folder = args.folder.expanduser()
    if not folder.is_dir():
        parser.error(f"Folder not found: {folder}")
    inferred_year, inferred_month = infer_period_from_folder(folder)
    activity_year = args.activity_year or inferred_year
    activity_month = args.activity_month or inferred_month

    result = calculate(folder, activity_year, activity_month)
    text = json.dumps(result, ensure_ascii=False, indent=2)
    if args.output:
        args.output.write_text(text + "\n", encoding="utf-8")
    else:
        print(text)
    return 1 if result["validation"]["parse_errors"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
