#!/usr/bin/env python3
"""Calculate VPC loan-level metrics by product segment."""

from __future__ import annotations

import argparse
import csv
import json
from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Dict, Optional, Sequence, Tuple


EXCLUDED_LOAN_STATUSES = {
    "fully paid",
    "sold",
    "past due (180<)",
    "pass due (180<)",
}
VPC_FIDEICOMISO = "Fideicomiso VPC : F/5761"
PRODUCT_GROUPS = ("Microloan", "Cash Installments", "Purchase Finance Ins", "Multiproduct")
METRIC_ORDER = (
    "weighted avg loan term",
    "max loan term",
    "min loan term",
    "avg loan amount",
    "min loan amount",
    "max loan amount",
    "weighted avg interest rate",
    "max interest rate",
    "min interest rate",
    "weighted avg k score",
)


@dataclass(frozen=True)
class ProductConfig:
    name: str
    filename_contains: str


PRODUCTS = (
    ProductConfig("Microloan", "Microloan"),
    ProductConfig("Cash Installments", "Cash Installments"),
    ProductConfig("Purchase Finance Ins", "Purchase Finance Ins"),
)


@dataclass(frozen=True)
class LoanRecord:
    amount: Decimal
    term: Decimal
    interest_rate: Decimal
    score: Decimal


def first_existing(fieldnames: Sequence[str], aliases: Sequence[str]) -> Optional[str]:
    normalized = {field.strip(): field for field in fieldnames}
    for alias in aliases:
        if alias in normalized:
            return normalized[alias]
    return None


def parse_decimal(raw: str) -> Decimal:
    value = (raw or "").strip().replace(",", "")
    if not value:
        raise InvalidOperation
    return Decimal(value)


def normalize_bool(raw: str) -> Optional[bool]:
    value = (raw or "").strip().lower()
    if value == "true":
        return True
    if value == "false":
        return False
    return None


def product_for_file(path: Path) -> Optional[ProductConfig]:
    lower = path.name.lower()
    for product in PRODUCTS:
        if product.filename_contains.lower() in lower:
            return product
    return None


def round4(value: Decimal) -> str:
    return str(value.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP))


def calculate(folder: Path) -> dict:
    loans_by_group: Dict[str, Dict[str, LoanRecord]] = defaultdict(dict)
    files_processed: list[str] = []
    warnings: list[str] = []
    rows_seen = 0
    rows_used = 0
    parse_errors = 0
    skipped_blank_serial = 0

    files = sorted(path for path in folder.glob("*.csv") if product_for_file(path))
    if not files:
        warnings.append("No supported product CSV files found")

    for path in files:
        product = product_for_file(path)
        if product is None:
            continue

        with path.open("r", newline="", encoding="utf-8-sig") as handle:
            reader = csv.DictReader(handle)
            if not reader.fieldnames:
                warnings.append(f"{path.name}: empty CSV or missing header")
                continue

            serial_col = first_existing(reader.fieldnames, ("serial_pagare",))
            fideicomiso_col = first_existing(reader.fieldnames, ("fideicomiso",))
            multiproduct_col = first_existing(reader.fieldnames, ("is_multiproduct_user",))
            loan_status_col = first_existing(reader.fieldnames, ("loan_status",))
            amount_col = first_existing(reader.fieldnames, ("loan_amount", "capital_prestado"))
            if product.name == "Microloan":
                term_col = first_existing(reader.fieldnames, ("plazo_de_prestamo",))
            else:
                term_col = first_existing(reader.fieldnames, ("plazo_prestamo",))
            interest_col = first_existing(reader.fieldnames, ("interest_rate", "tasa_de_interes_ordinario"))
            score_col = first_existing(reader.fieldnames, ("loan_score",))

            required = [
                serial_col,
                fideicomiso_col,
                multiproduct_col,
                loan_status_col,
                amount_col,
                term_col,
                interest_col,
                score_col,
            ]
            if not all(required):
                warnings.append(f"{path.name}: missing required metric columns")
                continue

            for row in reader:
                rows_seen += 1
                if (row.get(loan_status_col) or "").strip().lower() in EXCLUDED_LOAN_STATUSES:
                    continue
                if (row.get(fideicomiso_col) or "").strip() != VPC_FIDEICOMISO:
                    continue

                multiproduct = normalize_bool(row.get(multiproduct_col, ""))
                if multiproduct is None:
                    continue

                group = "Multiproduct" if multiproduct else product.name
                serial = (row.get(serial_col) or "").strip()
                if not serial:
                    skipped_blank_serial += 1
                    continue
                if serial in loans_by_group[group]:
                    continue

                try:
                    record = LoanRecord(
                        amount=parse_decimal(row.get(amount_col, "")),
                        term=parse_decimal(row.get(term_col, "")),
                        interest_rate=parse_decimal(row.get(interest_col, "")),
                        score=parse_decimal(row.get(score_col, "")),
                    )
                except InvalidOperation:
                    parse_errors += 1
                    continue

                loans_by_group[group][serial] = record
                rows_used += 1

        files_processed.append(path.name)

    if skipped_blank_serial:
        warnings.append(f"Blank serial_pagare rows skipped: {skipped_blank_serial}")

    rows = []
    for group in PRODUCT_GROUPS:
        records = list(loans_by_group[group].values())
        if records:
            amount_sum = sum((record.amount for record in records), Decimal("0"))
            metric_values = {
                "weighted avg loan term": (
                    sum((record.amount * record.term for record in records), Decimal("0")) / amount_sum
                    if amount_sum
                    else Decimal("0")
                ),
                "max loan term": max(record.term for record in records),
                "min loan term": min(record.term for record in records),
                "avg loan amount": sum((record.amount for record in records), Decimal("0")) / Decimal(len(records)),
                "min loan amount": min(record.amount for record in records),
                "max loan amount": max(record.amount for record in records),
                "weighted avg interest rate": (
                    sum((record.amount * record.interest_rate for record in records), Decimal("0")) / amount_sum * Decimal("360")
                    if amount_sum
                    else Decimal("0")
                ),
                "max interest rate": max(record.interest_rate * Decimal("360") for record in records),
                "min interest rate": min(record.interest_rate * Decimal("360") for record in records),
                "weighted avg k score": (
                    sum((record.amount * record.score for record in records), Decimal("0")) / amount_sum
                    if amount_sum
                    else Decimal("0")
                ),
            }
        else:
            metric_values = {metric: None for metric in METRIC_ORDER}

        for metric in METRIC_ORDER:
            value = metric_values[metric]
            rows.append(
                {
                    "group": group,
                    "fideicomiso": VPC_FIDEICOMISO,
                    "multiproduct": "Multiproduct" if group == "Multiproduct" else "No multiproduct",
                    "metric": metric,
                    "value": None if value is None else round4(value),
                    "loans": len(records),
                }
            )

    return {
        "rows": rows,
        "validation": {
            "files_processed": files_processed,
            "rows_seen": rows_seen,
            "unique_loans_used": rows_used,
            "parse_errors": parse_errors,
            "warnings": warnings,
        },
    }


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Calculate VPC Metrics from monthly LLD CSV files.")
    parser.add_argument("folder", type=Path, help="Monthly LLD folder")
    parser.add_argument("--output", type=Path, help="Output JSON path")
    args = parser.parse_args(argv)

    folder = args.folder.expanduser()
    if not folder.is_dir():
        parser.error(f"Folder not found: {folder}")

    result = calculate(folder)
    text = json.dumps(result, ensure_ascii=False, indent=2)
    if args.output:
        args.output.write_text(text + "\n", encoding="utf-8")
    else:
        print(text)
    return 1 if result["validation"]["parse_errors"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
