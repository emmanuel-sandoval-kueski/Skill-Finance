#!/usr/bin/env python3
"""Validate and summarize a VPC Daily Portfolio CSV without modifying files."""

from __future__ import annotations

import argparse
import csv
import json
from collections import Counter, defaultdict
from decimal import Decimal, InvalidOperation
from pathlib import Path


REQUIRED_COLUMNS = [
    "PRODUCT",
    "LOAN_STATUS",
    "PENDING_CAPITAL",
    "PENDING_CAPITAL_NEW",
    "PENDING_CAPITAL_RECURRENT",
]


def parse_decimal(value: str, row_number: int, column: str, errors: list[dict]) -> Decimal:
    text = (value or "").strip().replace(",", "")
    if not text:
        return Decimal("0")
    try:
        return Decimal(text)
    except InvalidOperation:
        errors.append(
            {
                "row": row_number,
                "column": column,
                "value": value,
                "issue": "Value is not numeric",
            }
        )
        return Decimal("0")


def money(value: Decimal) -> str:
    return format(value.quantize(Decimal("0.01")), "f")


def validate_daily_portfolio(csv_path: Path, tolerance: Decimal) -> dict:
    errors: list[dict] = []
    warnings: list[dict] = []

    with csv_path.open(newline="", encoding="utf-8-sig") as handle:
        reader = csv.DictReader(handle)
        headers = reader.fieldnames or []
        missing = [column for column in REQUIRED_COLUMNS if column not in headers]
        if missing:
            return {
                "file": str(csv_path),
                "ok": False,
                "missing_required_columns": missing,
                "headers": headers,
                "errors": [],
                "warnings": [],
            }

        numeric_columns = [
            column
            for column in headers
            if column not in {"PRODUCT", "LOAN_STATUS"}
        ]

        row_count = 0
        keys: Counter[tuple[str, str]] = Counter()
        totals_by_product: defaultdict[str, Decimal] = defaultdict(Decimal)
        totals_by_status: defaultdict[str, Decimal] = defaultdict(Decimal)
        total_pending = Decimal("0")

        for row_number, row in enumerate(reader, start=2):
            row_count += 1
            product = (row.get("PRODUCT") or "").strip()
            status = (row.get("LOAN_STATUS") or "").strip()

            if not product or not status:
                errors.append(
                    {
                        "row": row_number,
                        "issue": "PRODUCT and LOAN_STATUS must not be blank",
                        "product": product,
                        "loan_status": status,
                    }
                )

            keys[(product, status)] += 1

            parsed = {
                column: parse_decimal(row.get(column, ""), row_number, column, errors)
                for column in numeric_columns
            }

            pending = parsed["PENDING_CAPITAL"]
            pending_new = parsed["PENDING_CAPITAL_NEW"]
            pending_recurrent = parsed["PENDING_CAPITAL_RECURRENT"]
            difference = pending - pending_new - pending_recurrent
            if abs(difference) > tolerance:
                warnings.append(
                    {
                        "row": row_number,
                        "product": product,
                        "loan_status": status,
                        "issue": "PENDING_CAPITAL does not equal NEW + RECURRENT",
                        "difference": money(difference),
                    }
                )

            totals_by_product[product] += pending
            totals_by_status[status] += pending
            total_pending += pending

    duplicate_keys = [
        {"product": product, "loan_status": status, "count": count}
        for (product, status), count in keys.items()
        if count > 1
    ]
    if duplicate_keys:
        warnings.append(
            {
                "issue": "Duplicate PRODUCT + LOAN_STATUS combinations found",
                "duplicates": duplicate_keys,
            }
        )

    return {
        "file": str(csv_path),
        "ok": not errors,
        "row_count": row_count,
        "total_pending_capital": money(total_pending),
        "totals_by_product": {
            key: money(value) for key, value in sorted(totals_by_product.items())
        },
        "totals_by_loan_status": {
            key: money(value) for key, value in sorted(totals_by_status.items())
        },
        "errors": errors,
        "warnings": warnings,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--csv", required=True, type=Path, help="Daily Portfolio CSV path.")
    parser.add_argument(
        "--tolerance",
        default="1.00",
        help="Allowed row-level difference for PENDING_CAPITAL vs NEW + RECURRENT.",
    )
    parser.add_argument("--pretty", action="store_true", help="Pretty-print JSON.")
    args = parser.parse_args()

    if not args.csv.exists():
        raise SystemExit(f"CSV not found: {args.csv}")

    result = validate_daily_portfolio(args.csv, Decimal(args.tolerance))
    print(json.dumps(result, ensure_ascii=False, indent=2 if args.pretty else None))
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
