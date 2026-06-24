#!/usr/bin/env python3
"""Calculate VPC origination by product, recurrence, and multiproduct flag."""

from __future__ import annotations

import argparse
import csv
import json
from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Dict, Optional, Sequence, Tuple


VPC_FIDEICOMISO = "Fideicomiso VPC : F/5761"
RECURRENCES = {"Nuevo", "Recurrente"}


@dataclass(frozen=True)
class ProductConfig:
    name: str
    filename_contains: str


PRODUCTS = (
    ProductConfig("Microloan", "Microloan"),
    ProductConfig("Cash Installments", "Cash Installments"),
    ProductConfig("Purchase Finance Ins", "Purchase Finance Ins"),
)


def first_existing(fieldnames: Sequence[str], aliases: Sequence[str]) -> str:
    normalized = {field.strip(): field for field in fieldnames}
    for alias in aliases:
        if alias in normalized:
            return normalized[alias]
    raise KeyError(" / ".join(aliases))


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
    raise ValueError(
        f"Could not infer activity year/month from folder name {folder.name!r}; "
        "pass --activity-year and --activity-month."
    )


def discover_files(folder: Path, product: ProductConfig) -> list[Path]:
    return sorted(
        path
        for path in folder.glob("*.csv")
        if product.filename_contains.lower() in path.name.lower()
    )


def calculate(folder: Path, activity_year: int, activity_month: int) -> dict:
    # Key: product, fideicomiso, recurrence, multiproduct label.
    loan_sets: Dict[Tuple[str, str, str, str], set[str]] = defaultdict(set)
    capital_by_group_serial: Dict[Tuple[str, str, str, str], Dict[str, Decimal]] = defaultdict(dict)
    warnings: list[str] = []
    parse_errors = 0
    files_processed: list[str] = []
    rows_seen = 0

    for product in PRODUCTS:
        files = discover_files(folder, product)
        if not files:
            warnings.append(f"No CSV files found for {product.name}")
            continue

        for path in files:
            with path.open("r", newline="", encoding="utf-8-sig") as handle:
                reader = csv.DictReader(handle)
                if not reader.fieldnames:
                    warnings.append(f"{path.name}: empty CSV or missing header")
                    continue
                try:
                    serial_col = first_existing(reader.fieldnames, ("serial_pagare",))
                    fideicomiso_col = first_existing(reader.fieldnames, ("fideicomiso",))
                    recurrence_col = first_existing(reader.fieldnames, ("recurrencia_VPC", "recurrencia_vpc"))
                    capital_col = first_existing(reader.fieldnames, ("capital_prestado",))
                    multiproduct_col = first_existing(reader.fieldnames, ("is_multiproduct_user",))
                    activity_year_col = first_existing(reader.fieldnames, ("activity_year", "anio_prestamo_depositado"))
                    activity_month_col = first_existing(reader.fieldnames, ("activity_month", "mes_prestamo_depositado"))
                except KeyError as exc:
                    warnings.append(f"{path.name}: missing required column {exc}")
                    continue

                for row_num, row in enumerate(reader, start=2):
                    rows_seen += 1
                    row_year = (row.get(activity_year_col) or "").strip()
                    row_month = (row.get(activity_month_col) or "").strip()
                    if row_year != str(activity_year) or row_month != str(activity_month):
                        continue
                    fideicomiso = (row.get(fideicomiso_col) or "").strip()
                    if fideicomiso != VPC_FIDEICOMISO:
                        continue
                    recurrence = (row.get(recurrence_col) or "").strip()
                    if recurrence not in RECURRENCES:
                        continue
                    serial = (row.get(serial_col) or "").strip()
                    if not serial:
                        warnings.append(f"{path.name}:{row_num}: blank serial_pagare skipped")
                        continue
                    multiproduct = normalize_multiproduct(row.get(multiproduct_col, ""))
                    try:
                        capital = parse_decimal(row.get(capital_col, ""))
                    except InvalidOperation:
                        parse_errors += 1
                        continue

                    key = (product.name, fideicomiso, recurrence, multiproduct)
                    loan_sets[key].add(serial)
                    if serial not in capital_by_group_serial[key]:
                        capital_by_group_serial[key][serial] = capital
                    elif capital_by_group_serial[key][serial] != capital:
                        # Keep first value to avoid double-counting, but preserve auditability.
                        warnings.append(
                            f"{path.name}:{row_num}: conflicting capital_prestado for {serial}; first value kept"
                        )

            files_processed.append(path.name)

    rows = []
    for key in sorted(loan_sets):
        product, fideicomiso, recurrence, multiproduct = key
        rows.append(
            {
                "product": product,
                "fideicomiso": fideicomiso,
                "recurrence": recurrence,
                "multiproduct": multiproduct,
                "loans": len(loan_sets[key]),
                "capital_prestado": f"{sum(capital_by_group_serial[key].values()):.2f}",
            }
        )

    return {
        "rows": rows,
        "validation": {
            "files_processed": files_processed,
            "rows_seen": rows_seen,
            "parse_errors": parse_errors,
            "warnings": warnings,
        },
    }


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Calculate VPC origination from monthly LLD CSV files.")
    parser.add_argument("folder", type=Path, help="Monthly LLD folder")
    parser.add_argument("--output", type=Path, help="Output JSON path")
    parser.add_argument("--activity-year", type=int, help="Origination year filter. Defaults to year in folder name.")
    parser.add_argument("--activity-month", type=int, help="Origination month filter. Defaults to month in folder name.")
    args = parser.parse_args(argv)

    folder = args.folder.expanduser()
    if not folder.is_dir():
        parser.error(f"Folder not found: {folder}")
    if args.activity_year is None or args.activity_month is None:
        try:
            inferred_year, inferred_month = infer_period_from_folder(folder)
        except ValueError as exc:
            parser.error(str(exc))
        activity_year = args.activity_year or inferred_year
        activity_month = args.activity_month or inferred_month
    else:
        activity_year = args.activity_year
        activity_month = args.activity_month

    result = calculate(folder, activity_year, activity_month)
    result["validation"]["activity_year"] = activity_year
    result["validation"]["activity_month"] = activity_month
    text = json.dumps(result, ensure_ascii=False, indent=2)
    if args.output:
        args.output.write_text(text + "\n", encoding="utf-8")
    else:
        print(text)
    return 1 if result["validation"]["parse_errors"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
