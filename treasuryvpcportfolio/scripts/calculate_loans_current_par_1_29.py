#!/usr/bin/env python3
"""Count unique VPC loans in Current + Par 1-29 by product, recurrence, and multiproduct flag."""

from __future__ import annotations

import argparse
import csv
import json
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Optional, Sequence, Tuple


VPC_FIDEICOMISO = "Fideicomiso VPC : F/5761"
RECURRENCES = {"Nuevo", "Recurrente"}
EXCLUDED_LOAN_STATUSES = {
    "fully paid",
    "sold",
    "past due (180<)",
    "pass due (180<)",
}
INCLUDED_USER_STATUSES = {
    "Par < 0",
    "Par 0",
    "Par 1-3",
    "Par 4-5",
    "Par 6-7",
    "Par 8-14",
    "Par 15-29",
}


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


def normalize_multiproduct(raw: str) -> str:
    value = (raw or "").strip().lower()
    if value == "true":
        return "Multiproduct"
    if value == "false":
        return "No multiproduct"
    return "(blank)"


def discover_files(folder: Path, product: ProductConfig) -> list[Path]:
    return sorted(
        path
        for path in folder.glob("*.csv")
        if product.filename_contains.lower() in path.name.lower()
    )


def calculate(folder: Path) -> dict:
    loan_sets: Dict[Tuple[str, str, str, str], set[str]] = defaultdict(set)
    warnings: list[str] = []
    files_processed: list[str] = []
    rows_seen = 0
    rows_used = 0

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
                    loan_status_col = first_existing(reader.fieldnames, ("loan_status",))
                    user_status_col = first_existing(reader.fieldnames, ("user_status",))
                    multiproduct_col = first_existing(reader.fieldnames, ("is_multiproduct_user",))
                except KeyError as exc:
                    warnings.append(f"{path.name}: missing required column {exc}")
                    continue

                for row_num, row in enumerate(reader, start=2):
                    rows_seen += 1

                    loan_status = (row.get(loan_status_col) or "").strip()
                    if loan_status.lower() in EXCLUDED_LOAN_STATUSES:
                        continue

                    fideicomiso = (row.get(fideicomiso_col) or "").strip()
                    if fideicomiso != VPC_FIDEICOMISO:
                        continue

                    user_status = (row.get(user_status_col) or "").strip()
                    if user_status not in INCLUDED_USER_STATUSES:
                        continue

                    recurrence = (row.get(recurrence_col) or "").strip()
                    if recurrence not in RECURRENCES:
                        continue

                    serial = (row.get(serial_col) or "").strip()
                    if not serial:
                        warnings.append(f"{path.name}:{row_num}: blank serial_pagare skipped")
                        continue

                    multiproduct = normalize_multiproduct(row.get(multiproduct_col, ""))
                    key = (product.name, VPC_FIDEICOMISO, recurrence, multiproduct)
                    loan_sets[key].add(serial)
                    rows_used += 1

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
            }
        )

    return {
        "rows": rows,
        "validation": {
            "files_processed": files_processed,
            "rows_seen": rows_seen,
            "rows_used": rows_used,
            "parse_errors": 0,
            "warnings": warnings,
        },
    }


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Count VPC loans in Current + Par 1-29 from monthly LLD CSV files."
    )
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
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
