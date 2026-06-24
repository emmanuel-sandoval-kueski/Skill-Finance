#!/usr/bin/env python3
"""Calculate a VPC Portfolio report from monthly LLD CSV files."""

from __future__ import annotations

import argparse
import csv
import json
import sys
from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Tuple


EXCLUDED_LOAN_STATUSES = {
    "fully paid",
    "sold",
    "past due (180<)",
    "pass due (180<)",
}

VPC_FIDEICOMISO = "Fideicomiso VPC : F/5761"
BBVA_FIDEICOMISO = "Fideicomiso BBVA"
RECURRENCE_ORDER = ["Nuevo", "Recurrente"]
RECURRENCE_KEEP = set(RECURRENCE_ORDER)


@dataclass(frozen=True)
class ProductConfig:
    name: str
    filename_contains: str
    fideicomisos: Tuple[str, ...]
    split_fideicomiso: bool
    status_order: Tuple[str, ...]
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

PURCHASE_STATUS_MAP = {
    "Par < 0": "Current",
    "Par 0": "Current",
    "Par 1-3": "Past due (1-5)",
    "Par 4-5": "Past due (1-5)",
    "Par 6-7": "Past due (6-29)",
    "Par 8-14": "Past due (6-29)",
    "Par 15-29": "Past due (6-29)",
}

PRODUCTS = (
    ProductConfig(
        name="Microloan",
        filename_contains="Microloan",
        fideicomisos=(VPC_FIDEICOMISO, BBVA_FIDEICOMISO),
        split_fideicomiso=True,
        status_order=(
            "Current",
            "Past due (1-29)",
            "Par 30-59",
            "Par 60-89",
            "Par 90-179",
            "Par 180<",
        ),
        status_map=COMMON_STATUS_MAP,
    ),
    ProductConfig(
        name="Cash Installments",
        filename_contains="Cash Installments",
        fideicomisos=(VPC_FIDEICOMISO,),
        split_fideicomiso=False,
        status_order=(
            "Current",
            "Past due (1-29)",
            "Par 30-59",
            "Par 60-89",
            "Par 90-179",
            "Par 180<",
        ),
        status_map=COMMON_STATUS_MAP,
    ),
    ProductConfig(
        name="Purchase Finance Ins",
        filename_contains="Purchase Finance Ins",
        fideicomisos=(VPC_FIDEICOMISO,),
        split_fideicomiso=False,
        status_order=(
            "Current",
            "Past due (1-5)",
            "Past due (6-29)",
            "Par 30-59",
            "Par 60-89",
            "Par 90-179",
            "Par 180<",
        ),
        status_map=PURCHASE_STATUS_MAP,
    ),
)


class PortfolioAggregator:
    def __init__(self) -> None:
        self.sums: Dict[Tuple[str, Optional[str], str, str], Decimal] = defaultdict(Decimal)
        self.loans: Dict[Tuple[str, Optional[str], str, str], set[str]] = defaultdict(set)
        self.rec_sums: Dict[Tuple[str, Optional[str], str], Decimal] = defaultdict(Decimal)
        self.rec_loans: Dict[Tuple[str, Optional[str], str], set[str]] = defaultdict(set)
        self.group_sums: Dict[Tuple[str, Optional[str]], Decimal] = defaultdict(Decimal)
        self.group_loans: Dict[Tuple[str, Optional[str]], set[str]] = defaultdict(set)
        self.product_sums: Dict[str, Decimal] = defaultdict(Decimal)
        self.product_loans: Dict[str, set[str]] = defaultdict(set)
        self.parse_errors = 0
        self.rows_used = 0
        self.files_processed: List[str] = []
        self.warnings: List[str] = []

    def add(
        self,
        product: str,
        fideicomiso: Optional[str],
        recurrence: str,
        status: str,
        serial_pagare: str,
        amount: Decimal,
    ) -> None:
        row_key = (product, fideicomiso, recurrence, status)
        rec_key = (product, fideicomiso, recurrence)
        group_key = (product, fideicomiso)

        self.sums[row_key] += amount
        self.loans[row_key].add(serial_pagare)
        self.rec_sums[rec_key] += amount
        self.rec_loans[rec_key].add(serial_pagare)
        self.group_sums[group_key] += amount
        self.group_loans[group_key].add(serial_pagare)
        self.product_sums[product] += amount
        self.product_loans[product].add(serial_pagare)
        self.rows_used += 1


def first_existing(fieldnames: Sequence[str], aliases: Sequence[str]) -> str:
    field_set = set(fieldnames)
    for alias in aliases:
        if alias in field_set:
            return alias
    raise KeyError(" / ".join(aliases))


def normalize_status(raw_status: str, config: ProductConfig) -> str:
    status = (raw_status or "").strip()
    return config.status_map.get(status, status or "(blank)")


def parse_amount(raw_amount: str) -> Decimal:
    clean = (raw_amount or "").strip().replace(",", "")
    if not clean:
        return Decimal("0")
    return Decimal(clean)


def discover_files(folder: Path, config: ProductConfig) -> List[Path]:
    return sorted(
        path
        for path in folder.glob("*.csv")
        if config.filename_contains.lower() in path.name.lower()
    )


def process_file(path: Path, config: ProductConfig, agg: PortfolioAggregator) -> None:
    with path.open("r", newline="", encoding="utf-8-sig") as handle:
        reader = csv.DictReader(handle)
        if not reader.fieldnames:
            agg.warnings.append(f"{path.name}: empty CSV or missing header")
            return

        try:
            recurrence_col = first_existing(reader.fieldnames, ("recurrencia_VPC", "recurrencia_vpc"))
            amount_col = first_existing(
                reader.fieldnames,
                ("saldo_pendiente_de_capital", "saldo_pendiente_de_capital_capital_en_deuda"),
            )
            serial_col = first_existing(reader.fieldnames, ("serial_pagare",))
            loan_status_col = first_existing(reader.fieldnames, ("loan_status",))
            fideicomiso_col = first_existing(reader.fieldnames, ("fideicomiso",))
            user_status_col = first_existing(reader.fieldnames, ("user_status",))
        except KeyError as exc:
            agg.warnings.append(f"{path.name}: missing required column {exc}")
            return

        allowed_fideicomisos = set(config.fideicomisos)
        for row_number, row in enumerate(reader, start=2):
            loan_status = (row.get(loan_status_col) or "").strip()
            if loan_status.lower() in EXCLUDED_LOAN_STATUSES:
                continue

            fideicomiso = (row.get(fideicomiso_col) or "").strip()
            if fideicomiso not in allowed_fideicomisos:
                continue

            recurrence = (row.get(recurrence_col) or "").strip()
            if recurrence not in RECURRENCE_KEEP:
                continue

            serial_pagare = (row.get(serial_col) or "").strip()
            if not serial_pagare:
                agg.warnings.append(f"{path.name}:{row_number}: blank serial_pagare skipped")
                continue

            try:
                amount = parse_amount(row.get(amount_col, ""))
            except InvalidOperation:
                agg.parse_errors += 1
                continue

            output_fideicomiso = fideicomiso if config.split_fideicomiso else None
            grouped_status = normalize_status(row.get(user_status_col, ""), config)
            agg.add(config.name, output_fideicomiso, recurrence, grouped_status, serial_pagare, amount)

    agg.files_processed.append(path.name)


def calculate(folder: Path) -> PortfolioAggregator:
    agg = PortfolioAggregator()
    for config in PRODUCTS:
        files = discover_files(folder, config)
        if not files:
            agg.warnings.append(f"No CSV files found for {config.name}")
            continue
        for path in files:
            process_file(path, config, agg)
    return agg


def money(value: Decimal) -> str:
    return f"{value:,.2f}"


def rows_for_product(config: ProductConfig, agg: PortfolioAggregator) -> Iterable[dict]:
    fideicomiso_groups: Tuple[Optional[str], ...]
    if config.split_fideicomiso:
        fideicomiso_groups = tuple(config.fideicomisos)
    else:
        fideicomiso_groups = (None,)

    for fideicomiso in fideicomiso_groups:
        for recurrence in RECURRENCE_ORDER:
            for status in config.status_order:
                key = (config.name, fideicomiso, recurrence, status)
                if key not in agg.sums:
                    continue
                yield {
                    "product": config.name,
                    "fideicomiso": fideicomiso or "",
                    "recurrence": recurrence,
                    "user_status": status,
                    "loans": len(agg.loans[key]),
                    "saldo_pendiente_de_capital": agg.sums[key],
                    "row_type": "detail",
                }
            rec_key = (config.name, fideicomiso, recurrence)
            if rec_key in agg.rec_sums:
                yield {
                    "product": config.name,
                    "fideicomiso": fideicomiso or "",
                    "recurrence": recurrence,
                    "user_status": "TOTAL",
                    "loans": len(agg.rec_loans[rec_key]),
                    "saldo_pendiente_de_capital": agg.rec_sums[rec_key],
                    "row_type": "recurrence_total",
                }

        group_key = (config.name, fideicomiso)
        if group_key in agg.group_sums:
            yield {
                "product": config.name,
                "fideicomiso": fideicomiso or "",
                "recurrence": "TOTAL",
                "user_status": "TOTAL",
                "loans": len(agg.group_loans[group_key]),
                "saldo_pendiente_de_capital": agg.group_sums[group_key],
                "row_type": "group_total",
            }

    if config.name in agg.product_sums:
        yield {
            "product": config.name,
            "fideicomiso": "COMBINED" if config.split_fideicomiso else "",
            "recurrence": "TOTAL",
            "user_status": "TOTAL",
            "loans": len(agg.product_loans[config.name]),
            "saldo_pendiente_de_capital": agg.product_sums[config.name],
            "row_type": "product_total",
        }


def all_rows(agg: PortfolioAggregator) -> List[dict]:
    output: List[dict] = []
    for config in PRODUCTS:
        output.extend(rows_for_product(config, agg))
    return output


def print_markdown(agg: PortfolioAggregator) -> None:
    for config in PRODUCTS:
        product_rows = list(rows_for_product(config, agg))
        if not product_rows:
            continue

        if config.split_fideicomiso:
            for fideicomiso in config.fideicomisos:
                rows = [row for row in product_rows if row["fideicomiso"] == fideicomiso]
                if rows:
                    print(f"\n## {config.name} - {fideicomiso}\n")
                    print_table(rows)
            combined = [row for row in product_rows if row["fideicomiso"] == "COMBINED"]
            if combined:
                print(f"\n## {config.name} - Combined\n")
                print_table(combined)
        else:
            print(f"\n## {config.name}\n")
            print_table(product_rows)

    print("\n## Validation\n")
    print(f"- Files processed: {len(agg.files_processed)}")
    print(f"- Rows used after filters: {agg.rows_used:,}")
    print(f"- Parse errors: {agg.parse_errors}")
    if agg.warnings:
        print("- Warnings:")
        for warning in agg.warnings:
            print(f"  - {warning}")


def print_table(rows: Sequence[dict]) -> None:
    print("| Recurrence | User status | # Loans | Saldo pendiente de capital |")
    print("|---|---:|---:|---:|")
    for row in rows:
        recurrence = row["recurrence"]
        status = row["user_status"]
        label_recurrence = f"**{recurrence}**" if row["row_type"] != "detail" else recurrence
        label_status = f"**{status}**" if row["row_type"] != "detail" else status
        print(
            f"| {label_recurrence} | {label_status} | "
            f"{row['loans']:,} | {money(row['saldo_pendiente_de_capital'])} |"
        )


def write_csv(rows: Sequence[dict], output: Optional[Path]) -> None:
    fieldnames = [
        "product",
        "fideicomiso",
        "recurrence",
        "user_status",
        "loans",
        "saldo_pendiente_de_capital",
        "row_type",
    ]
    handle = output.open("w", newline="", encoding="utf-8") if output else sys.stdout
    try:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        for row in rows:
            writable = dict(row)
            writable["saldo_pendiente_de_capital"] = f"{row['saldo_pendiente_de_capital']:.2f}"
            writer.writerow(writable)
    finally:
        if output:
            handle.close()


def write_json(rows: Sequence[dict], agg: PortfolioAggregator, output: Optional[Path]) -> None:
    payload = {
        "rows": [
            {
                **row,
                "saldo_pendiente_de_capital": f"{row['saldo_pendiente_de_capital']:.2f}",
            }
            for row in rows
        ],
        "validation": {
            "files_processed": agg.files_processed,
            "rows_used": agg.rows_used,
            "parse_errors": agg.parse_errors,
            "warnings": agg.warnings,
        },
    }
    text = json.dumps(payload, ensure_ascii=False, indent=2)
    if output:
        output.write_text(text + "\n", encoding="utf-8")
    else:
        print(text)


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="Calculate the VPC Portfolio report from LLD CSV files.")
    parser.add_argument("folder", type=Path, help="Folder that contains the monthly LLD CSV files.")
    parser.add_argument("--format", choices=("markdown", "csv", "json"), default="markdown")
    parser.add_argument("--output", type=Path, help="Optional output file for csv or json formats.")
    args = parser.parse_args(argv)

    folder = args.folder.expanduser()
    if not folder.exists() or not folder.is_dir():
        parser.error(f"Folder not found: {folder}")

    agg = calculate(folder)
    rows = all_rows(agg)

    if args.format == "markdown":
        if args.output:
            original_stdout = sys.stdout
            with args.output.open("w", encoding="utf-8") as handle:
                sys.stdout = handle
                try:
                    print_markdown(agg)
                finally:
                    sys.stdout = original_stdout
        else:
            print_markdown(agg)
    elif args.format == "csv":
        write_csv(rows, args.output)
    else:
        write_json(rows, agg, args.output)

    return 1 if agg.parse_errors else 0


if __name__ == "__main__":
    raise SystemExit(main())
