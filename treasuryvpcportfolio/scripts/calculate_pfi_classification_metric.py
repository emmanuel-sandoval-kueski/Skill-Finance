#!/usr/bin/env python3
"""Calculate PFI balance by recurrence, early status, amount bucket, and term bucket."""

from __future__ import annotations

import argparse
import csv
import json
import sys
from collections import defaultdict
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
RECURRENCES = {"Nuevo", "Recurrente"}
STATUS_MAP = {
    "Par < 0": "Current",
    "Par 0": "Current",
    "Par 1-3": "Past due (1-5)",
    "Par 4-5": "Past due (1-5)",
    "Par 6-7": "Past due (6-29)",
    "Par 8-14": "Past due (6-29)",
    "Par 15-29": "Past due (6-29)",
}
STATUS_KEEP = {"Current", "Past due (1-5)", "Past due (6-29)"}


def first_existing(fieldnames: Sequence[str], aliases: Sequence[str]) -> str:
    available = set(fieldnames)
    for alias in aliases:
        if alias in available:
            return alias
    raise KeyError(" / ".join(aliases))


def parse_decimal(raw: str) -> Decimal:
    value = (raw or "").strip().replace(",", "")
    if not value:
        return Decimal("0")
    return Decimal(value)


def calculate(folder: Path) -> dict:
    sums: Dict[Tuple[str, str, str, str], Decimal] = defaultdict(Decimal)
    parse_errors = 0
    rows_used = 0
    files_processed = []
    warnings = []

    files = sorted(
        path for path in folder.glob("*.csv")
        if "purchase finance ins" in path.name.lower()
    )
    if not files:
        warnings.append("No Purchase Finance Ins CSV files found")

    for path in files:
        with path.open("r", newline="", encoding="utf-8-sig") as handle:
            reader = csv.DictReader(handle)
            if not reader.fieldnames:
                warnings.append(f"{path.name}: empty CSV or missing header")
                continue
            try:
                loan_status_col = first_existing(reader.fieldnames, ("loan_status",))
                fideicomiso_col = first_existing(reader.fieldnames, ("fideicomiso",))
                recurrence_col = first_existing(reader.fieldnames, ("recurrencia_VPC", "recurrencia_vpc"))
                user_status_col = first_existing(reader.fieldnames, ("user_status",))
                amount_col = first_existing(reader.fieldnames, ("saldo_pendiente_de_capital",))
                amount_class_col = first_existing(reader.fieldnames, ("clasificacion_monto",))
                term_class_col = first_existing(reader.fieldnames, ("clasificacion_plazo",))
            except KeyError as exc:
                warnings.append(f"{path.name}: missing required column {exc}")
                continue

            for row in reader:
                loan_status = (row.get(loan_status_col) or "").strip()
                if loan_status.lower() in EXCLUDED_LOAN_STATUSES:
                    continue
                if (row.get(fideicomiso_col) or "").strip() != VPC_FIDEICOMISO:
                    continue

                recurrence = (row.get(recurrence_col) or "").strip()
                if recurrence not in RECURRENCES:
                    continue

                grouped_status = STATUS_MAP.get((row.get(user_status_col) or "").strip())
                if grouped_status not in STATUS_KEEP:
                    continue

                amount_class = (row.get(amount_class_col) or "").strip() or "(blank)"
                term_class = (row.get(term_class_col) or "").strip() or "(blank)"
                try:
                    amount = parse_decimal(row.get(amount_col, ""))
                except InvalidOperation:
                    parse_errors += 1
                    continue

                sums[(recurrence, grouped_status, amount_class, term_class)] += amount
                rows_used += 1

        files_processed.append(path.name)

    output_rows = [
        {
            "recurrence": recurrence,
            "user_status": status,
            "clasificacion_monto": amount_class,
            "clasificacion_plazo": term_class,
            "saldo_pendiente_de_capital": f"{amount:.2f}",
        }
        for (recurrence, status, amount_class, term_class), amount in sorted(sums.items())
    ]
    return {
        "rows": output_rows,
        "validation": {
            "files_processed": files_processed,
            "rows_used": rows_used,
            "parse_errors": parse_errors,
            "warnings": warnings,
        },
    }


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Calculate Purchase Finance Ins early-status balance by amount and term classification."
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
    return 1 if result["validation"]["parse_errors"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
