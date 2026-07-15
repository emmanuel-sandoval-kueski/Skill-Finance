#!/usr/bin/env python3
"""Expand scientific notation in a Daily Portfolio CSV into plain decimal text."""

from __future__ import annotations

import argparse
import csv
import json
import re
from decimal import Decimal, InvalidOperation
from pathlib import Path


SCIENTIFIC_RE = re.compile(r"^[+-]?\d+(?:\.\d+)?[eE][+-]?\d+$")


def normalize_number(value: str) -> tuple[str, bool]:
    text = (value or "").strip().replace(",", "")
    if not SCIENTIFIC_RE.match(text):
        return value, False
    try:
        number = Decimal(text)
    except InvalidOperation:
        return value, False
    return format(number, "f"), True


def normalize_csv(input_path: Path, output_path: Path) -> dict:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    conversions: list[dict] = []
    with input_path.open(newline="", encoding="utf-8-sig") as source:
        reader = csv.DictReader(source)
        if reader.fieldnames is None:
            raise SystemExit(f"CSV has no header: {input_path}")
        with output_path.open("w", newline="", encoding="utf-8") as target:
            writer = csv.DictWriter(target, fieldnames=reader.fieldnames)
            writer.writeheader()
            for row_number, row in enumerate(reader, start=2):
                normalized = {}
                for column, value in row.items():
                    new_value, converted = normalize_number(value)
                    normalized[column] = new_value
                    if converted:
                        conversions.append(
                            {
                                "row": row_number,
                                "column": column,
                                "original": value,
                                "normalized": new_value,
                            }
                        )
                writer.writerow(normalized)
    return {
        "input": str(input_path),
        "output": str(output_path),
        "scientific_notation_values_converted": len(conversions),
        "conversions": conversions,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--csv", required=True, type=Path, help="Input Daily Portfolio CSV.")
    parser.add_argument("--output", required=True, type=Path, help="Output normalized CSV.")
    parser.add_argument("--pretty", action="store_true", help="Pretty-print JSON.")
    args = parser.parse_args()

    if not args.csv.exists():
        raise SystemExit(f"CSV not found: {args.csv}")

    result = normalize_csv(args.csv, args.output)
    print(json.dumps(result, ensure_ascii=False, indent=2 if args.pretty else None))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
