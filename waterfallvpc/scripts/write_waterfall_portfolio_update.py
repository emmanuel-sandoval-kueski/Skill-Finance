#!/usr/bin/env python3
"""Write calculated Daily Portfolio values into the Master Waterfall workbook."""

from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from prepare_waterfall_portfolio_update import SHEET_NAME, build_report


def load_workbook_writer():
    try:
        from openpyxl import load_workbook
    except ImportError as exc:
        raise SystemExit("openpyxl is required. Use Codex bundled Python.") from exc
    return load_workbook


def decimal_from_report(value: str) -> Decimal:
    return Decimal(value)


def write_report(report: dict) -> dict:
    if not report["all_checks_ok"]:
        raise SystemExit("Checks did not pass; refusing to write the Master workbook.")

    master_path = Path(report["master"])
    load_workbook = load_workbook_writer()
    workbook = load_workbook(master_path)
    try:
        worksheet = workbook[SHEET_NAME]
        written = []
        for item in report["row_values"]:
            cell = item["cell"]
            value = decimal_from_report(item["value"])
            before = worksheet[cell].value
            if isinstance(before, str) and before.startswith("="):
                action = "skipped_formula"
            else:
                worksheet[cell] = float(value)
                action = "written"
            written.append(
                {
                    "cell": cell,
                    "label": item["label"],
                    "action": action,
                    "before": before,
                    "after": item["value"],
                }
            )
        workbook.save(master_path)
    finally:
        workbook.close()

    return {
        "master": str(master_path),
        "sheet": SHEET_NAME,
        "waterfall_date": report["waterfall_date"],
        "portfolio_date": report["portfolio_date"],
        "target_column": report["target_column"],
        "written_count": len(written),
        "written": written,
        "checks": report["checks"],
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", required=True, type=Path, help="Waterfall root folder.")
    parser.add_argument("--waterfall-date", required=True, help="Waterfall date, YYYY-MM-DD.")
    parser.add_argument("--daily-csv", type=Path, help="Optional Daily Portfolio CSV override.")
    parser.add_argument("--pretty", action="store_true", help="Pretty-print JSON.")
    args = parser.parse_args()

    waterfall_date = datetime.strptime(args.waterfall_date, "%Y-%m-%d")
    report = build_report(args.root, waterfall_date, args.daily_csv)
    result = write_report(report)
    print(json.dumps(result, ensure_ascii=False, indent=2 if args.pretty else None, default=str))
    return 0


if __name__ == "__main__":
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    raise SystemExit(main())
