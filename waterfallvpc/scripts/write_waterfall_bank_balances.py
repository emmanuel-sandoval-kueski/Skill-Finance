#!/usr/bin/env python3
"""Write Daily Cash Balance bank balances into the Master Waterfall workbook."""

from __future__ import annotations

import argparse
import json
import re
import sys
import unicodedata
from datetime import datetime, timedelta
from pathlib import Path

from prepare_waterfall_portfolio_update import MASTER_NAME, SHEET_NAME


DAILY_CASH_BALANCE_SHEET = "2026"
DATE_ROW = 4
TARGET_ROWS = {
    295: "Trust Payments Account (Acct# 0105558743) (MXN)",
    296: "Trust Payments Account (Acct# 65508733984) (MXN)",
    298: "Trust Fees Sub-Account (Acct#  08483) (MXN)",
    299: "Trust Debt Service Sub-Account (Acct# 08484) (MXN)",
    302: "BBVA Bancomer (Acct# 5165) - Acct VPC Funds Into (USD)",
    303: "BBVA Bancomer (Acct# 4869) - Acct Trust funds Into (MXN)",
    304: "J.P. Morgan (Acct# 6896) - Acct Trust funds Into (MXN)",
    305: "STP Kueski Cash Single Payment(Acct# 1000005)",
    306: "STP Kueski Cash Installments (Acct# 2000004)",
    307: "STP Refunds (Acct# 4000002)",
    308: "Bancomer - (Acct#0696) Kueski Cash Origination (MXN)",
    309: "Bancomer - (Acct#2760) Kueski Installments Origination (MXN)",
    310: "Other Kueski Accounts (MXN)",
    311: "Morgan Stanley (Acct# 1172, Acct# 9252) (USD)",
    312: "Total Corporate Liquidity (USD)",
}
FIXED_ZERO_ROWS = {
    295: "Fixed zero: Trust Payments Account (Acct# 0105558743) (MXN)",
    296: "Fixed zero: Trust Payments Account (Acct# 65508733984) (MXN)",
    298: "Fixed zero: Trust Fees Sub-Account (Acct#  08483) (MXN)",
}
FORMULA_ROWS_TO_PRESERVE = (300, 313)
SOURCE_ACCOUNTS = {
    "trust_fees": "Trust Fees Sub-Account (Acct# 8484) (MXN) Invex",
    "bbva_vpc_usd": "0196215165",
    "bbva_trust_mxn": "0192734869",
    "jpm_mxn": "Banco J.P. Morgan SA-77646896 (Sofom) MXN",
    "stp_single_payment": "STP Microloan- KCash Single Payment - 646180109701000005",
    "stp_installments": "STP MXN- KCash Installments - 646180109702000004",
    "stp_refunds": "STP MXN- Devoluciones - 646180109704000002",
    "bancomer_kcash": "Bancomer - 0110510696 (Buffer / Kcash SP) MXN",
    "bancomer_installments": "Bancomer - 0119762760 (Installments) MXN",
    "kueski_sofom_mx": "Kueski Sofom in Mexico",
    "morgan_stanley": "Morgan Stanley - 40611172 / 711-019252",
    "total_corporate_liquidity_usd": "Grand Total Cash at the End of the Period (USD)",
}


def load_openpyxl():
    try:
        from openpyxl import load_workbook
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise SystemExit("openpyxl is required. Use Codex bundled Python.") from exc
    return load_workbook, get_column_letter


def normalize(value) -> str:
    text = "" if value is None else str(value)
    text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", text.replace("\xa0", " ")).strip().lower()


def parse_date(value: str) -> datetime:
    return datetime.strptime(value, "%Y-%m-%d")


def numeric(value, source: str) -> float:
    if value is None or value == "":
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"Non-numeric value in {source}: {value!r}") from exc


def find_waterfall_column(worksheet, waterfall_date: datetime, get_column_letter) -> str:
    target_date = waterfall_date.date()
    for cell in next(worksheet.iter_rows(min_row=3, max_row=3)):
        value = cell.value
        if isinstance(value, datetime) and value.date() == target_date:
            return get_column_letter(cell.column)
    raise ValueError(f"Date {waterfall_date:%Y-%m-%d} was not found in row 3 of {SHEET_NAME}.")


def find_cash_balance_column(worksheet, balance_date: datetime, get_column_letter) -> str:
    target_date = balance_date.date()
    for cell in next(worksheet.iter_rows(min_row=DATE_ROW, max_row=DATE_ROW)):
        value = cell.value
        if isinstance(value, datetime) and value.date() == target_date:
            return get_column_letter(cell.column)
    raise ValueError(
        f"Date {balance_date:%Y-%m-%d} was not found in row {DATE_ROW} of {worksheet.title}."
    )


def find_source_row(worksheet, account_name_or_number: str) -> int:
    wanted = normalize(account_name_or_number)
    for row in range(1, 200):
        text = normalize(worksheet.cell(row, 1).value)
        if text == wanted or wanted in text:
            return row
    raise ValueError(f"Source account not found in column A: {account_name_or_number}")


def read_source_values(daily_cash_balance: Path, balance_date: datetime) -> dict:
    load_workbook, get_column_letter = load_openpyxl()
    workbook = load_workbook(daily_cash_balance, read_only=True, data_only=True)
    try:
        worksheet = workbook[DAILY_CASH_BALANCE_SHEET]
        source_column = find_cash_balance_column(worksheet, balance_date, get_column_letter)
        values = {}
        row_refs = {}
        for key, account in SOURCE_ACCOUNTS.items():
            row = find_source_row(worksheet, account)
            cell = f"{source_column}{row}"
            values[key] = numeric(worksheet[cell].value, cell)
            row_refs[key] = {
                "source_account": worksheet.cell(row, 1).value,
                "source_cell": cell,
                "value": values[key],
            }
    finally:
        workbook.close()

    values["other_kueski_accounts"] = round(
        values["kueski_sofom_mx"] - values["bancomer_kcash"] - values["bancomer_installments"],
        2,
    )
    row_refs["other_kueski_accounts"] = {
        "source_account": "Kueski Sofom in Mexico - Bancomer 0696 - Bancomer 2760",
        "source_cell": (
            f"{row_refs['kueski_sofom_mx']['source_cell']} - "
            f"{row_refs['bancomer_kcash']['source_cell']} - "
            f"{row_refs['bancomer_installments']['source_cell']}"
        ),
        "value": values["other_kueski_accounts"],
    }
    return {"source_column": source_column, "values": values, "row_refs": row_refs}


def write_bank_balances(root: Path, daily_cash_balance: Path, waterfall_date: datetime) -> dict:
    balance_date = waterfall_date - timedelta(days=1)
    source = read_source_values(daily_cash_balance, balance_date)
    source_values = source["values"]
    source_refs = source["row_refs"]
    fixed_zero_refs = {
        f"fixed_zero_{row}": {
            "source_account": description,
            "source_cell": None,
            "value": 0.0,
        }
        for row, description in FIXED_ZERO_ROWS.items()
    }
    source_refs.update(fixed_zero_refs)
    update_map = {
        295: ("fixed_zero_295", 0.0),
        296: ("fixed_zero_296", 0.0),
        298: ("fixed_zero_298", 0.0),
        299: ("trust_fees", source_values["trust_fees"]),
        302: ("bbva_vpc_usd", source_values["bbva_vpc_usd"]),
        303: ("bbva_trust_mxn", source_values["bbva_trust_mxn"]),
        304: ("jpm_mxn", source_values["jpm_mxn"]),
        305: ("stp_single_payment", source_values["stp_single_payment"]),
        306: ("stp_installments", source_values["stp_installments"]),
        307: ("stp_refunds", source_values["stp_refunds"]),
        308: ("bancomer_kcash", source_values["bancomer_kcash"]),
        309: ("bancomer_installments", source_values["bancomer_installments"]),
        310: ("other_kueski_accounts", source_values["other_kueski_accounts"]),
        311: ("morgan_stanley", source_values["morgan_stanley"]),
        312: ("total_corporate_liquidity_usd", source_values["total_corporate_liquidity_usd"]),
    }

    master_path = root / MASTER_NAME
    load_workbook, get_column_letter = load_openpyxl()
    workbook = load_workbook(master_path)
    try:
        worksheet = workbook[SHEET_NAME]
        target_column = find_waterfall_column(worksheet, waterfall_date, get_column_letter)
        written = []
        for row, (source_key, value) in update_map.items():
            cell = f"{target_column}{row}"
            before = worksheet[cell].value
            if isinstance(before, str) and before.startswith("="):
                raise ValueError(f"{cell} contains a formula; refusing to overwrite it.")
            number_format = worksheet[cell].number_format
            worksheet[cell] = value
            worksheet[cell].number_format = number_format
            written.append(
                {
                    "cell": cell,
                    "label": TARGET_ROWS[row],
                    "source": source_refs[source_key],
                    "before": before,
                    "written_value": value,
                }
            )
        preserved_formulas = {
            f"{target_column}{row}": worksheet[f"{target_column}{row}"].value
            for row in FORMULA_ROWS_TO_PRESERVE
        }
        workbook.save(master_path)
    finally:
        workbook.close()

    verify_workbook = load_workbook(master_path, data_only=False)
    try:
        verify_sheet = verify_workbook[SHEET_NAME]
        verified = [
            {
                **item,
                "verified_value": verify_sheet[item["cell"]].value,
                "verified_number_format": verify_sheet[item["cell"]].number_format,
            }
            for item in written
        ]
        verified_formulas = {
            cell: verify_sheet[cell].value for cell in preserved_formulas
        }
    finally:
        verify_workbook.close()

    return {
        "master": str(master_path),
        "daily_cash_balance": str(daily_cash_balance),
        "sheet": SHEET_NAME,
        "waterfall_date": waterfall_date.date().isoformat(),
        "daily_cash_balance_date": balance_date.date().isoformat(),
        "daily_cash_balance_column": source["source_column"],
        "target_column": target_column,
        "written": verified,
        "preserved_formulas": verified_formulas,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", required=True, type=Path, help="Waterfall root folder.")
    parser.add_argument("--waterfall-date", required=True, help="Waterfall date, YYYY-MM-DD.")
    parser.add_argument(
        "--daily-cash-balance",
        required=True,
        type=Path,
        help="Downloaded Daily Cash Balance workbook.",
    )
    parser.add_argument("--pretty", action="store_true", help="Pretty-print JSON.")
    args = parser.parse_args()

    result = write_bank_balances(args.root, args.daily_cash_balance, parse_date(args.waterfall_date))
    print(json.dumps(result, ensure_ascii=False, indent=2 if args.pretty else None, default=str))
    return 0


if __name__ == "__main__":
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    raise SystemExit(main())
