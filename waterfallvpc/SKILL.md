---
name: waterfall-vpc
description: Automate and review a Kueski VPC Waterfall process. Use when Codex needs to inspect or update a Waterfall folder, validate Daily Portfolio CSV files, inspect the Master Kueski Waterfall_Reporting - VPC workbook, prepare inputs for VPC reporting, reconcile portfolio totals, or build Python automation around Waterfall files.
---

# Waterfall VPC

## Purpose

Use this skill for the Kueski VPC Waterfall workflow centered on:

- `PATH_TO_WATERFALL_ROOT`
- `Daily Portfolio\*.xlsx` or `Daily Portfolio\*.csv`
- `Master Kueski Waterfall_Reporting - VPC.xlsx`

Treat the user as non-technical: explain findings in plain Spanish unless they ask otherwise. Before changing live Excel files, confirm exactly what should be updated, which date/period to use, and whether to make a backup copy.

## Standard Workflow

1. Confirm the target period or date.
2. Inspect the folder with read-only commands before editing anything.
3. Use `scripts/waterfall_vpc_inspect.py` to inventory the Master workbook and latest Daily Portfolio file.
4. Use `scripts/validate_daily_portfolio.py` to validate the Daily Portfolio CSV and summarize totals.
5. Use `scripts/prepare_waterfall_portfolio_update.py` to calculate the values for the target Waterfall Reporting column and present the row map before writing anything.
6. Read `references/waterfall-vpc-reference.md` when formulas, sheet names, expected columns, or file locations matter.
7. Present the calculated row map first before adding new automation or editing `Master Kueski Waterfall_Reporting - VPC.xlsx`.
8. After any generated output, report what changed and what was only checked.

## Scripts

Run scripts with a Python that has `openpyxl` available. In Codex Desktop, prefer the bundled Python from `load_workspace_dependencies` when system Python is not available.

### Inventory the Waterfall files

```powershell
& "<python.exe>" scripts/waterfall_vpc_inspect.py `
  --root "PATH_TO_WATERFALL_ROOT"
```

This reports whether the expected folders/files exist, identifies the latest Daily Portfolio CSV, and lists Master workbook sheets, dimensions, and formula counts.

### Validate a Daily Portfolio CSV

```powershell
& "<python.exe>" scripts/validate_daily_portfolio.py `
  --csv "PATH_TO_WATERFALL_ROOT\Daily Portfolio\YYYY-MM-DD_part-0.csv"
```

This checks required columns, numeric fields, duplicate product/status rows, blank keys, and summary totals by product and loan status.

### Normalize scientific notation in Daily Portfolio

```powershell
& "<python.exe>" scripts/normalize_daily_portfolio_csv.py `
  --csv "PATH_TO_WATERFALL_ROOT\Daily Portfolio\YYYY-MM-DD_part-0.csv" `
  --output "<workspace>\outputs\Daily_Portfolio_2026-06-15_normalized.csv"
```

This expands values such as `4.78E+08` into plain numeric text such as `478000000`. It cannot recover precision that was already lost in the source CSV before export.

### Prepare the Waterfall Reporting row map

```powershell
& "<python.exe>" scripts/prepare_waterfall_portfolio_update.py `
  --root "PATH_TO_WATERFALL_ROOT" `
  --waterfall-date 2026-06-15
```

This finds the target date in row 3 of `Waterfall Reporting`, requires the exact Daily Portfolio file from two calendar days earlier, calculates the portfolio blocks, and prints the proposed row/cell/value map. Prefer `.xlsx` Daily Portfolio files when available because they preserve full numeric precision. It is read-only.

### Write the approved portfolio values to the Master

```powershell
& "<python.exe>" scripts/write_waterfall_portfolio_update.py `
  --root "PATH_TO_WATERFALL_ROOT" `
  --waterfall-date 2026-06-15
```

This writes only the calculated row map cells into `Waterfall Reporting` for the target date column. It refuses to write if checks do not pass after operational rounding.

Never overwrite formula cells. Formula cells such as `145`, `146`, `151`, and `152` in the target Waterfall Reporting column must be skipped entirely because the workbook calculates them from other updated rows.

### Write the approved exchange rate to the Master

```powershell
& "<python.exe>" scripts/write_waterfall_exchange_rate.py `
  --root "PATH_TO_WATERFALL_ROOT" `
  --waterfall-date 2026-06-17 `
  --exchange-rate 17.2067 `
  --pretty
```

This writes the USD/MXN exchange rate into row `5` of `Waterfall Reporting` for the waterfall date column found in row `3`. The exchange rate source date must be one calendar day before the waterfall date. For example, waterfall `2026-06-17` uses the Daily Cash Balance exchange rate for `2026-06-16`.

### Write the Banxico UDI value to the Master

```powershell
& "<python.exe>" scripts/write_waterfall_udi.py `
  --root "PATH_TO_WATERFALL_ROOT" `
  --waterfall-date 2026-06-22 `
  --pretty
```

This fetches Banxico/SIE series `SP68257` (`Valor de UDIS`) for one calendar day before the waterfall date and writes it into row `6` of `Waterfall Reporting` for the waterfall date column found in row `3`. For example, waterfall `2026-06-22` uses the UDI value for `2026-06-21` and writes it to `PG6`. If Banxico is temporarily unavailable, use `--udi-value <approved value>` only after the user confirms the value.

### Write Daily Cash Balance bank balances to the Master

```powershell
& "<python.exe>" scripts/write_waterfall_bank_balances.py `
  --root "PATH_TO_WATERFALL_ROOT" `
  --waterfall-date 2026-06-17 `
  --daily-cash-balance "<workspace>\outputs\Daily Cash Balance 2026-06-17 fetch.xlsx" `
  --pretty
```

This writes bank balances into `Waterfall Reporting` for the waterfall date column found in row `3`. The source Daily Cash Balance date is always one calendar day before the waterfall date, found in row `4` of the `2026` tab. It writes fixed zeros to rows `295`, `296`, and `298`; writes Daily Cash Balance-derived values to rows `299` and `302:312`; preserves formulas in rows `300` and `313`; and calculates `Other Kueski Accounts (MXN)` as `Kueski Sofom in Mexico - Bancomer 0110510696 - Bancomer 0119762760`.

## Guardrails

- Do not modify Dropbox Waterfall files without explicit confirmation.
- Prefer creating outputs in the current workspace `outputs` folder or a dated copy next to the source file only when the user asks for a deliverable.
- Preserve formulas, formats, sheet names, hidden sheets, and workbook links when editing Excel.
- Explain in simple terms what each validation means and why it matters.
- Keep scripts deterministic and read-only unless their name and help text clearly say they write files.
