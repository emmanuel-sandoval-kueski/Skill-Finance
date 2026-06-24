---
name: vpc-portfolio
description: "Calculate and update VPC Portfolio, Origination, Loans Current + Par 1-29, and Metrics reports from monthly LLD CSV exports for Microloan, Cash Installments, and Purchase Finance Ins. Use when Codex needs to automate the VPC Portfolio workbook: filter loan_status and fideicomiso, group user_status by product-specific buckets, split Microloan fideicomisos, count unique loans by serial_pagare, sum pending principal balances, calculate Origination using capital_prestado with mandatory activity_year/activity_month filters, and calculate loan-level weighted Metrics."
---

# VPC Portfolio

## Overview

Use this skill to calculate the monthly Portfolio tables from LLD CSV files. Prefer the bundled script because the source files are large and the rules are specific enough that manual spreadsheet work is error-prone.

## Quick Start

Run:

```bash
python scripts/calculate_vpc_portfolio.py "PATH_TO_MONTH_FOLDER"
```

If the system `python` command is unavailable, use the bundled Codex Python runtime from `load_workspace_dependencies`.

Useful options:

```bash
python scripts/calculate_vpc_portfolio.py "PATH_TO_MONTH_FOLDER" --format markdown
python scripts/calculate_vpc_portfolio.py "PATH_TO_MONTH_FOLDER" --format csv --output portfolio.csv
python scripts/calculate_vpc_portfolio.py "PATH_TO_MONTH_FOLDER" --format json --output portfolio.json
```

## Portfolio Rules

Use all CSV files in the selected folder whose names contain these product labels:

- `Microloan`
- `Cash Installments`
- `Purchase Finance Ins`

For every product:

- Exclude `loan_status` values `Fully Paid`, `Sold`, `Past due (180<)`, and `Pass due (180<)`.
- Use recurrence column `recurrencia_VPC`; if absent, use `recurrencia_vpc`.
- Keep only recurrence values `Nuevo` and `Recurrente`.
- Count loans as unique `serial_pagare` values.
- Sum `saldo_pendiente_de_capital`; if absent, use `saldo_pendiente_de_capital_capital_en_deuda`.
- Report totals by recurrence and product. Totals must count unique loans from the underlying rows, not by summing visible row counts.

For `Cash Installments` and `Purchase Finance Ins`, filter `fideicomiso` to only `Fideicomiso VPC : F/5761`.

For `Microloan`, split and report both fideicomisos:

- `Fideicomiso VPC : F/5761`
- `Fideicomiso BBVA`

Also include a combined Microloan total across both fideicomisos.

## User Status Mapping

For `Microloan` and `Cash Installments`:

- `Par < 0` and `Par 0` -> `Current`
- `Par 1-3`, `Par 4-5`, `Par 6-7`, `Par 8-14`, and `Par 15-29` -> `Past due (1-29)`
- Keep `Par 30-59`, `Par 60-89`, `Par 90-179`, and `Par 180<` separate.

For `Purchase Finance Ins`:

- `Par < 0` and `Par 0` -> `Current`
- `Par 1-3` and `Par 4-5` -> `Past due (1-5)`
- `Par 6-7`, `Par 8-14`, and `Par 15-29` -> `Past due (6-29)`
- Keep `Par 30-59`, `Par 60-89`, `Par 90-179`, and `Par 180<` separate.

## Purchase Finance Ins Classification Metric

This is the approved layout for the Purchase Finance Ins classification metric in `VPC Portfolio.xlsx`.

When the user asks to add or refresh the Purchase Finance Ins classification metric, calculate only `Purchase Finance Ins` rows after applying the normal Portfolio filters:

- Exclude `loan_status` values `Fully Paid`, `Sold`, `Past due (180<)`, and `Pass due (180<)`.
- Keep only `fideicomiso = Fideicomiso VPC : F/5761`.
- Keep only recurrence values `Nuevo` and `Recurrente`.
- Keep only grouped user statuses `Current`, `Past due (1-5)`, and `Past due (6-29)`.

For the master workbook section, use two separate blocks, not a cross-tab of amount and term together:

- Block 1: group by `recurrencia_VPC` and `clasificacion_monto`.
- Block 2: group by `recurrencia_VPC` and `clasificacion_plazo`.

In both blocks, include only grouped user statuses `Current`, `Past due (1-5)`, and `Past due (6-29)`, and sum `saldo_pendiente_de_capital` across those included statuses. Add `Total Nuevo` and `Total Recurrente` rows.

The bundled script below calculates the detailed basis by recurrence, grouped user status, amount classification, and term classification; aggregate its output into the two workbook blocks above:

```bash
python scripts/calculate_pfi_classification_metric.py "PATH_TO_MONTH_FOLDER" --output pfi_classification.json
```

In the master workbook, place these sections after `# Loans unicos por serial_pagare` in the `Portafolio` sheet. The preferred titles are:

- `Portfolio Purchase Finance Ins - User Status: Current, Past due (1-5), Past due (6-29) - clasificacion_monto`
- `Portfolio Purchase Finance Ins - User Status: Current, Past due (1-5), Past due (6-29) - clasificacion_plazo`

## Origination Sheet

When the user asks to add or refresh origination, create or update a separate worksheet named `Origination` in `VPC Portfolio.xlsx`.

Use all monthly LLD CSV files for:

- `Microloan`
- `Cash Installments`
- `Purchase Finance Ins`

For origination:

- Keep only `fideicomiso = Fideicomiso VPC : F/5761`.
- Filter by origination period for each monthly folder:
  - For folder `2026 01`, keep only `activity_year = 2026` and `activity_month = 1`.
  - For folder `2026 02`, keep only `activity_year = 2026` and `activity_month = 2`.
  - Continue the same pattern for every following month.
  - In Microloan files, use `activity_year` and `activity_month`.
  - In Cash Installments and Purchase Finance Ins files, use the equivalent columns `anio_prestamo_depositado` and `mes_prestamo_depositado` when `activity_year` and `activity_month` are not present.
- Use recurrence column `recurrencia_VPC`; if absent, use `recurrencia_vpc`.
- Keep only recurrence values `Nuevo` and `Recurrente`.
- Split `is_multiproduct_user` as:
  - `false` -> `No multiproduct`
  - `true` -> `Multiproduct`
- Count loans as unique `serial_pagare` values.
- Sum `capital_prestado` once per unique `serial_pagare` inside each product, recurrence, and multiproduct group. This avoids over-counting installment files where the same loan can appear on multiple rows.

The approved `Origination` worksheet layout has two blocks:

- `Capital prestado`
- `# Loans unicos por serial_pagare`

Both blocks use rows by product, `Fideicomiso VPC : F/5761`, recurrence, and multiproduct group, with month columns such as `Enero`, `Febrero`, `Marzo`, `Abril`, etc. Include `Total Nuevo`, `Total Recurrente`, and `Total producto` rows for each product.

Use the bundled script:

```bash
python scripts/calculate_origination.py "PATH_TO_MONTH_FOLDER" --output origination.json
```

## Loans Current + Par 1-29 Sheet

When the user asks to add or refresh `Loans Current + Par 1-29`, create or update a separate worksheet with that exact name in `VPC Portfolio.xlsx`.

Use all monthly LLD CSV files for:

- `Microloan`
- `Cash Installments`
- `Purchase Finance Ins`

For this worksheet:

- Exclude `loan_status` values `Fully Paid`, `Sold`, `Past due (180<)`, and `Pass due (180<)`.
- Keep only `fideicomiso = Fideicomiso VPC : F/5761`.
- Include only original `user_status` values `Par < 0`, `Par 0`, `Par 1-3`, `Par 4-5`, `Par 6-7`, `Par 8-14`, and `Par 15-29`.
- Present those statuses as one grouped concept: `Current + Par 1-29`.
- Use recurrence column `recurrencia_VPC`; if absent, use `recurrencia_vpc`.
- Keep only recurrence values `Nuevo` and `Recurrente`.
- Split `is_multiproduct_user` as:
  - `false` -> `No multiproduct`
  - `true` -> `Multiproduct`
- Count loans as unique `serial_pagare` values.

The worksheet should have one block named `# Loans unicos por serial_pagare`, with rows by product, `Fideicomiso VPC : F/5761`, recurrence, and multiproduct group. Include `Total Nuevo`, `Total Recurrente`, and `Total producto` rows for each product, with month columns such as `Enero`, `Febrero`, `Marzo`, `Abril`, etc.

Use the bundled script:

```bash
python scripts/calculate_loans_current_par_1_29.py "PATH_TO_MONTH_FOLDER" --output loans_current_par_1_29.json
```

## Metrics Sheet

When the user asks to add or refresh `Metrics`, create or update a separate worksheet named `Metrics` in `VPC Portfolio.xlsx`.

Use all monthly LLD CSV files for:

- `Microloan`
- `Cash Installments`
- `Purchase Finance Ins`

For this worksheet:

- Exclude `loan_status` values `Fully Paid`, `Sold`, `Past due (180<)`, and `Pass due (180<)`.
- Keep only `fideicomiso = Fideicomiso VPC : F/5761`.
- Calculate at the unique-loan level using one row per `serial_pagare`.
- Use `capital_prestado` as `loan_amount`.
- For `Microloan`, use `plazo_de_prestamo` as `loan_term`.
- For `Cash Installments` and `Purchase Finance Ins`, use only `plazo_prestamo` as `loan_term`.
- Use `tasa_de_interes_ordinario` as `interest_rate`.
- Use `loan_score` as `loan_score`.

Create four reporting groups:

- `Microloan` with `is_multiproduct_user = false`.
- `Cash Installments` with `is_multiproduct_user = false`.
- `Purchase Finance Ins` with `is_multiproduct_user = false`.
- `Multiproduct`, consolidating all loans across the three products where `is_multiproduct_user = true`.

Calculate these metrics by group and month:

- `weighted avg loan term` = `ROUND(SUM(loan_amount * loan_term) / SUM(loan_amount), 4)`
- `max loan term` = `MAX(loan_term)`
- `min loan term` = `MIN(loan_term)`
- `avg loan amount` = `ROUND(AVG(loan_amount), 4)`
- `min loan amount` = `MIN(loan_amount)`
- `max loan amount` = `MAX(loan_amount)`
- `weighted avg interest rate` = `ROUND(SUM(loan_amount * interest_rate) / SUM(loan_amount) * 360, 4)`
- `max interest rate` = `MAX(interest_rate * 360)`
- `min interest rate` = `MIN(interest_rate * 360)`
- `weighted avg k score` = `ROUND(SUM(loan_amount * loan_score) / SUM(loan_amount), 4)`

The worksheet should use rows by product/segment, `Fideicomiso VPC : F/5761`, multiproduct group, and metric, with month columns such as `Enero`, `Febrero`, `Marzo`, `Abril`, etc. Include a validation block with files processed, rows read, unique loans used, conversion errors, and warnings.

Use the bundled script:

```bash
python scripts/calculate_vpc_metrics.py "PATH_TO_MONTH_FOLDER" --output metrics.json
```

## Subsequent Monthly Updates

When the user asks to update only the latest month, keep the existing workbook layout and fill only that month's column in all existing VPC report worksheets:

- `Portafolio`
- `Origination`
- `Loans Current + Par 1-29`
- `Metrics`

Use the monthly folder name to infer the month and, for origination, apply the same `activity_year` and `activity_month` filter for that month. For example, folder `2026 05` means update the `Mayo` column and use `activity_year = 2026` / `activity_month = 5`.

Prefer the bundled combined monthly script so all metrics are calculated consistently from the same monthly folder:

```bash
python scripts/calculate_vpc_monthly_update.py "PATH_TO_MONTH_FOLDER" --output vpc_monthly_update.json
```

Also run the Metrics script for the same monthly folder and fill only the latest month column in `Metrics`:

```bash
python scripts/calculate_vpc_metrics.py "PATH_TO_MONTH_FOLDER" --output metrics.json
```

## Delivering Results

Return concise tables with:

- Product
- Fideicomiso when relevant, especially for Microloan
- Recurrence: `Nuevo` or `Recurrente`
- Grouped user status
- Number of unique loans
- Sum of pending principal balance

Mention the script validation line, especially `parse_errors`. If there are missing columns, unknown files, or conversion errors, explain them in plain language before trusting the totals.

## Master Report Destinations

When the user asks to update, add, refresh, or append VPC Portfolio information, ask for or use the workbook path provided in the current task. Do not assume a hardcoded local path.

```text
PATH_TO_VPC_PORTFOLIO_WORKBOOK
```

Keep the workbook compact with a single sheet named `Portafolio` unless the user explicitly asks for a different layout. Preserve the existing structure where months are columns and the row dimensions are product, fideicomiso, recurrence, and user status.

If the user asks to mirror the same updated view to Google Sheets and Google Sheets write/import capability is available, ask for or use the Google Sheet URL provided in the current task.

```text
GOOGLE_SHEET_URL
```

If only read access tools are available, update the local Excel master first and tell the user that the Google Sheet mirror still needs a write-capable connector/action before it can be synchronized.
