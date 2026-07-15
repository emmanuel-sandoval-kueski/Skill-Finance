# Waterfall VPC Reference

## Known Root

`PATH_TO_WATERFALL_ROOT`

Known items observed on 2026-06-15:

- `Daily Portfolio\YYYY-MM-DD_part-0.xlsx` is preferred when available.
- Older runs may use `Daily Portfolio\YYYY-MM-DD_part-0.csv`.
- `Master Kueski Waterfall_Reporting - VPC.xlsx`
- Folders: `2020`, `2021`, `2022`, `2023`, `2024`, `2025`, `2026`, `Daily Portfolio`, `Template`

## Master Workbook

Main file:

`Master Kueski Waterfall_Reporting - VPC.xlsx`

Observed sheets:

- `Contacts`
- `Waterfall Reporting`
- `Waterfall Cash`
- `Waterfall Worksheet`
- `Scenarios`
- `HistoricalPrices - WSJ`
- `MonthEnd Reporting`
- `NEW - Cash Collections`
- `Banxico Exchange Rate`
- `Archive>`
- `Waterfall Reporting (5th Amd)`
- `MonthEnd Reporting (5th Amd) `
- `NEW - Charge-Offs `
- `Waterfall Worksheet (old)`

Useful observed structure:

- `Waterfall Reporting` contains daily reporting metrics by date across columns. Row 3 contains dates, row 5 `USD / MXN`, row 6 `UDI / MXN`, and the eligible portfolio calculation section starts around row 7.
- `Waterfall Cash` links to `Waterfall Reporting`, including current balance references such as `='Waterfall Reporting'!FE3` and account balance rows.
- `Waterfall Worksheet` links to `Waterfall Reporting` and `Waterfall Cash`, including the waterfall date and exchange rate.
- `MonthEnd Reporting` contains monthly reporting metrics and historical monthly origination statistics.
- `NEW - Cash Collections` and `NEW - Charge-Offs ` use cohort/month tables with months across columns.

## Daily Portfolio CSV

Observed required columns:

- `PRODUCT`
- `LOAN_STATUS`
- `PENDING_CAPITAL`
- `PENDING_CAPITAL_NEW`
- `PENDING_CAPITAL_RECURRENT`

Observed optional/detail columns include term buckets:

- `LOAN_TERM_NEW_1_60`
- `LOAN_TERM_RECURRENT_1_60`
- `LOAN_TERM_NEW_61_90`
- `LOAN_TERM_RECURRENT_61_90`
- `LOAN_TERM_NEW_91_150`
- `LOAN_TERM_RECURRENT_91_150`
- `LOAN_TERM_NEW_151_180`
- `LOAN_TERM_RECURRENT_151_180`
- `LOAN_TERM_NEW_181_200`
- `LOAN_TERM_RECURRENT_181_200`
- `LOAN_TERM_NEW_151_200`
- `LOAN_TERM_RECURRENT_151_200`
- `LOAN_TERM_NEW_201_365`
- `LOAN_TERM_RECURRENT_201_365`

Observed optional/detail columns include amount buckets:

- `LOAN_AMOUNT_NEW_0_5000`
- `LOAN_AMOUNT_RECURRENT_0_5000`
- `LOAN_AMOUNT_NEW_5000_10000`
- `LOAN_AMOUNT_RECURRENT_5000_10000`
- `LOAN_AMOUNT_NEW_10000_15000`
- `LOAN_AMOUNT_RECURRENT_10000_15000`
- `LOAN_AMOUNT_NEW_15000_21000`
- `LOAN_AMOUNT_RECURRENT_15000_21000`
- `LOAN_AMOUNT_NEW_21000_50000`
- `LOAN_AMOUNT_RECURRENT_21000_50000`

Common validation checks:

- The file exists and is readable.
- Required columns exist exactly.
- `PRODUCT` and `LOAN_STATUS` are not blank.
- `(PRODUCT, LOAN_STATUS)` combinations are not duplicated unless the user expects duplicates.
- Numeric portfolio columns parse as numbers.
- `PENDING_CAPITAL` approximately equals `PENDING_CAPITAL_NEW + PENDING_CAPITAL_RECURRENT` at row level, allowing a small rounding tolerance.
- Totals by product/status are reviewed before any workbook update.
- If the CSV contains scientific notation, convert it to plain numeric text before diagnosing mismatches. If the scientific value has already been rounded in the source file, the original hidden precision cannot be recovered from the CSV.

## Confirmed Business Rules

- Waterfall date comes from row 3 of `Waterfall Reporting`.
- USD/MXN exchange rate goes in row `5` of the same waterfall date column. Use the exchange rate from Daily Cash Balance for one calendar day before the waterfall date. Example: waterfall `2026-06-17` uses Daily Cash Balance `2026-06-16`; in the observed 2026 tab this was column `FM`, and the target Master cell was `PE5`.
- UDI/MXN goes in row `6` of the same waterfall date column. Use Banxico/SIE series `SP68257` (`Valor de UDIS`) for one calendar day before the waterfall date. Example: waterfall `2026-06-22` uses UDI `2026-06-21` and writes it to `PG6`.
- Bank balances also use Daily Cash Balance for one calendar day before the waterfall date. In the observed 2026 tab, source dates are in row `4`; for waterfall `2026-06-17`, source date `2026-06-16` was column `FM`.
- Daily Portfolio date must be exactly two calendar days before the waterfall date, even if that date falls on a weekend.
- If the exact two-days-prior CSV does not exist, stop and tell the user. Do not use another portfolio automatically.
- Product mapping:
  - `cash` = Kueski Cash
  - `cash installments` = Kueski Cash Installments
  - `pay` = Kueski Pay
- Customer type mapping:
  - `*_NEW` = Cliente nuevo
  - `*_RECURRENT` = Cliente recurrente
- Use pending capital only. Do not use counts or other amounts.
- Checks equal calculated summary total minus the corresponding source total. Expected result is zero.
- Always apply operational rounding: absolute differences up to MXN `5.00` are acceptable and should not block the workflow. Label them as operational rounding so the user can see them.

## Waterfall Reporting Portfolio Rows

Observed row map in `Waterfall Reporting`:

- Kueski Cash new customers: rows `18:22`
- Kueski Cash repeat customers: rows `27:31`
- Kueski Cash Installments new customers: rows `38:42`
- Kueski Cash Installments repeat customers: rows `47:51`
- Kueski Pay new customers delinquency: rows `73:79`; row `74` is the aggregate `Past Due (1 - 29)` line and should be zero when rows `75` and `76` are filled separately.
- Kueski Pay new customers by size: rows `83:86`; row `86` should include both `15,000-21,000` and `21,000-50,000` if both columns exist.
- Kueski Pay new customers by initial term: rows `90:94`.
- Kueski Pay repeat customers delinquency: rows `99:105`; row `100` is the aggregate `Past Due (1 - 29)` line and should be zero when rows `101` and `102` are filled separately.
- Kueski Pay repeat customers by size: rows `109:112`; row `112` should include both `15,000-21,000` and `21,000-50,000` if both columns exist.
- Kueski Pay repeat customers by initial term: rows `116:120`.
- Kueski Pay term concentration rows:
  - `145`: new customers, 151 to 180 days in initial term.
  - `146`: repeat customers, 151 to 180 days in initial term.
  - `151`: new customers, 180+ days in initial term. Sum `181-200` plus `201-365`.
  - `152`: repeat customers, 180+ days in initial term. Sum `181-200` plus `201-365`.
- Do not overwrite rows `145`, `146`, `151`, or `152` when they contain formulas in the target column. Skip them entirely; Excel should calculate them from rows `93`, `94`, `119`, and `120`.
- Kueski Pay special cross rows with `> MXN 10,000` in principal:
  - `170`: new customers, `> MXN 10,000` and `151 to 180 days`.
  - `171`: repeat customers, `> MXN 10,000` and `151 to 180 days`.
  - `173`: new customers, `> MXN 10,000` and `180+ days`.
  - `174`: repeat customers, `> MXN 10,000` and `180+ days`.

## Waterfall Reporting Bank Balance Rows

Observed row map in `Waterfall Reporting`:

- `295`: Trust Payments Account (Acct# 0105558743) (MXN). Always write `0`.
- `296`: Trust Payments Account (Acct# 65508733984) (MXN). Always write `0`.
- `298`: Trust Fees Sub-Account (Acct#  08483) (MXN). Always write `0`.
- `299`: Trust Debt Service Sub-Account (Acct# 08484) (MXN). Source: Daily Cash Balance `Trust Fees Sub-Account (Acct# 8484) (MXN) Invex`.
- `300`: Total Trust Cash (MXN). Formula row; do not overwrite.
- `302`: BBVA Bancomer (Acct# 5165) - Acct VPC Funds Into (USD). Source: Daily Cash Balance `Bancomer - 0196215165 (Línea de crédito VPC) USD`.
- `303`: BBVA Bancomer (Acct# 4869) - Acct Trust funds Into (MXN). Source: Daily Cash Balance `Bancomer - 0192734869 (Colocación) MXN`.
- `304`: J.P. Morgan (Acct# 6896) - Acct Trust funds Into (MXN). Source: Daily Cash Balance `Banco J.P. Morgan SA-77646896 (Sofom) MXN`.
- `305`: STP Kueski Cash Single Payment(Acct# 1000005). Source: Daily Cash Balance `STP Microloan- KCash Single Payment - 646180109701000005`.
- `306`: STP Kueski Cash Installments (Acct# 2000004). Source: Daily Cash Balance `STP MXN- KCash Installments - 646180109702000004`.
- `307`: STP Refunds (Acct# 4000002). Source: Daily Cash Balance `STP MXN- Devoluciones - 646180109704000002`.
- `308`: Bancomer - (Acct#0696) Kueski Cash Origination (MXN). Source: Daily Cash Balance `Bancomer - 0110510696 (Buffer / Kcash SP) MXN`.
- `309`: Bancomer - (Acct#2760) Kueski Installments Origination (MXN). Source: Daily Cash Balance `Bancomer - 0119762760 (Installments) MXN`.
- `310`: Other Kueski Accounts (MXN). Source: Daily Cash Balance `Kueski Sofom in Mexico` minus row `308` source minus row `309` source.
- `311`: Morgan Stanley (Acct# 1172, Acct# 9252) (USD). Source: Daily Cash Balance `Morgan Stanley - 40611172 / 711-019252`.
- `312`: Total Corporate Liquidity (USD). Source: Daily Cash Balance `Grand Total Cash at the End of the Period (USD)`.
- `313`: Total Cash Balance (Trust + Kueski Sofom) (USD). Formula row; do not overwrite.
