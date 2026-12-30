# Retail sales and margin analysis (SWYNEX Task 02)
Synthetic practice data; a fictional case.

## Workflow
`input/retail-sales-raw.csv` → `Raw` sheet → `Clean` sheet (flags and row amounts) → summary sheets → `output/sales-margin-analysis.xlsx`

Tools: Excel formulas, built with Python (pandas, openpyxl) and recalculated in LibreOffice. AI assistance (Claude) was used.

Reproduce (from this folder; needs Python, pandas, openpyxl, LibreOffice):
`python scripts/build.py input/retail-sales-raw.csv output/sales-margin-analysis.xlsx`, then `python scripts/validate.py`.
`build.py` calls a recalculation helper at `/mnt/skills/public/xlsx/scripts/recalc.py` that is specific to the build environment. Elsewhere, remove that call and open the workbook in Excel to calculate it.

## Cleaning results
525 input rows = 25 exact duplicates + 10 invalid dates + 7 missing prices + 483 valid. Of the valid rows, 39 are returns.

## Totals
Net sales 699,180.00 | Cost 454,517.12 | Gross profit 244,662.88 | Margin 35.0% | Return rate 8.1%
The source does not state a currency.

## Findings
1. Net sales rose 20.1% from January (122,380) to May (146,920), with the peak in March (150,400).
2. March had the highest sales but the lowest monthly margin, 33.1%, against 37.1% in February. Home in March had the lowest month-category margin (29.2%).
3. Home led categories in net sales (190,450), gross profit (68,606) and margin (36.0%).
4. West had the highest net sales (195,320). North had the highest margin (36.2%). South was lowest in sales (142,400) and margin (33.6%).
5. Electronics had the highest category return rate (10.1%, 13 of 129), compared with 6.0% for Office (7 of 116).

## Assumptions
- Task 01 cleaned rows were not supplied to this analysis, so cleaning was redone from the raw file.
- Exact duplicates are removed, keeping the first. Category and region spacing and capitalisation are standardised.
- Rows with invalid dates or missing prices are excluded, not estimated.
- Quantity must be a positive whole number, price positive, cost zero or more, returned 0 or 1.
- Returned rows are excluded from sales and cost but counted in the return rate.

## Validation
See `validation/validation-results.csv`.

## Limitations
- Only five months of synthetic data; no conclusions about seasonality or causes.
- Excluding 17 rows for bad date or price may understate totals.
- Gross profit ignores overheads, discounts and return handling costs.
- The month, region and category lists are set by the build script; new values require a rebuild.
