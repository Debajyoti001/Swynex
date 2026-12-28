# Retail Transaction Cleaning Project

## Project context
This is a simulated retail profitability exercise using the supplied fictional practice dataset. It is not a real client engagement.

## Input files
- `retail-sales-raw.csv`: original supplied input (kept unchanged).
- `data-dictionary.xlsx`: supplied field definitions. The fields are order_id, date, region, category, quantity, unit_price, unit_cost and returned.
- `validation-template.csv`: supplied validation template.

## Tools
- Python 3
- pandas and NumPy
- CSV and XLSX file formats

## Cleaning workflow
1. Loaded the original CSV and checked its shape and fields.
2. Compared complete rows and removed exact duplicate rows, keeping the first copy.
3. Parsed dates strictly in `YYYY-MM-DD` format.
4. Quarantined rows with invalid dates or missing `unit_price`; did not invent dates or prices.
5. Trimmed category whitespace and standardized category labels to title case.
6. Added `sales_amount`: `quantity × unit_price` for accepted non-returned rows; `0` for accepted returned rows.
7. Saved the accepted clean data, quarantined rows, quality log and validation results.

## Results
- Original input rows: 525
- Exact duplicate rows removed: 25
- Rows after exact duplicate removal: 500
- Invalid dates after deduplication: 10
- Missing unit prices after deduplication: 8
- Rows with both issues: 1
- Quarantined rows: 17
- Accepted clean rows: 483
- Duplicate order IDs remaining after exact duplicate removal: 0

## Assumptions and decisions
- Exact duplicate means every field in a row matches. The first occurrence is retained.
- A repeated `order_id` is not independently removed unless the complete row is an exact duplicate. Distinct transactions are not deleted just because amounts match.
- Date validity is checked strictly against the supplied ISO format `YYYY-MM-DD`.
- Missing `unit_price` values are not imputed because the source provides no reliable replacement.
- Records with an invalid date or missing `unit_price` are quarantined rather than deleted.
- Category values are trimmed and title-cased; no category mapping beyond whitespace/case normalization was applied.
- Returned accepted records have `sales_amount` set to 0; non-returned accepted records use quantity multiplied by unit price.

## Limitations
- The dataset is synthetic and cannot establish real-world retail profitability.
- Quarantined records need source-owner review before they can be included in sales calculations.
- No missing prices or invalid dates were inferred or repaired.
- The assignment does not specify currency, so `sales_amount` has no currency symbol.
- The calculation is a sales amount, not net profit; unit_cost is retained but no profit measure was requested.

## Validation
See `validation-results.csv` for three test cases, expected and observed results, pass/fail status and evidence references.
