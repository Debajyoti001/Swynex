SWYNEX TASK 3 — BUILD MANAGEMENT KPI DASHBOARD

DELIVERABLES
- SWYNEX_Build_management_KPI_dashboard.xlsx: interactive dashboard, cleaned data, reconciliation, validation evidence and this project documentation.
- retail_sales_cleaned.csv: cleaned calculation dataset.

SOURCE
Supplied retail-sales-raw.csv (525 rows, 8 fields). Synthetic practice data.

CLEANING
- Removed 25 exact duplicate rows (525 -> 500).
- Standardized region/category labels (trimmed whitespace and title case).
- Excluded 12 invalid-date rows and 10 rows with missing unit_price; 5 rows overlap, so 17 unique rows were excluded.
- 483 rows remain for KPI calculations.

KPI DEFINITIONS / ASSUMPTIONS
- Net Sales = quantity * unit_price for non-returned rows; returned rows contribute zero (assumed fully refunded).
- Gross Profit = net sales - quantity * unit_cost for non-returned rows; returned rows contribute zero sales and zero cost.
- Margin % = gross profit / net sales.
- Return Rate = returned rows / included rows. It is record-level, not distinct-order-level, because order_id repeats and there is no unique line identifier.
- Currency is shown as INR (₹).

DASHBOARD
Use the Month and Region dropdowns at the top of the Dashboard sheet. Select All to reset. The workbook includes KPI cards, monthly trend, category profitability and regional comparison.

VALIDATION
Three validation cases are recorded in the Validation sheet: normal input, empty region selection and invalid/missing input constraints. Expected and observed results are documented.

RECONCILIATION LIMITATION
The Task 02 output was not supplied with this task's files. The Reconciliation sheet contains independently calculated totals and regional breakdowns, but direct comparison to Task 02 remains pending until those totals are provided.

LIMITATIONS
The source has no tax, shipping, discount or partial-return fields. The simulated data must not be represented as real client/business data. Open in Excel or compatible spreadsheet software and allow formulas to recalculate.
