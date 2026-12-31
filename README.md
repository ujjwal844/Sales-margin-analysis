# Task 02: Analyze sales and margins

All data is the supplied synthetic practice input. No real customer records.

## Files
- input/ : original files, unchanged
- output/sales_margin_analysis.xlsx : analysis workbook
- FINDINGS.md : findings (also a sheet in the workbook)
- scripts/build.py, scripts/run_tests.py : workflow
- tests/ : synthetic test inputs, their outputs, validation_results.csv and test_log.txt

## Tools and setup
Python 3.9+, `pip install openpyxl`, and LibreOffice (`soffice` on PATH) for the tests.

## Reproduce (from this folder)
    python scripts/build.py input/retail-sales-raw_task_2.csv output/sales_margin_analysis.xlsx
    python scripts/run_tests.py

## Workflow: original to output
input CSV -> Raw_Data (copied; numeric text stored as numbers) -> Calc (status and measures per row, by formula) -> summaries (SUMIFS) -> Reconciliation

Main sheets: By_Month_Category (the core requirement), By_Month, By_Category, By_Region, Template (month x region x category, in the supplied layout).

## Cleaning rules and exclusions
The Task 01 cleaned file was not available, so these rules were applied to the raw file. Rules run in this order and each row gets one status.

| Rule | Rows excluded |
|---|---|
| Exact duplicate (first copy kept) | 25 |
| Same order_id with different content | 0 |
| Blank order_id, region or category | 0 |
| Invalid date | 10 |
| Missing or non-positive unit_price | 7 |
| Quantity not a positive whole number | 0 |
| Negative or non-numeric unit_cost | 0 |
| returned not 0 or 1 | 0 |

525 raw = 483 valid + 42 excluded. Region and category are trimmed and title-cased (e.g. "home " becomes "Home").

## Definitions and assumptions
- Net sales = sum(quantity x unit_price), valid non-returned rows. Cost uses the same rows.
- Gross profit = net sales - cost. Margin % = gross profit / net sales, "N/A" if sales are zero.
- Return rate = returned valid transactions / all valid transactions.
- Rows with invalid dates or missing prices are excluded, not estimated.

## Limitations
- If your Task 01 rules differ, totals will differ.
- Formulas recalculate when existing values change. Adding rows or new months, regions or categories needs a rebuild with build.py.
- FINDINGS.md is written text and does not update automatically.
- Five months only (May ends on the 30th). Gross profit excludes overheads, tax and refund handling costs.
