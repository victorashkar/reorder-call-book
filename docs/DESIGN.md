# Design: reorder-call-book

## Problem
A sales operations analyst has to hand the sales team a weekly list of accounts to follow up. A flat rule such as "no order in 90 days" is late for accounts that order every two weeks and raises false alarms for accounts that order twice a year.

The project is a small versioned Python package that turns real order lines into an Excel call book. Each account is judged against its own ordering rhythm (days since last order divided by its median gap between orders, with a floor on that gap for very frequent buyers), and the list is ranked by trailing revenue at risk.

The rule is tested, not assumed. At past month-end cutoffs, using only earlier orders, the package compares it with the flat 90-day rule on which accounts then placed no order in the following window. Both are scored on a list of the same length, so the comparison is fair. The result is reported whichever rule wins.

The workbook is the product:
- Live XLOOKUP and SUMIFS formulas and named ranges.
- A threshold cell the user can change, which reflows the call list flags.
- A native Excel pivot table of revenue by country and month, refreshable in Excel.
- Native charts.
- A Checks sheet that reconciles totals back to the source.

Limits stated up front:
- The data is from one UK online retailer, 2009 to 2011. It is not any employer's data or work.
- It has no sales reps or quotas. The account-owner column is synthetic and labelled as such on every sheet that shows it.
- The small test fixtures are synthetic and say so.
- "No order in the window" is not proof that a customer was lost.

Target roles: Entry-level and intern roles in sales operations, business analysis, business operations, data analysis and operations, where Excel, pivot tables and recurring sales reporting are daily work.

## Data (real, public)
- UCI Machine Learning Repository: Online Retail II (Chen, D.), about 1 million invoice lines, December 2009 to December 2011. Dataset page: https://archive.ics.uci.edu/dataset/502/online+retail+ii: https://archive.ics.uci.edu/static/public/502/online+retail+ii.zip (CC BY 4.0)

Project type: cli-or-library-package

## Architecture
library; UI: spreadsheet; stack: Microsoft Excel (.xlsx: XLOOKUP, SUMIFS, named ranges, native pivot table, native charts), Python, openpyxl (including its pivot table and pivot cache objects), SQL, DuckDB, pytest, LibreOffice headless (free, recalculates formulas in tests), Plain HTML and JavaScript for a small static preview and download page, Git with tagged releases, GitHub Actions

## Modules
- fetch: download the UCI zip, record its SHA-256 and row counts; raw data is not committed
- clean (SQL): handle cancellations, returns, missing customer IDs, non-product stock codes and duplicate lines, with a counted reason for every excluded row
- cadence (SQL): per-account order dates, median gap, days since last order, overdue ratio and trailing 12-month revenue; accounts with too few orders are marked as not scorable
- backtest: rolling month-end cutoffs with no future data, comparing the cadence rule with the 90-day rule at equal list length
- workbook: write the Data, Assumptions, Call List, Account Lookup (XLOOKUP), Summary (SUMIFS), Pivot, Charts, Backtest, Checks and Notes sheets; Data holds account-month rows so it stays within Excel limits
- pivot: build the pivot cache and pivot table parts so Excel treats it as a real, refreshable pivot
- preview: export recalculated sheet values to a static page with a download link to artifacts/reorder-call-book.xlsx
- cli: fetch, build, check and backtest commands, with a changelog and versioned release
- docs: plain README and docs/HOW_IT_WORKS.md with one account worked by hand

## Results to measure
- Precision of each rule: share of flagged accounts with no order in the following window, at equal list length, per cutoff and pooled
- Recall of each rule: share of all non-returning accounts that were flagged
- Share of trailing revenue belonging to non-returning accounts that each list captured
- Sensitivity of the results to the overdue-ratio threshold and the window length
- Rows excluded by each cleaning reason, reconciled to the raw row count
- Check cells passing: workbook totals equal SQL totals to the penny

## Tests
- Hand-calculated median gap, overdue ratio and flag for a few synthetic accounts, including a single-order account and same-day orders
- Open the committed .xlsx, recalculate it in LibreOffice headless, and compare XLOOKUP, SUMIFS and check cells with independent Python and SQL results; no cell may contain an error value
- Change the threshold cell in a copy, recalculate, and confirm the flagged set changes as expected
- Pivot table parts exist, point to the Data range, and their field names match the headers; the pivot total reconciles with the source data
- Named ranges resolve to the intended cells and cover all data rows
- Backtest leakage test: adding orders after a cutoff does not change that cutoff's flags
- Cleaning reason counts plus kept rows equal input rows
- Every sheet showing the synthetic owner column carries the synthetic label
- Data validation (threshold 1 to 10, as-of date range, lookup ID list) and conditional formatting (OVERDUE rows, FAIL checks) read back from the file, with their ranges and formulas

## Demo
Open artifacts/reorder-call-book.xlsx. The Call List shows accounts ranked by revenue at risk, each with its usual gap and how far past it they are. Type an account ID in Account Lookup to see its history through XLOOKUP. Change the overdue threshold and watch the flags and totals move. Refresh the native pivot, and show the Checks sheet and the Backtest sheet comparing the two rules. The static page previews these sheets and offers the download. The screenshot is the Call List beside the backtest chart. Pivot refresh behaviour in desktop Excel should be confirmed by hand and not claimed until it has been.
