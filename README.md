# reorder-call-book

A Python package that turns real public order lines into an Excel call book for
a sales team: which accounts have gone quiet for longer than their own usual gap
between orders, ranked by the revenue at risk. The workbook is the product. Its
answers are live Excel formulas (SUMIFS, XLOOKUP, COUNTIF, EDATE) over named
ranges, plus a native pivot table of revenue by country and month and two
native charts drawn from those formulas, with a Checks sheet that reconciles it
to the SQL pipeline to the penny.

The data is the public UCI Online Retail II dataset (one UK online retailer,
2009 to 2011, CC BY 4.0). It is not any employer's data or work. Small test
fixtures built in code are synthetic and say so.

![Call List and Checks sheets of artifacts/reorder-call-book.xlsx, recalculated by LibreOffice](docs/call-list.png)

*The committed workbook, recalculated by LibreOffice, exported to HTML by
LibreOffice and captured with headless Chrome (`scripts/capture_screenshot.py`).*

## Problem

A sales operations analyst hands the sales team a weekly list of accounts to
follow up. A flat rule such as "no order in 90 days" is late for accounts that
order every two weeks and raises false alarms for accounts that order twice a
year. The analyst needs a list that judges each account against its own rhythm,
in a workbook the team can open, filter and trust.

## Approach

1. **Fetch** the UCI zip, record its SHA-256 and row counts, flatten both sheets to CSV.
2. **Clean** in DuckDB SQL. Every raw line is kept or gets exactly one counted
   reason to drop it (sheet overlap, no customer ID, postage and other
   non-product codes, non-positive quantity or price, duplicate, cancellation).
   Each cancellation takes its quantity back from the same customer's earlier
   kept lines of the same stock code, most recent first: a line cancelled in
   full is dropped, a line cancelled in part keeps the rest. Kept plus dropped
   must equal the raw count or the build stops.
3. **Cadence** in SQL. Per account: order days, median gap between them, days
   since the last order, overdue ratio (days since last / median gap) and
   revenue in the trailing 12 months. Accounts with fewer than 3 order days are
   not scored.
4. **Workbook** with openpyxl. Python writes inputs; every number a reader acts
   on is a formula. Changing the threshold cell reflows the flags and totals.
   The source has no sales reps, so each account gets a made-up owner from a
   fixed list of five names, chosen by a hash of its customer ID. Every sheet
   that shows it labels it "Owner (synthetic, not in the source data)". A
   Summary sheet totals revenue by country and month, and the call list by
   country, with SUMIFS and COUNTIFS.
5. **Pivot** with openpyxl's pivot objects: a native pivot table over the whole
   Data range (country down, month across, sum of revenue), with its pivot
   cache set to refresh when the file opens.
6. **Chart** with openpyxl: a Charts sheet with a line chart of revenue by
   month and a bar chart of revenue at risk by country. Their series point at
   Summary formula cells, so they move with the threshold.
7. **Backtest** at each month-end from June 2010 to September 2011: clean
   and score again using only lines dated up to the cutoff, flag accounts at or
   above the threshold, and record which accounts placed no order in the
   following 90 days.
8. **Check** by recalculating the workbook in headless LibreOffice and comparing
   its formula results with SQL and plain Python.

`docs/HOW_IT_WORKS.md` explains the rule and works one real account by hand.

## Architecture

```mermaid
flowchart LR
    UCI[(UCI Online Retail II zip)] -->|callbook fetch| RAW[data/raw CSV + manifest<br/>not committed]
    RAW -->|callbook extract| EXT[data/extract CSV<br/>committed, 18,905 lines]
    RAW --> LOAD
    EXT --> LOAD[sqlrun: load raw_lines]
    LOAD --> CLEAN[clean.sql<br/>one reason per dropped line]
    CLEAN --> CAD[cadence.sql<br/>median gap, overdue ratio,<br/>12-month revenue]
    CAD --> PIPE[pipeline: gather inputs,<br/>call order, expected totals]
    PIPE --> WB[workbook.py<br/>formulas, named ranges, checks]
    PIPE --> PV[pivot.py<br/>pivot cache + table parts]
    PV --> WB
    CH[charts.py<br/>line + bar charts<br/>over Summary cells] --> WB
    WB --> XLSX[artifacts/reorder-call-book.xlsx]
    XLSX -->|recalc.py: LibreOffice headless| VALS[recalculated values]
    VALS --> TESTS[pytest: compare with SQL and Python]
    LOAD -->|callbook backtest| BT[backtest.py<br/>per month-end cutoff:<br/>clean + cadence on lines<br/>up to the cutoff only]
    BT --> BTOUT[flags and next-90-day<br/>outcome per account]
```

| Module | One job |
|---|---|
| `fetch.py` | download, checksum, flatten the source workbook to CSV |
| `extract.py` | cut the hash-sampled extract committed for offline tests |
| `sqlrun.py` | open DuckDB, load the raw CSV as text, run packaged `.sql` files |
| `clean.py` + `sql/clean.sql` | classify every line; report counts that reconcile |
| `cadence.py` + `sql/cadence.sql` | per-account rhythm as of a cutoff, no later orders used |
| `pipeline.py` | run the steps and gather the workbook inputs |
| `owners.py` | assign each account a synthetic owner by a hash of its customer ID |
| `workbook.py` | write sheets (including the SUMIFS Summary by country), formulas, named ranges and check cells |
| `pivot.py` | write the pivot cache definition, cache records and pivot table definition over the Data range |
| `charts.py` | write the Charts sheet: a line chart and a bar chart whose series reference Summary ranges |
| `recalc.py` | recalculate a workbook with LibreOffice headless; render one sheet to PNG |
| `backtest.py` | at each month-end cutoff, clean and score with no later lines; record flags and who ordered in the next window |
| `bench.py` | time each stage |
| `cli.py` | `callbook fetch / extract / build / check / chart-png / backtest / bench` |

## Results

All numbers below were produced by this code on 2026-12-04 from the full file
(zip SHA-256 `572e3627...7bfb`, see `docs/DATA.md`).

`callbook build` (full data, threshold 2.0, at least 3 order days):

| | Lines |
|---|---:|
| Raw invoice lines | 1,067,371 |
| sheet_overlap | 22,523 |
| missing_customer_id | 235,287 |
| non_product_code | 3,652 |
| non_positive_price | 61 |
| duplicate_line | 11,665 |
| cancellation_matched (netted against an earlier kept line) | 16,002 |
| cancellation_unmatched (no earlier kept line to net against) | 1,585 |
| cancelled_in_full (order line whose whole quantity was cancelled) | 6,029 |
| unparseable, non_positive_quantity | 0 |
| **Kept** | **770,567** (kept + dropped = raw) |

Cancelled postage, discount and other non-product lines (804) count as
non_product_code and exact copies of a cancellation line (55) as duplicate_line,
so neither takes quantity back. Besides the 6,029 lines cancelled in full,
9,681 kept lines were cancelled in part (45,611 units). 126 matched
cancellations were larger than what was left to take back; their excess of
1,063 units is ignored. Netting lowers total revenue on the Data sheet from
GBP 17,068,582.72 (gross, before this change) to GBP 16,338,173.31.

The workbook has 25,431 account-month Data rows and 3,154 scored accounts. As of
2011-12-09, 788 of them are at or above twice their usual gap, with GBP 664,507.49
of trailing 12-month revenue between them. Customer 12346, second on the list
when revenue was gross (GBP 77,183.60 from one order of 74,215 units cancelled
16 minutes later), is no longer scored: without that order it has 2 order days.

Synthetic owners on the same call list (the five names are made up; the split
comes from a hash, not from any territory in the data):

| Owner (synthetic) | Accounts | Overdue | Revenue at risk (GBP) |
|---|---:|---:|---:|
| Ana Brightwater | 648 | 153 | 114,789.87 |
| Bram Oakley | 658 | 161 | 94,142.81 |
| Cleo Marsh | 645 | 169 | 114,086.40 |
| Dev Hollins | 608 | 142 | 119,335.21 |
| Esme Varga | 595 | 163 | 222,153.20 |
| **Total** | **3,154** | **788** | **664,507.49** |

The hash splits accounts evenly but not revenue: Esme Varga's share is high
mostly because of customer 14156 (GBP 113,371.16, first on the list).

The Summary sheet splits the same numbers by country (41 countries, 25 months,
1,025 SUMIFS cells). Revenue is by the country on the invoice; the call-list
columns use each account's main country:

| Country | Revenue, all months (GBP) | Accounts on call list | Overdue | Revenue at risk (GBP) |
|---|---:|---:|---:|---:|
| United Kingdom | 13,638,401.14 | 2,889 | 741 | 522,186.61 |
| EIRE | 567,785.75 | 3 | 2 | 116,945.88 |
| Netherlands | 545,777.98 | 12 | 6 | 382.58 |
| Germany | 375,024.33 | 63 | 4 | 1,435.62 |
| France | 292,779.69 | 51 | 6 | 4,236.41 |
| Australia | 166,528.50 | 8 | 1 | 0.00 |
| 35 other countries | 751,875.92 | 128 | 28 | 19,320.39 |
| **Total** | **16,338,173.31** | **3,154** | **788** | **664,507.49** |

The United Kingdom is 83.5% of revenue. Ireland (EIRE) has only 3 scored
accounts, but 2 of them are overdue and hold the second-largest revenue at risk.
Australia's one overdue account has no revenue in the last 12 months. 12
customers bought from more than one country; 7 customer-months are split
across two countries, which is why there are 7 more Data rows than before.

The Pivot sheet holds a native pivot table of the same revenue by country and
month. Its cache covers the whole Data range (`Data!A1:E25432`, 25,431 records,
five cache fields named after the Data headers) and is marked to refresh when
the file opens. The pivot shows 535 filled cells: the 41 x 25 grid less the
country-months with no sales, which a pivot leaves blank and the Summary shows
as 0. To check that the table is a working pivot and not just cells, the pivot
area of a copy was emptied and the copy opened in LibreOffice 26.8, which
rebuilt the table from the pivot definition and the Data sheet: all 535 cells and the grand total
matched DuckDB `GROUP BY` totals to the penny.

The Charts sheet, exported to PNG by LibreOffice 26.8 from the committed
workbook (`callbook chart-png --out docs/charts.png`):

![Charts sheet of artifacts/reorder-call-book.xlsx, rendered by LibreOffice](docs/charts.png)

The line plots `Summary!$C$47:$AA$47` (the "All countries" row, 25 months) and
the bars plot `Summary!$E$51:$E$91` (revenue at risk for the 41 countries).
In the copy LibreOffice recalculated, the values it stored for the 25 points
add up to GBP 16,338,173.31 and those for the 41 bars to GBP 664,507.49, the
SQL totals to the penny.
Revenue peaks in November both years (GBP 1,117,659.43 in 2010 and
GBP 1,119,458.82 in 2011) and is lowest in February 2011 (GBP 435,306.07).
The last point, December 2011 (GBP 342,584.12), covers only 1 to 9 December.
The bars show the same concentration as the table above: the United Kingdom and
EIRE hold GBP 639,132.49 of the GBP 664,507.49 at risk, and most countries'
bars are too short to see at this scale.

`callbook check` recalculates the committed workbook in LibreOffice 26.8 and
reads the Checks sheet: all 8 checks pass, including Data revenue, the
Summary grand total and the pivot grand total read with `GETPIVOTDATA`
(each GBP 16,338,173.31), and call-list 12-month revenue
(GBP 7,033,634.60) equal to the SQL totals to the penny, and 0 error values on
the call list. Separately, all 1,025 recalculated Summary revenue cells and all
41 call-list-by-country rows were compared with DuckDB `GROUP BY` totals on the
full data and matched to the penny.

`callbook bench --runs 5 --recalc` (Apple M3 Ultra, Python 3.12.14, DuckDB 2.0.1, openpyxl 3.1.5,
median of 5 runs):

| Stage | Extract (18,905 lines) | Full data (1,067,371 lines) |
|---|---:|---:|
| load CSV | 0.036 s | 0.235 s |
| clean (SQL) | 0.040 s | 0.281 s |
| cadence (SQL) | 0.016 s | 0.077 s |
| write .xlsx | 0.059 s | 1.998 s |
| **build total** | **0.151 s** | **2.590 s** (412,042 raw lines/s) |
| LibreOffice recalculation | 1.009 s | 1.713 s |

Writing the pivot cache records (a second copy of all 25,431 Data rows) about
doubles the time to write the full workbook, and its size goes from 0.93 MB
to 1.14 MB.

### Backtest at month-end cutoffs

`callbook backtest` (full data, 16 month-end cutoffs, threshold 2.0, at least
3 order days, 90-day window; 6.3 s wall clock on the machine above). For each
cutoff the raw lines dated after it are set aside and the cleaning and cadence
steps run again on the rest. Whether an account ordered in the window comes
from the data cleaned in full. "No order" counts scorable accounts only.

| Cutoff | Accounts | Scorable | Flagged | No order in next 90 days | Flagged and no order |
|---|---:|---:|---:|---:|---:|
| 2010-06-30 | 2,945 | 998 | 140 | 243 | 54 |
| 2010-07-31 | 3,133 | 1,131 | 178 | 248 | 70 |
| 2010-08-31 | 3,294 | 1,269 | 244 | 261 | 84 |
| 2010-09-30 | 3,531 | 1,432 | 268 | 372 | 106 |
| 2010-10-31 | 3,903 | 1,653 | 284 | 557 | 131 |
| 2010-11-30 | 4,229 | 1,893 | 286 | 878 | 172 |
| 2010-12-31 | 4,303 | 2,002 | 405 | 953 | 236 |
| 2011-01-31 | 4,376 | 2,073 | 600 | 986 | 330 |
| 2011-02-28 | 4,502 | 2,148 | 682 | 976 | 375 |
| 2011-03-31 | 4,680 | 2,221 | 720 | 1,017 | 423 |
| 2011-04-30 | 4,786 | 2,308 | 781 | 1,044 | 492 |
| 2011-05-31 | 4,899 | 2,407 | 806 | 1,162 | 525 |
| 2011-06-30 | 5,007 | 2,497 | 805 | 1,189 | 534 |
| 2011-07-31 | 5,108 | 2,592 | 862 | 1,134 | 532 |
| 2011-08-31 | 5,216 | 2,659 | 929 | 1,046 | 502 |
| 2011-09-30 | 5,404 | 2,771 | 864 | 1,242 | 533 |

The last cutoff's window would end on 2011-12-29 but the data ends on
2011-12-09, so only 70 of its 90 days are observed and its "no order" count
is an upper bound; the command marks it.

Cleaning once over the whole file and then cutting at each cutoff would have
leaked: a cancellation made after a cutoff takes back an order dated before
it. Measured on the full data over the 16 cutoffs (69,316 account rows), that
shortcut changes trailing 12-month revenue on 3,651 rows (GBP 309,379.54 in
total), the last order date or order-day count on 69, drops 14 accounts and
changes 6 flags. The tests guard against it: adding orders and cancellations
after a cutoff, or deleting every line of the extract after one, must leave
that cutoff's numbers and flags unchanged.

Not measured yet: whether the overdue-ratio rule finds non-returning accounts
better than the flat 90-day rule at the same list length. That comparison is
the next piece of work (`docs/ROADMAP.md`).

## How to run

Python 3.10 or newer.

```
pip install -e ".[dev]"

callbook build --source data/extract/online_retail_ii_extract.csv --out /tmp/book.xlsx   # offline, committed extract
callbook fetch            # download the full dataset (about 45 MB) to data/raw/
callbook build            # full data -> artifacts/reorder-call-book.xlsx
callbook check            # recalculate in LibreOffice and print the Checks sheet
callbook chart-png --out charts.png   # render the Charts sheet to PNG with LibreOffice
callbook backtest         # month-end cutoffs 2010-06-30 .. 2011-09-30, 90-day window
callbook bench --recalc   # time each stage
pytest                    # tests
```

Options for `build`: `--as-of YYYY-MM-DD`, `--threshold 2.0`, `--min-orders 3`.
Options for `backtest`: `--first` and `--last` (cutoff months), `--window 90`,
`--threshold`, `--min-orders`, and `--accounts-out FILE.csv` for one row per
account per cutoff.

The recalculation tests and `callbook check` need LibreOffice 24.8 or newer
(XLOOKUP support), as `soffice` on the PATH or in the `SOFFICE` environment
variable. Without it those tests are skipped locally; CI installs a pinned
LibreOffice and requires them. CI also builds a book from the committed
extract, renders its Charts sheet with `callbook chart-png` and uploads the PNG
as a build artifact.

## Limitations

- One retailer, 2009 to 2011, mostly wholesale giftware buyers. Rhythms in other
  businesses will differ.
- Cancellations are matched by customer and stock code only, most recent
  order first. The data does not say which invoice a cancellation reverses, so
  when a customer bought the same item several times the choice of order is an
  assumption. Revenue taken back uses the order line's price, not the
  cancellation's.
- 1,585 cancellations have no earlier kept line to net against (for example
  the order was placed before December 2009, when the data starts) and change
  nothing. Returns are not separated from cancellations in the source.
- The overdue ratio is noisy for accounts with very short usual gaps: an account
  that orders every 3 days is flagged after 6 quiet days.
- The call order (rank) is fixed when the book is built. Changing the threshold
  in Excel changes the flags and totals, not the row order.
- The backtest records flags and outcomes, but the rule has not yet been
  compared with the flat 90-day rule, so there is no claim that it beats it.
- The backtest's outcome uses the data cleaned in full, so an order later
  cancelled in full does not count as a return.
- "No order in a window" is not proof that a customer was lost.
- Country is what the invoice says. It is the billing country in a UK
  retailer's records, not a sales territory, and 12 customers have more than one.
- Account owners are synthetic. A real team would split accounts by territory,
  size or relationship; a hash split balances account counts, not revenue.
- Formulas are verified in LibreOffice. The workbook uses the `_xlfn.` prefix
  Excel expects for XLOOKUP, but behaviour in desktop Excel has not been
  confirmed by hand.
- The pivot table is verified by unzipping the file and by LibreOffice, which
  opens it, rebuilds it and keeps it as a pivot when saving. That desktop Excel
  opens it without a repair prompt and refreshes it (on open or with Refresh)
  has not been confirmed yet; nobody has checked it by hand.
- The charts are checked by unzipping the file (their series references) and
  by LibreOffice, which recalculates the Summary and stores the values each
  chart draws. How desktop Excel draws them has not been checked by hand.
- The bar chart lists all 41 countries in Summary order, not sorted by revenue
  at risk, and the United Kingdom's bar dwarfs the rest.
- The pivot's source is the fixed range `Data!A1:E25432`. Rows added below it
  are not picked up by a refresh unless the source range is changed.

## Licence

Code: MIT. Data: UCI Online Retail II, CC BY 4.0, Chen, D. (2012),
https://doi.org/10.24432/C5CG6D.
