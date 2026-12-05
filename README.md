# reorder-call-book

A Python package that turns real public order lines into an Excel call book for
a sales team: which accounts have gone quiet for longer than their own usual gap
between orders, ranked by the revenue at risk. The workbook is the product. Its
answers are live Excel formulas (SUMIFS, XLOOKUP, COUNTIF, EDATE) over named
ranges, plus a native pivot table of revenue by country and month and two
native charts drawn from those formulas, with a Checks sheet that reconciles it
to the SQL pipeline to the penny. A Backtest sheet shows, at 16 past
month-ends, how the rule compared with a flat 90-day rule, with a chart of
each rule's precision, and a Sensitivity sheet repeats the test at four
thresholds and three window lengths.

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
   following 90 days. Then compare the cadence rule with the flat 90-day rule
   on lists of the same length. `callbook build` runs this too and writes a
   Backtest sheet: the counts per cutoff as inputs, the rates as formulas, and
   a native line chart of precision by cutoff. `callbook backtest
   --sensitivity` repeats it at thresholds 1.5, 2, 2.5 and 3 and windows of
   60, 90 and 120 days, writes the grid to CSV, and `callbook build` puts the
   same grid on a Sensitivity sheet.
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
    BT -->|callbook build| BS[backtest_sheet.py<br/>rows per cutoff, rate formulas,<br/>precision line chart]
    BS --> WB
    BT -->|callbook backtest --sensitivity| SENS[sensitivity.py<br/>4 thresholds x 3 windows,<br/>pooled on the same cutoffs]
    SENS --> SCSV[artifacts/backtest-sensitivity.csv]
    SENS -->|callbook build| SS[sensitivity_sheet.py<br/>counts, rate formulas,<br/>SUMIFS grids]
    SS --> WB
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
| `backtest.py` | at each month-end cutoff, clean and score with no later lines; record flags and who ordered in the next window; compare the two rules at equal list length |
| `backtest_sheet.py` | write the Backtest sheet: one row per cutoff, a pooled row, and a line chart of precision whose series reference the sheet |
| `sensitivity.py` | run the backtest once per window, build the flagged list at each threshold, compare it with a same-length list of the longest-silent accounts, write the grid to CSV |
| `sensitivity_sheet.py` | write the Sensitivity sheet: one row per threshold and window, rates as formulas, three threshold-by-window grids read back with `SUMIFS` |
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
reads the Checks sheet: all 14 checks pass, including Data revenue, the
Summary grand total and the pivot grand total read with `GETPIVOTDATA`
(each GBP 16,338,173.31), and call-list 12-month revenue
(GBP 7,033,634.60) equal to the SQL totals to the penny, and 0 error values on
the call list. The six backtest checks are listed under "Backtest sheet in
the workbook" below. Separately, all 1,025 recalculated Summary revenue cells and all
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
3 order days, 90-day window; 6.0 s wall clock on the machine above, including the rule
comparison below). For each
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

### Cadence rule against the flat 90-day rule

The same command then compares the two rules at each cutoff. Both choose from
the scorable accounts only. The flat rule lists every account with 90 or more
days since its last order; the length of that list is N. The cadence rule
lists the N accounts with the highest overdue ratio (ties: longer silence,
then more trailing revenue, then lower customer ID), whatever the 2.0
threshold says. Giving both rules the same N matters: a longer list catches
more lost accounts just by being longer.

- **Precision**: share of the list with no order in the next 90 days.
- **Recall**: share of all scorable accounts with no order that are on the list.
- **Revenue captured**: trailing 12-month revenue of the listed accounts with
  no order, as a share of the trailing revenue of all scorable accounts with
  no order.
- **Base rate**: share of all scorable accounts with no order, the precision
  a list drawn at random would get.

Pooled figures add the counts and revenue of the 15 cutoffs with a full
window (the last one is left out) before dividing. An account quiet for
several months is counted at each of those cutoffs.

| Cutoff | N | On both lists | No order | Base rate | Precision, cadence | Precision, flat | Recall, cadence | Recall, flat | Revenue captured, cadence | Revenue captured, flat |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| 2010-06-30 | 77 | 46 | 243 | 24.3% | 36.4% | 49.4% | 11.5% | 15.6% | 21.3% | 20.7% |
| 2010-07-31 | 117 | 73 | 248 | 21.9% | 42.7% | 53.0% | 20.2% | 25.0% | 35.8% | 29.2% |
| 2010-08-31 | 177 | 107 | 261 | 20.6% | 40.1% | 40.7% | 27.2% | 27.6% | 39.0% | 33.4% |
| 2010-09-30 | 247 | 168 | 372 | 26.0% | 40.5% | 43.7% | 26.9% | 29.0% | 34.7% | 30.7% |
| 2010-10-31 | 251 | 170 | 557 | 33.7% | 48.2% | 51.8% | 21.7% | 23.3% | 27.7% | 23.8% |
| 2010-11-30 | 262 | 183 | 878 | 46.4% | 59.9% | 69.1% | 17.9% | 20.6% | 21.2% | 21.6% |
| 2010-12-31 | 380 | 225 | 953 | 47.6% | 57.9% | 68.2% | 23.1% | 27.2% | 31.8% | 25.6% |
| 2011-01-31 | 566 | 308 | 986 | 47.6% | 54.6% | 64.7% | 31.3% | 37.1% | 38.9% | 32.4% |
| 2011-02-28 | 877 | 602 | 976 | 45.4% | 52.6% | 61.1% | 47.2% | 54.9% | 52.0% | 45.1% |
| 2011-03-31 | 952 | 751 | 1,017 | 45.8% | 56.4% | 63.9% | 52.8% | 59.8% | 53.8% | 48.8% |
| 2011-04-30 | 977 | 787 | 1,044 | 45.2% | 59.0% | 65.6% | 55.2% | 61.4% | 55.3% | 50.5% |
| 2011-05-31 | 991 | 808 | 1,162 | 48.3% | 62.0% | 68.9% | 52.8% | 58.8% | 48.1% | 46.2% |
| 2011-06-30 | 1,026 | 823 | 1,189 | 47.6% | 61.4% | 69.2% | 53.0% | 59.7% | 48.3% | 50.0% |
| 2011-07-31 | 1,044 | 832 | 1,134 | 43.8% | 57.6% | 64.7% | 53.0% | 59.5% | 47.7% | 46.9% |
| 2011-08-31 | 1,172 | 943 | 1,046 | 39.3% | 50.6% | 56.1% | 56.7% | 62.8% | 50.9% | 49.7% |
| 2011-09-30 (window past the data) | 1,160 | 950 | 1,242 | 44.8% | 56.8% | 63.4% | 53.1% | 59.2% | 42.0% | 40.5% |
| **Pooled, 15 full windows** | **9,116** | **6,826** | **12,066** | **41.2%** | **55.6%** | **62.8%** | **42.0%** | **47.5%** | **41.8%** | **38.4%** |

**The flat 90-day rule wins on finding accounts that do not come back.** Its
precision is higher at all 15 full-window cutoffs, and pooled it is 62.8%
against 55.6% (5,726 against 5,068 of 9,116 listed). With equal list lengths
and the same pool, recall moves with precision: 47.5% against 42.0%. Both
beat a random list (41.2%).

**The cadence rule captures slightly more revenue.** Its non-returning
accounts hold more trailing revenue at 13 of the 15 cutoffs; pooled, GBP
7,460,764.13 against GBP 6,848,830.11, 41.8% against 38.4% of the GBP
17,848,222.72 held by all non-returning accounts (summed over cutoffs).

The two lists share 6,826 of the 9,116 account-cutoffs. They differ on 2,290
on each side:

| | Accounts | No order in 90 days | Share | Trailing revenue of those with no order (GBP) |
|---|---:|---:|---:|---:|
| Only on the cadence list | 2,290 | 712 | 31.1% | 1,914,225.17 |
| Only on the flat list | 2,290 | 1,370 | 59.8% | 1,302,291.15 |

The accounts only the cadence rule lists are frequent buyers who are late by
their own standard but not yet 90 days quiet. Most of them (68.9%) order again
within 90 days, but those that do not are bigger accounts. So on this data the
ratio is not a better way to find who is gone; it is a way to reach larger
accounts earlier at the cost of more calls to accounts that would have ordered
anyway. Whether those earlier calls change anything cannot be measured from
order history. (The shared and only-on-one-list counts come from the
`shared` score that `compare_rules` returns; the command prints the
"On both lists" column.)

### Backtest sheet in the workbook

`callbook build` (full data; one run took 30.11 s on the machine above,
against 2.59 s in the benchmark, which runs neither the backtest nor the
sensitivity grid) writes the same comparison into the workbook so the sales team can see it
where they work. The Backtest sheet has one row per cutoff. Python writes
only the counts (scorable accounts, accounts with no order in the window and
their trailing revenue, list length N, how many are on both lists, and each
list's accounts with no order and their revenue). Base rate, precision,
recall and revenue captured for both rules are formulas over those counts,
such as `=IF(G6>0,I6/G6,"")`. A pooled row adds the 15 full-window rows with
`SUMIFS(...,BtFull,"yes")` and divides.

Six Checks rows recompute the pooled rates a second way, for example
`=SUMPRODUCT(--(BtFull="yes"),BtCadenceHits)/SUMPRODUCT(--(BtFull="yes"),BtListed)`,
and compare them with the Python backtest to 6 decimal places. After
LibreOffice 26.8 recalculated the committed workbook, all six pass:

| Pooled over 15 full windows | Cadence rule | Flat 90-day rule |
|---|---:|---:|
| Precision | 55.6% (5,068 / 9,116) | 62.8% (5,726 / 9,116) |
| Recall | 42.0% | 47.5% |
| Revenue captured | 41.8% | 38.4% |

These are the figures in the table above, now read from recalculated cells.
The chart below the table is a native Excel line chart. Its three series
point at the sheet's formula cells: `Backtest!$N$6:$N$21` (cadence
precision), `Backtest!$O$6:$O$21` (flat precision) and `Backtest!$M$6:$M$21`
(base rate), with the cutoffs in `Backtest!$A$6:$A$21` as categories.

![Backtest sheet of artifacts/reorder-call-book.xlsx, rendered by LibreOffice](docs/backtest.png)

*`callbook chart-png --sheet Backtest --out docs/backtest.png`, from the
committed workbook.*

The flat line sits above the cadence line at every cutoff; both sit above the
base rate. The last point (2011-09-30) is drawn but its window runs past the
data, which its row marks "no"; the pooled row leaves it out.

### Sensitivity to the threshold and the window

A result that holds only at one setting is not a finding. `callbook backtest
--sensitivity` (full data, 20.8 s wall clock on the machine above) runs the
backtest once for each window length (60, 90 and 120 days) and, from the same
scores, builds the flagged list at each threshold (1.5, 2.0, 2.5 and 3.0).
The threshold only decides who is flagged, not the scores or the outcomes, so
one backtest per window covers every threshold; a test checks that the
flagged counts equal those of `run_backtest` run at each threshold. The grid
goes to `artifacts/backtest-sensitivity.csv` (12 rows), and `callbook build`
writes it to the Sensitivity sheet.

Two choices keep the 12 cells comparable:

- **The same cutoffs in every cell.** The counts are pooled over the 14
  month-ends from 2010-06-30 to 2011-07-31, the ones whose 120-day window ends
  before the data does (2011-12-09). That is one cutoff fewer than the 15 on
  the Backtest sheet, so the 2.0 / 90-day row does not repeat the figures
  above.
- **The same list length.** A lower threshold gives a longer list, and a
  longer list catches more lost accounts just by being longer. So each flagged
  list is compared with a list of the same length chosen by days since the
  last order alone (the longest-silent accounts), which is the flat rule's
  idea at a matching length. At threshold 2.0 that length is set by the
  threshold, not by the 90-day rule as on the Backtest sheet.

Flagged and no-order counts are account-cutoffs summed over the 14 cutoffs
(26,624 scorable account-cutoffs in all); hit counts in brackets.

| Threshold | Window (days) | Flagged (per cutoff) | Base rate | Precision, flagged | Precision, longest-silent | Recall, flagged | Revenue captured, flagged | Revenue captured, longest-silent |
|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| 1.5 | 60 | 9,233 (659.5) | 51.4% | 62.2% (5,742) | 69.7% (6,434) | 42.0% | 41.2% | 38.0% |
| 1.5 | 90 | 9,233 (659.5) | 41.4% | 53.6% (4,946) | 60.6% (5,598) | 44.9% | 46.0% | 43.4% |
| 1.5 | 120 | 9,233 (659.5) | 34.4% | 47.0% (4,344) | 53.5% (4,937) | 47.4% | 50.3% | 47.6% |
| 2.0 | 60 | 7,061 (504.4) | 51.4% | 65.8% (4,646) | 72.7% (5,133) | 34.0% | 34.0% | 28.5% |
| 2.0 | 90 | 7,061 (504.4) | 41.4% | 57.6% (4,064) | 64.5% (4,552) | 36.9% | 38.9% | 33.4% |
| 2.0 | 120 | 7,061 (504.4) | 34.4% | 51.4% (3,628) | 57.3% (4,047) | 39.6% | 43.4% | 37.0% |
| 2.5 | 60 | 5,565 (397.5) | 51.4% | 69.0% (3,842) | 75.0% (4,175) | 28.1% | 28.2% | 22.2% |
| 2.5 | 90 | 5,565 (397.5) | 41.4% | 61.3% (3,409) | 67.2% (3,741) | 30.9% | 33.3% | 26.3% |
| 2.5 | 120 | 5,565 (397.5) | 34.4% | 54.9% (3,056) | 60.3% (3,355) | 33.4% | 37.5% | 29.4% |
| 3.0 | 60 | 4,524 (323.1) | 51.4% | 71.7% (3,243) | 77.4% (3,502) | 23.7% | 24.2% | 18.1% |
| 3.0 | 90 | 4,524 (323.1) | 41.4% | 64.1% (2,902) | 69.8% (3,160) | 26.3% | 28.8% | 21.6% |
| 3.0 | 120 | 4,524 (323.1) | 34.4% | 58.1% (2,627) | 63.0% (2,848) | 28.7% | 32.9% | 24.3% |

**The backtest's finding holds in all 12 cells.** The longest-silent list
is more precise than the flagged list of the same length in every cell, by
4.9 percentage points (threshold 3.0, 120 days) to 7.5 points (1.5, 60
days). The flagged list captures more of the non-returning accounts' trailing
revenue in every cell, by 2.6 points (1.5, 90 days) to 8.6 points (3.0, 120
days). No setting in this grid makes the ratio rule the better way to find
who does not come back; its advantage is revenue, and it is largest at the
higher thresholds.

**The list gets shorter as the threshold rises**, at every window: from
659.5 accounts per cutoff at 1.5 to 323.1 at 3.0. Precision rises and recall
falls with it, as for any shorter list of more overdue accounts. The tests
check this on a synthetic case worked by hand and on the real extract.

**The window moves the base rate most.** 51.4% of scorable account-cutoffs
placed no order in the next 60 days, 41.4% in 90 and 34.4% in 120, and every
precision figure falls with it. A precision is only meaningful next to the
base rate of the same window: the flagged list's precision divided by the
base rate runs from 1.21 (1.5, 60 days) to 1.69 (3.0, 120 days).

The Sensitivity sheet has one row per threshold and window. Python writes
only the pooled counts; the rates are formulas such as
`=IF(G10>0,H10/G10,"")`. Under the table, three small grids (threshold
down, window across) read the table back with two-condition `SUMIFS`, for
example
`=IF(SUMIFS(SensFlagged,SensThreshold,$A23,SensWindow,C$21)>0,(SUMIFS(SensFlaggedHits,SensThreshold,$A23,SensWindow,C$21))/SUMIFS(SensFlagged,SensThreshold,$A23,SensWindow,C$21),"")`:
precision of the flagged list, its gap to the longest-silent list, and the
gap in revenue captured. A test recalculates the sheet in LibreOffice and
compares every rate and grid cell with the Python grid; another checks the
committed workbook's counts against the committed CSV.

![Sensitivity sheet of artifacts/reorder-call-book.xlsx, rendered by LibreOffice](docs/sensitivity.png)

*`callbook chart-png --sheet Sensitivity --out docs/sensitivity.png`, from the
committed workbook.*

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
callbook backtest --sensitivity   # thresholds 1.5-3 x windows 60/90/120 -> artifacts/backtest-sensitivity.csv
callbook bench --recalc   # time each stage
pytest                    # tests
```

Options for `build`: `--as-of YYYY-MM-DD`, `--threshold 2.0`, `--min-orders 3`,
`--window 90` and `--flat-days 90` (for the Backtest sheet), `--no-backtest`
(leave the Backtest and Sensitivity sheets out), `--no-sensitivity` (leave
only the Sensitivity sheet out). With `--as-of`, the Backtest sheet's cutoffs
stop at the last month-end on or before that date.
Options for `backtest`: `--first` and `--last` (cutoff months), `--window 90`,
`--threshold`, `--min-orders`, `--flat-days 90` (the flat rule it is compared
with), and `--accounts-out FILE.csv` for one row per account per cutoff.
With `--sensitivity`: `--thresholds 1.5,2,2.5,3`, `--windows 60,90,120` and
`--sensitivity-out FILE.csv` (default `artifacts/backtest-sensitivity.csv`).

The recalculation tests and `callbook check` need LibreOffice 24.8 or newer
(XLOOKUP support), as `soffice` on the PATH or in the `SOFFICE` environment
variable. Without it those tests are skipped locally; CI installs a pinned
LibreOffice and requires them. CI also builds a book from the committed
extract, renders its Charts, Backtest and Sensitivity sheets with
`callbook chart-png`, uploads the PNGs as a build artifact, and runs the
sensitivity grid on the extract.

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
- In the backtest the flat 90-day rule finds non-returning accounts more
  precisely than the cadence rule at the same list length; the cadence rule
  only captures more of their revenue. The sensitivity grid finds the same at
  thresholds 1.5 to 3.0 and windows of 60 to 120 days, but on one data set
  and 14 cutoffs.
- The sensitivity grid compares the flagged list with the longest-silent list
  of the same length, not with the fixed 90-day rule, and pools over 14
  cutoffs where the Backtest sheet uses 15. Thresholds and windows outside
  the grid are not tested.
- The comparison ranks the cadence list by ratio alone. The call book itself
  ranks flagged accounts by revenue at risk, a different list that the
  backtest does not score.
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
- The Backtest sheet's numbers are fixed when the book is built. Its rates are
  formulas over the counts, but changing the threshold or the as-of date in
  Excel does not rerun the backtest. With `build --as-of`, the backtest's "no
  order" outcomes still read every line in the source, including lines after
  the as-of date.
- How desktop Excel draws the Backtest chart has not been checked by hand;
  LibreOffice draws it as shown above.
- The bar chart lists all 41 countries in Summary order, not sorted by revenue
  at risk, and the United Kingdom's bar dwarfs the rest.
- The pivot's source is the fixed range `Data!A1:E25432`. Rows added below it
  are not picked up by a refresh unless the source range is changed.

## Licence

Code: MIT. Data: UCI Online Retail II, CC BY 4.0, Chen, D. (2012),
https://doi.org/10.24432/C5CG6D.
