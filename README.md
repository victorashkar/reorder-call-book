# reorder-call-book

[![CI](https://github.com/victorashkar/reorder-call-book/actions/workflows/ci.yml/badge.svg?branch=main)](https://github.com/victorashkar/reorder-call-book/actions/workflows/ci.yml?query=branch%3Amain)

A Python package that turns real public order lines into an Excel call book for
a sales team: which accounts have gone quiet for longer than their own usual gap
between orders, ranked by the revenue at risk. The workbook is the product. Its
answers are live Excel formulas (SUMIFS, XLOOKUP, COUNTIF, EDATE) over named
ranges, plus a native pivot table of revenue by country and month and two
native charts drawn from those formulas, with a Checks sheet that reconciles it
to the SQL pipeline to the penny. A Backtest sheet shows, at 16 past
month-ends, how the rule compared with a flat 90-day rule, with a chart of
each rule's precision, and a Sensitivity sheet repeats the test at four
thresholds and three window lengths. The usual gap has a floor of 14 days,
chosen from a backtest of seven floors, so an account that orders every few
days is not flagged after a few quiet days.

The data is the public UCI Online Retail II dataset (one UK online retailer,
2009 to 2011, CC BY 4.0). It is not any employer's data or work. Small test
fixtures built in code are synthetic and say so.

![The preview page site/index.html opened from disk in headless Chromium: download button, threshold note and the first rows of the Call List](docs/preview.png)

*`site/index.html`, the preview page made from the committed workbook, opened
from disk in headless Chromium by `scripts/capture_preview.py` (Playwright).*

![The same page clicked through: Call List, overdue accounts only, Summary, Backtest, Checks](docs/preview.gif)

*Six frames, 1.6 s each: the page as opened, the Call List link, the "Overdue
accounts only" switch (50 of 775 rows shown), then the Summary, Backtest and
Checks links.*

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
   since the last order, overdue ratio and revenue in the trailing 12 months.
   The ratio is days since last / MAX(median gap, minimum usual gap); the
   minimum is 14 days by default and is a yellow cell on the Assumptions
   sheet, so an account that orders every 3 days is not overdue after 6 quiet
   days. Accounts with fewer than 3 order days are not scored.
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
   same grid on a Sensitivity sheet. `callbook backtest --floors` scores the
   same backtest at usual gap floors of 0 to 28 days; the 14-day default
   comes from it.
8. **Check** by recalculating the workbook in headless LibreOffice and comparing
   its formula results with SQL and plain Python.

9. **Preview** the recalculated Call List, Summary, Backtest and Checks as a
   static web page, `site/index.html`, for readers without Excel.

`docs/HOW_IT_WORKS.md` explains the rule and works one real account by hand.
[`docs/WORKED_EXAMPLE.md`](docs/WORKED_EXAMPLE.md) follows 21 synthetic order
lines for five customers from cleaning to the ranked call list, with every
step's arithmetic written out so it can be checked with a calendar and a
calculator; a test checks the page's tables against the code.

## Architecture

Each box names the module that does the step. Arrows labelled with a command
are started by that `callbook` subcommand; unlabelled arrows run inside
`callbook build`.

```mermaid
flowchart TD
    UCI[(UCI Online Retail II zip)] -->|callbook fetch| RAW[fetch.py<br/>data/raw CSV + manifest<br/>not committed]
    RAW -->|callbook extract| EXT[extract.py<br/>data/extract CSV<br/>committed, 18,905 lines]
    RAW --> LOAD
    EXT --> LOAD[sqlrun.py<br/>load raw_lines as text]

    subgraph CLEAN [clean.py + sql/clean.sql]
        RULES[step 1: one rule reason per line<br/>overlap, no customer, non-product,<br/>non-positive, duplicate]
        NET[step 2: cancellations netting<br/>take units back from the same customer's<br/>earlier lines of the item, newest first]
        RULES --> NET
    end
    LOAD --> RULES
    NET --> CL[clean_lines<br/>kept + every reason = raw count]
    CL --> CAD[cadence.py + sql/cadence.sql<br/>order days, median gap with 14-day floor,<br/>overdue ratio, 12-month revenue]
    CAD --> PIPE[pipeline.py<br/>call order, expected totals]

    LOAD --> BT[backtest.py<br/>16 month-end cutoffs: clean + cadence<br/>on lines up to each cutoff only]
    BT --> PIPE
    BT -->|callbook backtest --sensitivity| SENS[sensitivity.py<br/>4 thresholds x 3 windows]
    SENS --> PIPE
    SENS --> SCSV[artifacts/backtest-sensitivity.csv]
    BT -->|callbook backtest --floors| GF[gapfloor.py<br/>7 floors on the usual gap]
    GF --> GCSV[artifacts/backtest-gap-floor.csv]

    subgraph BOOK [artifacts/reorder-call-book.xlsx]
        WB[workbook.py<br/>Notes, Assumptions, Data;<br/>puts the sheets in tab order]
        BI[bookinputs.py<br/>BookInputs: Data rows,<br/>accounts, expected totals] --> WB
        CLS[call_list_sheet.py<br/>Call List: ratio and flag formulas]
        LS[lookup_sheet.py<br/>Account Lookup: XLOOKUP + history]
        SUM[summary_sheet.py<br/>Summary SUMIFS + Pivot sheet]
        CS[checks_sheet.py<br/>Checks: PASS or FAIL against SQL]
        CLS --> WB
        LS --> WB
        SUM --> WB
        CS --> WB
        OWN[owners.py<br/>synthetic owner per account] --> CLS
        PV[pivot.py<br/>Pivot sheet: cache + table parts] --> SUM
        CH[charts.py<br/>Charts sheet: line + bar<br/>over Summary cells]
        BS[backtest_sheet.py<br/>Backtest sheet + precision chart]
        SS[sensitivity_sheet.py<br/>Sensitivity sheet]
        STY[sheetstyle.py<br/>title, header row, colours,<br/>named-range helper] -.-> WB
    end
    PIPE --> WB
    PIPE --> CH
    PIPE --> BS
    PIPE --> SS

    BOOK -->|callbook excel-check| XC[xlsxcheck.py<br/>package rules desktop Excel enforces]
    BOOK -->|callbook check| RC[recalc.py<br/>LibreOffice headless recalculation]
    RC --> TESTS[pytest: compare with SQL and Python]
    RC -->|callbook preview| SITE[preview.py<br/>site/data.json + site/index.html]
    PIPE -.->|callbook bench| BEN[bench.py<br/>times each stage,<br/>artifacts/bench.json]
```

| Module | One job |
|---|---|
| `fetch.py` | download, checksum, flatten the source workbook to CSV |
| `extract.py` | cut the hash-sampled extract committed for offline tests |
| `sqlrun.py` | open DuckDB, load the raw CSV as text, run packaged `.sql` files |
| `clean.py` + `sql/clean.sql` | give every line one rule reason or keep it, then net cancellations against the same customer's earlier lines of the item, newest first; report counts that reconcile |
| `cadence.py` + `sql/cadence.sql` | per-account rhythm as of a cutoff, no later orders used; the ratio divides by MAX(median gap, floor) |
| `pipeline.py` | run the steps and gather the workbook inputs |
| `owners.py` | assign each account a synthetic owner by a hash of its customer ID |
| `bookinputs.py` | hold what the workbook writer is given: the Data rows, the scored accounts in call order, the SQL totals to check, the backtest and sensitivity results |
| `workbook.py` | write the Notes, Assumptions (with its input checks) and Data sheets, call the other sheet modules in tab order, save the file |
| `call_list_sheet.py` | write the Call List: account facts as values, days since last order, overdue ratio, flag and revenue as formulas, the owner filter |
| `lookup_sheet.py` | write Account Lookup: XLOOKUP of the typed customer ID on the call list, and its 12-month history as SUMIFS over Data |
| `summary_sheet.py` | write the SUMIFS Summary by country and month, and the Pivot sheet that holds the native pivot table |
| `checks_sheet.py` | write the Checks sheet: each workbook total beside the SQL or Python figure, PASS or FAIL |
| `sheetstyle.py` | hold the look every sheet shares: title, blue header row, yellow input and red flag colours, number formats, and the helper that adds a named range |
| `pivot.py` | write the pivot cache definition, cache records and pivot table definition over the Data range |
| `charts.py` | write the Charts sheet: a line chart and a bar chart whose series reference Summary ranges |
| `recalc.py` | recalculate a workbook with LibreOffice headless; render one sheet to PNG |
| `backtest.py` | at each month-end cutoff, clean and score with no later lines; record flags and who ordered in the next window; compare the two rules at equal list length |
| `backtest_sheet.py` | write the Backtest sheet: one row per cutoff, a pooled row, and a line chart of precision whose series reference the sheet |
| `sensitivity.py` | run the backtest once per window, build the flagged list at each threshold, compare it with a same-length list of the longest-silent accounts, write the grid to CSV |
| `sensitivity_sheet.py` | write the Sensitivity sheet: one row per threshold and window, rates as formulas, three threshold-by-window grids read back with `SUMIFS` |
| `gapfloor.py` | run the backtest once and rescore it at each floor on the usual gap; write the sweep to CSV |
| `preview.py` | read four sheets of the recalculated workbook into `site/data.json` and write `site/index.html`, which embeds the same JSON and links the workbook |
| `xlsxcheck.py` | read the XML inside the .xlsx and check it against rules desktop Excel enforces: content types, links between parts, names, `_xlfn.` prefixes, pivot cache links and counts |
| `bench.py` | time each build stage (backtest, sensitivity grid and pivot included), write `artifacts/bench.json`, render the README benchmark table from it |
| `__init__.py` | package docstring and `__version__` |
| `cli.py` | `callbook fetch / extract / build / check / excel-check / chart-png / preview / backtest / bench` |

## Results

All numbers below were produced by this code on 2026-12-04 from the full file
(zip SHA-256 `572e3627...7bfb`, see `docs/DATA.md`). On 2026-12-05 the
benchmark was rerun with the backtest and the pivot timed
(`artifacts/bench.json`) and `callbook backtest` was run again on the full
data; its 33 printed rows (16 cutoffs, 16 comparisons and the pooled row)
equal the two backtest tables below.

For the 1.0.0 release (2026-12-05) everything was run again with version
1.0.0 on the same file: `callbook build`, `check` (14 of 14 PASS),
`excel-check` (7 of 7 PASS), `backtest` (the same 33 rows),
`backtest --sensitivity` and `backtest --floors` (both CSVs byte for byte the
same as before), `preview` (only the workbook hash in `site/data.json`
changed) and `bench`. Only the version in the build record and the benchmark
times changed; the times below are from that run.

`callbook build` (full data, threshold 2.0, at least 3 order days, usual gap
floor 14 days):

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
2011-12-09, 775 of them are at or above twice their usual gap (or twice 14
days, if their gap is shorter), with GBP 480,186.03 of trailing 12-month
revenue between them. Customer 12346, second on the list when revenue was
gross (GBP 77,183.60 from one order of 74,215 units cancelled 16 minutes
later), is no longer scored: without that order it has 2 order days.

The floor is what moved these numbers from 788 accounts and GBP 664,507.49
(setting MinGap to 0 in a recalculated copy gives those again). 165 scored
accounts have a usual gap under 14 days. 13 of them were flagged without the
floor and are not with it; none was added. All 13 had been quiet for 26 days
or less, and they held GBP 184,321.46 of trailing revenue. The largest is
customer 14156 (EIRE), first on the list without the floor: a usual gap of 4
days and 9 days since its last order gave a ratio of 2.25 on GBP 113,371.16.
With the floor it is 9 / 14 = 0.64. A short-cycle account that is really
quiet stays flagged: customer 16029, now first, has a usual gap of 8 days and
38 days of silence, 38 / 14 = 2.71.

Synthetic owners on the same call list (the five names are made up; the split
comes from a hash, not from any territory in the data):

| Owner (synthetic) | Accounts | Overdue | Revenue at risk (GBP) |
|---|---:|---:|---:|
| Ana Brightwater | 648 | 152 | 113,817.76 |
| Bram Oakley | 658 | 159 | 92,763.38 |
| Cleo Marsh | 645 | 164 | 82,137.51 |
| Dev Hollins | 608 | 140 | 86,285.33 |
| Esme Varga | 595 | 160 | 105,182.05 |
| **Total** | **3,154** | **775** | **480,186.03** |

The hash splits accounts evenly but not revenue: Ana Brightwater's share is
the largest mostly because of customer 16029 (GBP 47,347.41, first on the
list).

The Summary sheet splits the same numbers by country (41 countries, 25 months,
1,025 SUMIFS cells). Revenue is by the country on the invoice; the call-list
columns use each account's main country:

| Country | Revenue, all months (GBP) | Accounts on call list | Overdue | Revenue at risk (GBP) |
|---|---:|---:|---:|---:|
| United Kingdom | 13,638,401.14 | 2,889 | 729 | 451,236.31 |
| EIRE | 567,785.75 | 3 | 1 | 3,574.72 |
| Netherlands | 545,777.98 | 12 | 6 | 382.58 |
| Germany | 375,024.33 | 63 | 4 | 1,435.62 |
| France | 292,779.69 | 51 | 6 | 4,236.41 |
| Australia | 166,528.50 | 8 | 1 | 0.00 |
| 35 other countries | 751,875.92 | 128 | 28 | 19,320.39 |
| **Total** | **16,338,173.31** | **3,154** | **775** | **480,186.03** |

The United Kingdom is 83.5% of revenue and 94.0% of the revenue at risk.
Ireland (EIRE) has only 3 scored accounts; without the floor 2 were overdue
and held the second-largest revenue at risk (GBP 116,945.88), but most of it
was customer 14156, which the floor takes off the list.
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
add up to GBP 16,338,173.31 and those for the 41 bars to GBP 480,186.03, the
SQL totals to the penny.
Revenue peaks in November both years (GBP 1,117,659.43 in 2010 and
GBP 1,119,458.82 in 2011) and is lowest in February 2011 (GBP 435,306.07).
The last point, December 2011 (GBP 342,584.12), covers only 1 to 9 December.
The bars show the same concentration as the table above: the United Kingdom
holds GBP 451,236.31 of the GBP 480,186.03 at risk, and most countries' bars
are too short to see at this scale.

`callbook check` recalculates the committed workbook in LibreOffice 26.8 and
reads the Checks sheet: all 14 checks pass, including Data revenue, the
Summary grand total and the pivot grand total read with `GETPIVOTDATA`
(each GBP 16,338,173.31), and call-list 12-month revenue
(GBP 7,033,634.60) equal to the SQL totals to the penny, and 0 error values on
the call list. The six backtest checks are listed under "Backtest sheet in
the workbook" below. Separately, all 1,025 recalculated Summary revenue cells and all
41 call-list-by-country rows were compared with DuckDB `GROUP BY` totals on the
full data and matched to the penny.

Account Lookup shows the chosen account's last 12 months under its call-list
row: 12 month rows from `EDATE(WindowStart,0)` to `EDATE(WindowStart,11)`
(January to December 2011 as of 2011-12-09), each with `SUMIFS` order days and
revenue over the Data sheet, and a total. Rank and synthetic owner come from the
Call List by `XLOOKUP`. In recalculated copies of the committed workbook, two
real accounts were compared month by month with a DuckDB query that counts
distinct order dates and sums revenue straight from the clean lines; all 24
rows matched:

| Customer | Rank | Owner (synthetic) | Order days, 12 months | Revenue, 12 months (GBP) | Busiest month |
|---|---:|---|---:|---:|---|
| 16029 | 1 | Ana Brightwater | 34 | 47,347.41 | Oct 2011, 5 days, 13,290.24 |
| 14911 | 2,921 | Bram Oakley | 119 | 122,444.28 | Nov 2011, 20 days, 21,808.25 |

Customer 16029's December row is 0: its last order was on 1 November 2011,
38 days before the as-of date. Each 12-month total equals the account's
"Revenue last 12 months" on the Call List. Customer ID 99999, which is not in
the data, shows "not on call list" for status, rank, country and owner, and 0
in all 12 months.

The yellow input cells have data validation. The overdue threshold accepts
1 to 10. The as-of date accepts 2011-12-09 (where the data stops) to
2012-11-30, the last date whose 12-month window still reaches December 2011.
The Account Lookup ID is a drop-down of the 3,154 call-list IDs and warns,
without refusing, on any other ID. Conditional formatting shades the 775
OVERDUE rows of the Call List (rows 5 to 779 as built) and shows any FAIL on
Checks in red. The tests read these rules back from the file, and again from the
copy LibreOffice saves.

### Preview page

`site/index.html` shows the committed workbook to anyone without Excel. `callbook
preview` recalculates the workbook in LibreOffice, reads the Call List (all
3,154 rows), the Summary (both blocks), the Backtest (16 cutoffs and the
pooled row) and the Checks (14 rows and "All checks") from the recalculated
copy, and writes them to `site/data.json` (322 KB). The page carries the same
JSON inline and draws the tables with plain JavaScript, so it opens from disk
(file://) with no server and nothing loaded from the network; browsers block
`fetch()` of a local file, which is why the data is not read from
`data.json` at run time. The Call List starts at 50 rows, with a switch for
overdue accounts only. A note gives the settings the flags were calculated
with (threshold 2, usual gap floor 14 days, as of 2011-12-09) and says the
page does not recalculate. A button downloads the workbook through the
relative link `../artifacts/reorder-call-book.xlsx`. The JSON records the
workbook's SHA-256, so a test can tell when the page is older than the
workbook.

Tests compare every exported row with the cells read back from the
recalculated copy and the call list with the SQL scores (extract), check the
committed `data.json` against a fresh recalculation of the committed workbook,
and open the committed page from a file:// URL in headless Chrome: it draws
"3,154 scored accounts; 775 OVERDUE; revenue at risk GBP 480,186.03", 50 call
list rows, 43 Summary rows per block (header, 41 countries, total), 18
Backtest rows and 15 Checks rows with "All checks: PASS". `callbook preview`
on the full workbook took 12.4 s on the machine below, most of it the
LibreOffice recalculation.

The screenshot and GIF at the top of this README are of this page.
`scripts/capture_preview.py` opens `site/index.html` from disk in headless
Chromium (Playwright, viewport 1200 x 760), saves `docs/preview.png`, then
clicks Call List, "Overdue accounts only", Summary, Backtest and Checks and
saves one frame per step to `docs/preview.gif`. In the same run it writes
`docs/preview-capture.json`: the SHA-256 of `site/data.json` and of the
workbook, the image sizes, and the text the browser showed in each frame. A
test compares those hashes with the current files, so the images fail the
tests as soon as the page or the workbook is rebuilt without capturing them
again. Other tests read the PNG and GIF headers (1200 x 760, six frames of
1.6 s) and check the frame text against `data.json`: "3,154 scored accounts;
775 OVERDUE; revenue at risk GBP 480,186.03" in every frame, "showing 50 of
775 rows" after the overdue switch, and "All checks: PASS". The capture took
5.2 s on the machine below; the PNG is 198 KB and the GIF 636 KB.

### Benchmark

`callbook bench --runs 5 --recalc --json artifacts/bench.json` times every step
`callbook build` runs, in the same order and with the same functions: loading
and cleaning the lines, scoring the accounts, the backtest with the rule
comparison, the sensitivity grid, and the workbook write split into the pivot
table and everything else. The pivot time covers building its sheet, cache and
records in memory and writing those three parts into the .xlsx; the other
sheets and the rest of the file make up "write the other sheets". The
recalculation is timed separately because `callbook build` does not run it.
The block below is not typed by hand: `callbook bench --from-json
artifacts/bench.json --readme README.md` renders it from the JSON, and a test
fails if the two differ.

<!-- bench.json table: start (callbook bench --readme README.md) -->
`callbook bench --runs 5 --recalc` on 2026-12-05 (Apple M3 Ultra, Python 3.12.14, DuckDB 2.0.1, openpyxl 3.1.5, LibreOffice 26.8.3.1; median of 5 runs; from `artifacts/bench.json`):

| Stage | Extract (18,905 lines) | Full data (1,067,371 lines) |
|---|---:|---:|
| load CSV | 0.034 s | 0.248 s |
| clean (SQL) | 0.035 s | 0.289 s |
| cadence (SQL) | 0.015 s | 0.079 s |
| backtest and rule comparison | 0.729 s | 5.594 s |
| sensitivity grid | 1.963 s | 15.294 s |
| write pivot table (cache, records, table) | 0.017 s | 0.987 s |
| write the other sheets and save .xlsx | 0.045 s | 1.051 s |
| **build total** | **2.839 s** (6,659 raw lines/s) | **23.542 s** (45,339 raw lines/s) |
| LibreOffice recalculation | 1.204 s | 2.365 s |

Extract (18,905 lines): the backtest (16 cutoffs) and the sensitivity grid (12 settings over 14 cutoffs) take 2.692 s of the 2.839 s (94.8%). Writing the pivot table, whose cache records repeat all 606 Data rows, takes 0.017 s of the 0.062 s spent writing the workbook (27.9%); the file is 0.06 MB. Pooled over the 15 full windows, the timed backtest listed 269 account-cutoffs per rule; 173 on the cadence list and 183 on the flat list placed no order in the window (64.3% against 68.0%).

Full data (1,067,371 lines): the backtest (16 cutoffs) and the sensitivity grid (12 settings over 14 cutoffs) take 20.888 s of the 23.542 s (88.7%). Writing the pivot table, whose cache records repeat all 25,431 Data rows, takes 0.987 s of the 2.038 s spent writing the workbook (48.4%); the file is 1.15 MB. Pooled over the 15 full windows, the timed backtest listed 9,116 account-cutoffs per rule; 5,136 on the cadence list and 5,726 on the flat list placed no order in the window (56.3% against 62.8%).
<!-- bench.json table: end -->

### Backtest at month-end cutoffs

`callbook backtest` (full data, 16 month-end cutoffs, threshold 2.0, at least
3 order days, usual gap floor 14 days, 90-day window; the backtest and rule comparison
stage of the benchmark above). For each
cutoff the raw lines dated after it are set aside and the cleaning and cadence
steps run again on the rest. Whether an account ordered in the window comes
from the data cleaned in full. "No order" counts scorable accounts only.

| Cutoff | Accounts | Scorable | Flagged | No order in next 90 days | Flagged and no order |
|---|---:|---:|---:|---:|---:|
| 2010-06-30 | 2,945 | 998 | 134 | 243 | 53 |
| 2010-07-31 | 3,133 | 1,131 | 173 | 248 | 70 |
| 2010-08-31 | 3,294 | 1,269 | 234 | 261 | 82 |
| 2010-09-30 | 3,531 | 1,432 | 263 | 372 | 106 |
| 2010-10-31 | 3,903 | 1,653 | 271 | 557 | 129 |
| 2010-11-30 | 4,229 | 1,893 | 270 | 878 | 169 |
| 2010-12-31 | 4,303 | 2,002 | 367 | 953 | 230 |
| 2011-01-31 | 4,376 | 2,073 | 586 | 986 | 327 |
| 2011-02-28 | 4,502 | 2,148 | 670 | 976 | 373 |
| 2011-03-31 | 4,680 | 2,221 | 710 | 1,017 | 420 |
| 2011-04-30 | 4,786 | 2,308 | 770 | 1,044 | 491 |
| 2011-05-31 | 4,899 | 2,407 | 796 | 1,162 | 524 |
| 2011-06-30 | 5,007 | 2,497 | 794 | 1,189 | 532 |
| 2011-07-31 | 5,108 | 2,592 | 853 | 1,134 | 530 |
| 2011-08-31 | 5,216 | 2,659 | 916 | 1,046 | 501 |
| 2011-09-30 | 5,404 | 2,771 | 858 | 1,242 | 532 |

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
| 2010-06-30 | 77 | 48 | 243 | 24.3% | 40.3% | 49.4% | 12.8% | 15.6% | 26.2% | 20.7% |
| 2010-07-31 | 117 | 78 | 248 | 21.9% | 44.4% | 53.0% | 21.0% | 25.0% | 33.9% | 29.2% |
| 2010-08-31 | 177 | 110 | 261 | 20.6% | 39.5% | 40.7% | 26.8% | 27.6% | 38.9% | 33.4% |
| 2010-09-30 | 247 | 170 | 372 | 26.0% | 41.7% | 43.7% | 27.7% | 29.0% | 35.3% | 30.7% |
| 2010-10-31 | 251 | 175 | 557 | 33.7% | 48.6% | 51.8% | 21.9% | 23.3% | 27.2% | 23.8% |
| 2010-11-30 | 262 | 191 | 878 | 46.4% | 63.0% | 69.1% | 18.8% | 20.6% | 22.0% | 21.6% |
| 2010-12-31 | 380 | 239 | 953 | 47.6% | 62.4% | 68.2% | 24.9% | 27.2% | 32.8% | 25.6% |
| 2011-01-31 | 566 | 314 | 986 | 47.6% | 55.5% | 64.7% | 31.8% | 37.1% | 39.0% | 32.4% |
| 2011-02-28 | 877 | 612 | 976 | 45.4% | 53.2% | 61.1% | 47.8% | 54.9% | 52.4% | 45.1% |
| 2011-03-31 | 952 | 756 | 1,017 | 45.8% | 56.6% | 63.9% | 53.0% | 59.8% | 53.9% | 48.8% |
| 2011-04-30 | 977 | 793 | 1,044 | 45.2% | 59.6% | 65.6% | 55.7% | 61.4% | 55.8% | 50.5% |
| 2011-05-31 | 991 | 816 | 1,162 | 48.3% | 62.4% | 68.9% | 53.2% | 58.8% | 48.3% | 46.2% |
| 2011-06-30 | 1,026 | 829 | 1,189 | 47.6% | 61.8% | 69.2% | 53.3% | 59.7% | 48.7% | 50.0% |
| 2011-07-31 | 1,044 | 839 | 1,134 | 43.8% | 58.1% | 64.7% | 53.5% | 59.5% | 48.3% | 46.9% |
| 2011-08-31 | 1,172 | 947 | 1,046 | 39.3% | 50.8% | 56.1% | 56.9% | 62.8% | 51.0% | 49.7% |
| 2011-09-30 (window past the data) | 1,160 | 954 | 1,242 | 44.8% | 57.0% | 63.4% | 53.2% | 59.2% | 42.1% | 40.5% |
| **Pooled, 15 full windows** | **9,116** | **6,917** | **12,066** | **41.2%** | **56.3%** | **62.8%** | **42.6%** | **47.5%** | **42.2%** | **38.4%** |

**The flat 90-day rule wins on finding accounts that do not come back.** Its
precision is higher at all 15 full-window cutoffs, and pooled it is 62.8%
against 56.3% (5,726 against 5,136 of 9,116 listed). With equal list lengths
and the same pool, recall moves with precision: 47.5% against 42.6%. Both
beat a random list (41.2%).

**The cadence rule captures slightly more revenue.** Its non-returning
accounts hold more trailing revenue at 14 of the 15 cutoffs; pooled, GBP
7,536,029.28 against GBP 6,848,830.11, 42.2% against 38.4% of the GBP
17,848,222.72 held by all non-returning accounts (summed over cutoffs).

Without the 14-day floor (the rule before it was added) the cadence rule's
pooled precision was 55.6% (5,068) and its revenue captured 41.8%; the
floor sweep below shows where the change comes from.

The two lists share 6,917 of the 9,116 account-cutoffs. They differ on 2,199
on each side:

| | Accounts | No order in 90 days | Share | Trailing revenue of those with no order (GBP) |
|---|---:|---:|---:|---:|
| Only on the cadence list | 2,199 | 724 | 32.9% | 1,925,122.24 |
| Only on the flat list | 2,199 | 1,314 | 59.8% | 1,237,923.07 |

The accounts only the cadence rule lists are frequent buyers who are late by
their own standard but not yet 90 days quiet. Most of them (67.1%) order again
within 90 days, but those that do not are bigger accounts. So on this data the
ratio is not a better way to find who is gone; it is a way to reach larger
accounts earlier at the cost of more calls to accounts that would have ordered
anyway. Whether those earlier calls change anything cannot be measured from
order history. (The shared and only-on-one-list counts come from the
`shared` score that `compare_rules` returns; the command prints the
"On both lists" column.)

### Backtest sheet in the workbook

`callbook build` (full data; its stages, the backtest and sensitivity grid
included, are the build total in the benchmark above) writes the same comparison into the workbook so the sales team can see it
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
| Precision | 56.3% (5,136 / 9,116) | 62.8% (5,726 / 9,116) |
| Recall | 42.6% | 47.5% |
| Revenue captured | 42.2% | 38.4% |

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
--sensitivity` (full data, usual gap floor 14 days; the sensitivity grid stage of the benchmark above) runs the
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
| 1.5 | 60 | 9,055 (646.8) | 51.4% | 63.2% (5,721) | 70.0% (6,335) | 41.8% | 40.7% | 37.0% |
| 1.5 | 90 | 9,055 (646.8) | 41.4% | 54.4% (4,929) | 60.9% (5,514) | 44.7% | 45.7% | 42.1% |
| 1.5 | 120 | 9,055 (646.8) | 34.4% | 47.8% (4,332) | 53.7% (4,866) | 47.3% | 50.1% | 46.2% |
| 2.0 | 60 | 6,891 (492.2) | 51.4% | 66.9% (4,613) | 72.9% (5,025) | 33.7% | 33.2% | 27.8% |
| 2.0 | 90 | 6,891 (492.2) | 41.4% | 58.6% (4,036) | 64.8% (4,464) | 36.6% | 38.3% | 32.7% |
| 2.0 | 120 | 6,891 (492.2) | 34.4% | 52.3% (3,603) | 57.6% (3,970) | 39.3% | 42.7% | 36.3% |
| 2.5 | 60 | 5,418 (387.0) | 51.4% | 70.2% (3,805) | 75.3% (4,080) | 27.8% | 27.4% | 21.5% |
| 2.5 | 90 | 5,418 (387.0) | 41.4% | 62.3% (3,376) | 67.6% (3,660) | 30.6% | 32.3% | 25.5% |
| 2.5 | 120 | 5,418 (387.0) | 34.4% | 55.8% (3,025) | 60.6% (3,285) | 33.0% | 36.3% | 28.4% |
| 3.0 | 60 | 4,399 (314.2) | 51.4% | 73.0% (3,211) | 77.6% (3,415) | 23.5% | 23.7% | 17.2% |
| 3.0 | 90 | 4,399 (314.2) | 41.4% | 65.3% (2,874) | 70.0% (3,081) | 26.1% | 28.2% | 20.6% |
| 3.0 | 120 | 4,399 (314.2) | 34.4% | 59.1% (2,600) | 63.2% (2,778) | 28.4% | 32.1% | 23.1% |

**The backtest's finding holds in all 12 cells.** The longest-silent list
is more precise than the flagged list of the same length in every cell, by
4.0 percentage points (threshold 3.0, 120 days) to 6.8 points (1.5, 60
days). The flagged list captures more of the non-returning accounts' trailing
revenue in every cell, by 3.6 points (1.5, 90 days) to 9.0 points (3.0, 120
days). Against the same grid without the floor (`--min-gap 0`), the flagged
list's precision is higher in every cell and the precision gap narrower (it
was 4.9 to 7.5 points); the revenue gap is wider in 8 cells (by up to 1.1
points) and narrower in 4 (by 0.2 points or less). No setting in this grid
makes the ratio rule the better way to find who does not come back; its
advantage is revenue, and it is largest at the higher thresholds.

**The list gets shorter as the threshold rises**, at every window: from
646.8 accounts per cutoff at 1.5 to 314.2 at 3.0. Precision rises and recall
falls with it, as for any shorter list of more overdue accounts. The tests
check this on a synthetic case worked by hand and on the real extract.

**The window moves the base rate most.** 51.4% of scorable account-cutoffs
placed no order in the next 60 days, 41.4% in 90 and 34.4% in 120, and every
precision figure falls with it. A precision is only meaningful next to the
base rate of the same window: the flagged list's precision divided by the
base rate runs from 1.23 (1.5, 60 days) to 1.72 (3.0, 120 days).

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

### Floor on the usual gap

An account that orders every 3 days has a usual gap of 3, so 6 quiet days
give it a ratio of 2.0 and a flag. A few quiet days are normal for anyone, so
these flags are noise. The ratio now divides by the larger of the usual gap
and a minimum usual gap (MinGap on the Assumptions sheet):

    overdue ratio = days since last order / MAX(usual gap, minimum usual gap)

On the Call List that is `=IF(MAX(F5,MinGap)>0,G5/MAX(F5,MinGap),"")`; the
Usual gap column still shows the median, so the reader sees both. Setting
MinGap to 0 gives the old rule back.

The default had to come from data. The floor changes neither the cleaning,
the days since the last order, the median gap nor whether the account
ordered again, only the ratio. So `callbook backtest --floors` (full data,
6.3 s wall clock) runs the 90-day backtest once and scores it at floors of
0, 3, 7, 10, 14, 21 and 28 days, pooled over the same 15 full-window cutoffs
as the Backtest sheet. The flat 90-day list, and so N, is the same at every
floor (9,116 account-cutoffs, 5,726 with no order, 38.4% of the lost
revenue). The output goes to `artifacts/backtest-gap-floor.csv`.

| Floor (days) | Account-cutoffs with a usual gap below it | Precision, cadence list of length N | Revenue captured, cadence list | Flagged at 2.0 | Precision, flagged |
|---:|---:|---:|---:|---:|---:|
| 0 | 0 | 55.6% (5,068) | 41.8% | 7,990 | 57.1% |
| 3 | 59 | 55.6% (5,069) | 41.8% | 7,983 | 57.2% |
| 7 | 396 | 55.7% (5,082) | 41.9% | 7,964 | 57.3% |
| 10 | 961 | 56.0% (5,101) | 42.0% | 7,902 | 57.7% |
| **14** | 1,732 | 56.3% (5,136) | 42.2% | 7,807 | 58.1% |
| 21 | 4,311 | 57.1% (5,203) | 41.8% | 7,587 | 59.1% |
| 28 | 6,985 | 57.7% (5,257) | 41.7% | 7,224 | 60.7% |

29,283 scorable account-cutoffs are pooled; 12,066 placed no order in the
next 90 days.

- **Every floor makes the cadence list more precise**, and more so as it
  rises: from 55.6% with no floor to 57.7% at 28 days. A higher floor pushes
  fast buyers down the ratio ranking until only a long silence lifts them,
  which is the flat rule's idea, and the flat rule is the more precise one
  (62.8%).
- **Revenue captured peaks at 14 days**: 42.2% against 41.8% with no floor,
  then falls back to 41.8% at 21 and 41.7% at 28. Past 14 days the floor
  also lowers the ratio of ordinary two- and three-week buyers, and the list
  trades revenue for precision: more of its accounts do not come back
  (5,203 at 21 days against 5,136 at 14), but they hold less revenue.
- So **14 days is the default**: the floor with the most revenue captured,
  and 0.7 points more precise than no floor. The same holds at the other two
  windows of the sensitivity grid, run with `--window 60` (16 cutoffs) and
  `--window 120` (14 cutoffs) over floors 0, 7, 10, 14 and 21: revenue
  captured is highest at 14 days (37.4% against 37.0% with no floor at 60
  days; 46.0% against 45.6% at 120 days), and precision rises with the floor
  at both.
- The effect is small. 14 days touches the 1,732 account-cutoffs (5.9%) with
  a usual gap under two weeks, and the flagged list at threshold 2.0 gets
  2.3% shorter (7,807 against 7,990). The cadence rule still loses to the
  flat rule on precision.

On the small committed extract (CI runs the sweep on it) only 25
account-cutoffs have a usual gap under 14 days, and revenue captured goes
from 46.5% with no floor to 46.7% at 14 and 47.6% at 28 days. The extract is
too small to choose a floor from; the default comes from the full data.

Tests check the floor by hand at, below and above 14 days in SQL (5 synthetic
accounts with usual gaps of 3, 10, 14 and 20 days), in the workbook after
LibreOffice recalculates it (and again with MinGap set to 0 and to 21), and
check that rescoring one backtest at a floor gives the same lists as running
the backtest at that floor.

## How to run

Python 3.10 or newer.

```
pip install -e ".[dev]"

callbook build --source data/extract/online_retail_ii_extract.csv --out /tmp/book.xlsx   # offline, committed extract
callbook fetch            # download the full dataset (about 45 MB) to data/raw/
callbook build            # full data -> artifacts/reorder-call-book.xlsx
callbook check            # recalculate in LibreOffice and print the Checks sheet
callbook excel-check      # check the package XML against rules desktop Excel enforces
callbook chart-png --out charts.png   # render the Charts sheet to PNG with LibreOffice
callbook preview          # recalculate and write site/data.json and site/index.html
callbook backtest         # month-end cutoffs 2010-06-30 .. 2011-09-30, 90-day window
callbook backtest --sensitivity   # thresholds 1.5-3 x windows 60/90/120 -> artifacts/backtest-sensitivity.csv
callbook backtest --floors        # usual gap floors 0-28 days -> artifacts/backtest-gap-floor.csv
callbook bench --runs 5 --recalc --json artifacts/bench.json   # time each stage
callbook bench --from-json artifacts/bench.json --readme README.md  # README table from the JSON
pytest                    # tests

pip install -e ".[capture]" && python -m playwright install chromium
python scripts/capture_preview.py          # docs/preview.png, docs/preview.gif, docs/preview-capture.json
python scripts/capture_preview.py --check  # capture again in a temporary folder and compare
```

Options for `build`: `--as-of YYYY-MM-DD`, `--threshold 2.0`, `--min-orders 3`,
`--min-gap 14` (the minimum usual gap in days; 0 for none),
`--window 90` and `--flat-days 90` (for the Backtest sheet), `--no-backtest`
(leave the Backtest and Sensitivity sheets out), `--no-sensitivity` (leave
only the Sensitivity sheet out). With `--as-of`, the Backtest sheet's cutoffs
stop at the last month-end on or before that date.
Options for `preview`: a workbook path (default the committed one), `--site DIR`
(default `site`), `--recalculated FILE` to reuse a copy LibreOffice has
already recalculated. Open `site/index.html` in a browser straight from disk.
Options for `backtest`: `--first` and `--last` (cutoff months), `--window 90`,
`--threshold`, `--min-orders`, `--min-gap 14`, `--flat-days 90` (the flat rule it is compared
with), and `--accounts-out FILE.csv` for one row per account per cutoff.
With `--sensitivity`: `--thresholds 1.5,2,2.5,3`, `--windows 60,90,120` and
`--sensitivity-out FILE.csv` (default `artifacts/backtest-sensitivity.csv`).
With `--floors` (optionally a list such as `--floors 0,7,14`; the default is
0,3,7,10,14,21,28): `--floor-out FILE.csv` (default
`artifacts/backtest-gap-floor.csv`); `--window`, `--threshold` and
`--flat-days` apply, `--min-gap` does not.

The recalculation tests and `callbook check` need LibreOffice 24.8 or newer
(XLOOKUP support), as `soffice` on the PATH or in the `SOFFICE` environment
variable. Without it those tests are skipped locally; CI installs a pinned
LibreOffice and requires them. The test that opens the preview page in a browser
needs Chrome or Chromium (on the PATH, or in the `CHROME` environment
variable) and is skipped without it; GitHub's Ubuntu runners include Chrome. CI also builds a book from the committed
extract, runs `callbook excel-check` on it and on the committed workbook, writes its preview page with `callbook preview`, renders its Charts,
Backtest and Sensitivity sheets with `callbook chart-png`, uploads the PNGs as
a build artifact, and runs the
sensitivity grid and the gap-floor sweep on the extract. An optional second
job (`preview-capture`, allowed to fail without failing the run) installs
Playwright's Chromium, runs `scripts/capture_preview.py --check` against the
committed record, runs the capture tests including a fresh capture, and
uploads the new screenshot and GIF. Without Playwright the fresh-capture test
is skipped; the other capture tests need only the standard library.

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
- The 14-day floor was chosen on this data at the 90-day window, where it
  lifts revenue captured by 0.4 points; at 60 and 120 days it also scored
  best of the floors tried. The differences are small, and a business with a
  different buying rhythm would need its own sweep. Accounts with a usual gap
  under 14 days are judged against 14 days, so a daily buyer gone quiet for
  three weeks is not flagged until day 28.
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
- Formulas are verified in LibreOffice. `callbook excel-check` reads the file's
  XML and confirms the parts Excel is strict about (content types, links,
  names, the `_xlfn.` prefix on XLOOKUP, the pivot cache), but behaviour in
  desktop Excel has not been confirmed by hand. The ten steps to do so are in
  `docs/EXCEL_CHECKLIST.md`; none is confirmed yet.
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
- Data validation only checks typed values: pasting over a validated cell
  gets around it. The validation and formatting rules are checked in the file
  and in LibreOffice, not yet by hand in desktop Excel.
- The preview page is a snapshot of the committed workbook at threshold 2; it
  does not recalculate, and it is rebuilt by hand with `callbook preview` when
  the workbook changes (a test fails if it is out of date). Its download link
  is relative, so it works where `site/` and `artifacts/` sit side by side, as
  in the repository; the page is not published anywhere yet. It shows four of
  the eleven sheets.
- The pivot's source is the fixed range `Data!A1:E25432`. Rows added below it
  are not picked up by a refresh unless the source range is changed.
- The full data (about 45 MB zipped) is not in the repository. CI builds,
  checks and benchmarks a book from the 18,905-line extract only. The
  committed workbook, the preview page, `artifacts/bench.json`, the two
  backtest CSVs and every full-data figure in this README were produced on
  one machine after `callbook fetch`; the two tests that read the full file
  (cleaning counts and "What I learned") are skipped where it is missing,
  as in CI. Tests that read the committed files run everywhere.
- Benchmark times come from one machine (the one named in the table) and
  vary between runs; they show where the time goes, not what another
  computer will take.
- The data ends on 2011-12-09. The call book is a worked example on old
  public data, not a list anyone should call; the as-of date can only be
  moved forward to 2012-11-30, and later dates would leave the 12-month
  window empty.

## What I learned

Three things took longer than they should have. Each figure below comes from
running this code; `tests/test_learned.py` repeats them.

**DuckDB moved my TRY_CASTs into the CSV reader.** The cleaning SQL reads every
raw column as text and uses `TRY_CAST`, so a quantity of "twelve" becomes NULL
and is counted as `unparseable` instead of stopping the build. With
`raw_lines` as a view over `read_csv`, DuckDB (2.0.1 here) pushes those casts
into the reader, and the reader raises: two synthetic lines, the second with
quantity "twelve", end in a `ConversionException` ("Conversion Error: CSV
Error on Line: 3"). DuckDB 1.5.6, the newest release that installs on
Python 3.10, leaves the casts in the query, so the same view works there; CI
runs both and the test checks each.
Loading the file into a table first keeps the casts out of the reader; the
same two lines then give 1 kept line and 1 `unparseable` on either version. The full data has
0 unparseable lines, so the count is a guard, not a fix for real damage.

**The LibreOffice version decides whether the tests mean anything.** openpyxl
writes formulas but cannot calculate them, so the tests recalculate the book
in headless LibreOffice and compare it with SQL and Python. XLOOKUP arrived in
LibreOffice 24.8, and the LibreOffice in Ubuntu 24.04's own packages is 24.2.
CI therefore downloads a pinned 26.8.3.1 from the LibreOffice archive and sets
`REQUIRE_LIBREOFFICE=1`, so a missing LibreOffice fails the run instead of
skipping the tests; the local runs for this README used 26.8.3.1 too. Passing
in LibreOffice is still not passing in Excel: desktop Excel also wants the
`_xlfn.` prefix on XLOOKUP, which LibreOffice does not check, so
`callbook excel-check` reads it from the XML.

**The median gap and the mean gap give different lists.** On the full data at
2011-12-09 (threshold 2, 14-day floor), the mean gap is longer than the median
for 2,008 of the 3,154 scored accounts, shorter for 498 and equal for 648; the
median of mean / median is 1.10. One long pause pulls the mean up. Customer
18251 has a median gap of 24 days but a mean of 90, because of one 358-day
gap; 87 days since the last order is 3.6 times the median and 0.97 times the
mean. Dividing by the median flags 775 accounts with GBP 480,186.03 of
trailing 12-month revenue; dividing by the mean would flag 683 with GBP
362,319.75. 670 are on both lists, 105 only on the median's and 13 only on the
mean's. The backtest scores the median rule only, so whether the mean would
predict lost customers better is not measured.

## Next steps

All 20 roadmap items are built and v1.0.0 is released
(`docs/RELEASE_NOTES_1.0.0.md`). What is still open:

1. Work through the ten desktop Excel steps in `docs/EXCEL_CHECKLIST.md`
   (open without a repair prompt, XLOOKUP results, the Checks sheet, pivot
   refresh, the threshold change, data validation, the charts, save and
   reopen). None is confirmed by hand yet; the pivot refresh, the charts and
   the Backtest chart in desktop Excel are the open part of roadmap items 4,
   5 and 8. The results go into the checklist, the limitations and the
   changelog.
2. Score the mean-gap rule in the backtest. "What I learned" shows it lists
   683 accounts instead of 775, but whether it predicts lost customers
   better or worse is not measured.

## Licence

Code: MIT. Data: UCI Online Retail II, CC BY 4.0, Chen, D. (2012),
https://doi.org/10.24432/C5CG6D.
