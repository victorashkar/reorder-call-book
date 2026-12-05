# Changelog

All notable changes to this project are listed here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and the version
numbers follow [Semantic Versioning](https://semver.org/spec/v2.0.0.html).
The version is set in `pyproject.toml` and `src/callbook/__init__.py`; a test
checks that both match the newest heading below.

## [Unreleased]

### Added

- `docs/WORKED_EXAMPLE.md`: five synthetic customers (21 order lines in
  `docs/worked_example/orders.csv`) worked by hand from cleaning to the call
  list and the flat 90-day rule, linked from the README. A test reads the
  page's tables and compares them with the code.

### Fixed

- Customer IDs written as `12345.0`, ` 12345 ` or `012345` are now read as
  customer 12345. Before, each spelling became a separate account (splitting
  one customer's orders, so they could drop off the call list) and `12345.0`
  crashed `callbook build`. An ID that is not a positive whole number, such as
  `ABC`, is counted as `unparseable` instead of crashing the build. The full
  data's kept lines are identical before and after (770,567 lines,
  GBP 16,338,173.31).
- `callbook build` on a CSV with no usable lines (header only, or every line
  dropped) now stops with exit code 2 and says how many raw lines there were
  and why each was dropped, instead of an `AttributeError` traceback.

## [1.0.0] - 2026-12-05

First stable release. The commands, their options, the workbook's sheets and
named ranges, and the JSON and CSV files in `artifacts/` keep their meaning
until a 2.0.0; release notes are in `docs/RELEASE_NOTES_1.0.0.md`.

- The package version is 1.0.0. The committed workbook, its build record,
  the preview page and its screenshot and GIF were rebuilt by 1.0.0 from the
  full data (zip SHA-256 `572e3627...7bfb`); their figures are unchanged.
- Measured with 1.0.0 on the full data, as of 2011-12-09, threshold 2, at
  least 3 order days, usual gap floor 14 days:
  - 1,067,371 raw lines, 770,567 kept, every dropped line counted under one
    reason; GBP 16,338,173.31 net revenue on 25,431 account-month rows.
  - 3,154 scored accounts, 775 overdue, GBP 480,186.03 of trailing 12-month
    revenue at risk.
  - `callbook check`: 14 of 14 checks PASS in LibreOffice 26.8.3.1.
    `callbook excel-check`: 7 of 7 groups PASS (33 parts, 57 names, 17,466
    formulas, 1 pivot cache).
  - Backtest pooled over 15 month-end cutoffs with a full 90-day window,
    9,116 accounts listed per rule: precision 56.3% for the cadence rule
    against 62.8% for the flat 90-day rule, recall 42.6% against 47.5%, and
    42.2% against 38.4% of non-returning revenue captured. The flat rule is
    more precise; the cadence rule captures more lost revenue.
  - Sensitivity grid (thresholds 1.5 to 3, windows 60 to 120 days): at all
    12 settings the same number of longest-silent accounts is more precise
    and the flagged list captures more revenue. The 14-day floor captures
    the most revenue of the seven floors tried (42.2% against 41.8% with no
    floor). Both CSVs are the same byte for byte as with 0.2.0.
  - `callbook bench --runs 5 --recalc`: the full build takes 23.542 s
    (median of 5, Apple M3 Ultra), 88.7% of it the backtest and the
    sensitivity grid; LibreOffice recalculates the book in 2.365 s.
- README Limitations: the full data is not in the repository, so CI builds
  and checks the extract only and the two full-data tests skip there; the
  benchmark is from one machine; the data ends on 2011-12-09.
- Desktop Excel is still not confirmed by hand: none of the ten steps in
  `docs/EXCEL_CHECKLIST.md` has been done, including pivot refresh.
- The README shows the CI status badge for `ci.yml` on `main` and has "What I
  learned" and "Next steps" sections. `cadence.mean_gap_comparison` measures
  the median gap against the mean gap: on the full data the mean would flag
  683 accounts instead of 775. A test reproduces the DuckDB failure when
  `TRY_CAST` is pushed into the CSV reader through a view.

## [0.2.0] - 2026-12-05

- The package version is 0.2.0. `callbook --version` prints it, and the Notes
  sheet has a Version row that names it and points to this file. The
  committed workbook, its build record and the preview page are rebuilt by
  0.2.0; their figures are unchanged.
- The README architecture diagram now shows the cancellation netting step, the
  module that writes each sheet (Pivot, Charts, Backtest, Sensitivity), the
  package check, the benchmark and the preview page; the module table lists
  every file in `src/callbook`, and a test keeps it that way.
- `docs/HOW_IT_WORKS.md` has a sheet-by-sheet map: which module writes each
  sheet, which values Python types in, and which other sheets it reads. A test
  checks the map against a built workbook.
- Cancellations are now netted against the same customer's earlier orders of the
  same item (most recent first) instead of only being dropped, so revenue and
  order days are net. The cleaning counts split them into
  `cancellation_matched`, `cancellation_unmatched` and `cancelled_in_full`.
  On the full data, customer 12346 (one order of 74,215 units cancelled 16
  minutes later) is no longer on the call list.
- The Call List and Account Lookup show a synthetic account owner, one of five
  made-up names chosen by a hash of the customer ID, under the header
  "Owner (synthetic, not in the source data)". An owner filter cell on the Call
  List shows one owner's overdue count and revenue at risk.
- The Data sheet has a Country column (named range `DataCountry`), the country
  on the invoice lines; a customer who bought from two countries in one month
  gets one row per country. A new Summary sheet shows revenue by country and
  month and the call list by country (accounts, overdue, revenue at risk), all
  SUMIFS/COUNTIFS formulas. A new Checks row compares the Summary grand total
  with SQL.
- A new Pivot sheet holds a native pivot table of revenue by country (rows) and
  month (columns) over the whole Data range, with a pivot cache that refreshes
  when the file opens. A new Checks row reads its grand total with
  GETPIVOTDATA and compares it with SQL. Verified in LibreOffice; refresh in
  desktop Excel is not yet confirmed.
- A new Charts sheet holds two native Excel charts: a line chart of total
  revenue by month and a horizontal bar chart of revenue at risk by country.
  Both read Summary formula cells, so the bars change with the overdue
  threshold. `callbook chart-png` renders the sheet to PNG with LibreOffice;
  CI uploads that PNG as an artifact.
- New `callbook backtest` command: at each month-end from 2010-06-30 to
  2011-09-30 it cleans and scores the data using only lines dated up to that
  day, flags accounts at or above the threshold, and records which accounts
  placed no order in the following 90 days (`--window`). It prints one row per
  cutoff, marks a window that runs past the data, and can write one CSV row
  per account per cutoff (`--accounts-out`).
- `callbook backtest` also compares the cadence rule with the flat 90-day rule
  (`--flat-days`) at equal list length: precision, recall and share of
  non-returning trailing revenue captured, per cutoff and pooled over the
  cutoffs with a full window. On the full data the flat rule is more precise
  (62.8% against 55.6%) and the cadence rule captures slightly more revenue
  (41.8% against 38.4%).
- `callbook build` writes a Backtest sheet: one row per month-end cutoff with
  list length, precision, recall and revenue captured for the cadence rule and
  the flat 90-day rule (rates are formulas over the counts), a pooled row over
  the full-window cutoffs, and a native line chart of each rule's precision by
  cutoff. Six new Checks rows recompute the pooled rates with SUMPRODUCT and
  compare them with the Python backtest. New `build` options: `--window`,
  `--flat-days`, `--no-backtest`.
- `callbook backtest --sensitivity` runs the backtest at thresholds 1.5, 2,
  2.5 and 3 and windows of 60, 90 and 120 days (`--thresholds`, `--windows`),
  pooled over the cutoffs whose longest window is fully observed, and compares
  each flagged list with the same number of longest-silent accounts. It writes
  `artifacts/backtest-sensitivity.csv`; `callbook build` adds the same grid as
  a Sensitivity sheet (`--no-sensitivity` leaves it out). On the full data the
  longest-silent list is more precise and the flagged list captures more
  revenue at all 12 settings.
- The overdue ratio divides by the larger of the usual gap and a minimum
  usual gap of 14 days: days since last order / MAX(usual gap, MinGap). MinGap
  is a yellow cell on the Assumptions sheet (0 switches it off) and
  `--min-gap` on `build` and `backtest`. An account that orders every 3 days
  is no longer flagged after 6 quiet days. On the full data as of 2011-12-09
  the call list drops 13 accounts (775 overdue instead of 788, GBP 480,186.03
  at risk instead of GBP 664,507.49), among them customer 14156, which was
  first.
- New `callbook backtest --floors` scores one backtest at usual gap floors of
  0, 3, 7, 10, 14, 21 and 28 days and writes `artifacts/backtest-gap-floor.csv`.
  14 days captures the most non-returning revenue (42.2% against 41.8% with
  no floor) and lifts the cadence rule's pooled precision from 55.6% to 56.3%;
  the flat rule is still more precise (62.8%).
- Account Lookup shows the chosen account's last 12 months: one row per month
  from `WindowStart` (`EDATE`), with order days and revenue as `SUMIFS` over
  the Data sheet, and a 12-month total. A status cell next to the ID says
  "on call list" or "not on call list", and an unknown ID's owner now reads
  "not on call list" instead of blank.
- The yellow input cells are guarded by data validation: the overdue threshold
  takes a number from 1 to 10, and the as-of date a date from the build's
  as-of date to the end of the month 11 months later (2011-12-09 to
  2012-11-30 for the committed book). The Account Lookup ID is a drop-down
  of the call list; another ID warns but can be kept. Conditional formatting
  shades OVERDUE rows on the Call List and shows FAIL on Checks in red.
- New `callbook preview` command and a committed static page, `site/index.html`:
  the recalculated Call List, Summary, Backtest and Checks values as tables
  (also saved as `site/data.json`), a note on the threshold the flags use, and
  a link to download `artifacts/reorder-call-book.xlsx`. It opens from disk
  with no server.
- The README shows the preview page itself: `docs/preview.png` and a six-frame
  `docs/preview.gif` clicking through the Call List, the overdue switch, the
  Summary, the Backtest and the Checks, both captured in headless Chromium by
  `scripts/capture_preview.py` (Playwright, new `capture` extra). They replace
  the LibreOffice HTML capture (`docs/call-list.png`,
  `scripts/capture_screenshot.py`). `docs/preview-capture.json` ties the images
  to the page data and workbook hashes; a test fails when they are stale, and
  an optional CI job captures again and compares.
- New `callbook excel-check` command: reads the XML inside an .xlsx and checks
  it against rules desktop Excel enforces and LibreOffice does not (content
  types, internal links, sheet and range names, `_xlfn.` prefixes on newer
  functions, validation message lengths, and the pivot cache links and
  counts). The committed workbook passes all seven groups; CI runs it on a
  fresh book and on the committed one. `docs/EXCEL_CHECKLIST.md` lists the
  steps still to be done by hand in desktop Excel, none of them confirmed yet.
- `callbook bench` now times every step of `callbook build`: the backtest and
  rule comparison, the sensitivity grid and the pivot table (building it and
  writing its cache, records and table parts) as stages of their own. `--json`
  writes the result to `artifacts/bench.json`, with the versions, the CPU and
  the pooled backtest counts of the timed run; `--from-json ... --readme
  README.md` prints the README benchmark table from that file, and a test
  checks the two agree. On the full data the build takes 23.1 s, 89.1% of it
  the backtest and the sensitivity grid.

## [0.1.0] - 2026-12-04

- `callbook fetch` downloads the UCI Online Retail II zip, records its SHA-256
  and row counts (1,067,371 lines over two sheets) and flattens both sheets to
  one CSV. `callbook extract` cuts the committed 18,905-line extract by a hash
  of the customer ID, with its own manifest.
- SQL cleaning in DuckDB: every raw line is kept or gets exactly one counted
  reason to drop it (sheet overlap, missing customer ID, cancellation,
  non-product code, non-positive quantity or price, duplicate), and kept plus
  dropped must equal the raw count.
- Cadence SQL: per account, order days, median gap between them, days since the
  last order, overdue ratio and trailing 12-month revenue; accounts with fewer
  than 3 order days are not scored.
- `callbook build` writes the call book: Notes, Assumptions (yellow threshold
  and as-of cells), Call List, Account Lookup (XLOOKUP), Data and Checks sheets,
  with SUMIFS and COUNTIF formulas over named ranges. It also writes a
  `.build.json` record of the source and totals. The book built from the full
  data is committed as `artifacts/reorder-call-book.xlsx`.
- `callbook check` recalculates a workbook in headless LibreOffice and prints
  its Checks sheet; the tests compare the recalculated cells with SQL and plain
  Python.
- `callbook bench` times each build stage and the LibreOffice recalculation.
- CI on GitHub Actions installs a pinned LibreOffice and runs the tests with
  recalculation required.
- README, `docs/HOW_IT_WORKS.md` with one real account worked by hand, and
  `docs/ROADMAP.md`.

[Unreleased]: https://github.com/victorashkar/reorder-call-book/compare/v1.0.0...HEAD
[1.0.0]: https://github.com/victorashkar/reorder-call-book/compare/v0.2.0...v1.0.0
[0.2.0]: https://github.com/victorashkar/reorder-call-book/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/victorashkar/reorder-call-book/releases/tag/v0.1.0
