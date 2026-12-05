# reorder-call-book 1.0.0

Released 2026-12-05, tag `v1.0.0`. The full list of changes is in
`CHANGELOG.md`; this page says what the release is, what it measured and
what it has not checked.

## What it is

A Python package (`callbook`) that turns the public UCI Online Retail II
order lines into an Excel call book: the accounts that have gone quiet for
longer than twice their own usual gap between orders (with a 14-day floor
on that gap), ranked by trailing 12-month revenue at risk. The answers in
the workbook are live Excel formulas, so changing the threshold cell moves
the flags and totals. A Checks sheet ties the workbook back to the SQL
totals, and a Backtest sheet shows how the rule did at 16 past month-ends
against a flat "no order in 90 days" rule.

1.0.0 means the commands and their options, the workbook's sheets and named
ranges, and the files in `artifacts/` keep their meaning until a 2.0.0.

## What is in the release

| File | What it is |
|---|---|
| `artifacts/reorder-call-book.xlsx` | the call book built by 1.0.0 from the full data |
| `artifacts/reorder-call-book.build.json` | its build record: version 1.0.0, source SHA-256, cleaning counts, expected totals |
| `artifacts/bench.json` | the timed 1.0.0 run on the extract and the full data |
| `artifacts/backtest-sensitivity.csv` | the threshold and window grid |
| `artifacts/backtest-gap-floor.csv` | the usual gap floor sweep |
| `site/index.html`, `site/data.json` | the static preview page of the workbook |

## Measured results

All from version 1.0.0 run on the full file (1,067,371 lines, zip SHA-256
`572e36277c2390fbfde10664750731e0a86f55e33470d91919085f0408e67bfb`), as of
2011-12-09, threshold 2, at least 3 order days, usual gap floor 14 days.

| Result | Value |
|---|---:|
| Lines kept after cleaning | 770,567 of 1,067,371 |
| Net revenue on the Data sheet | GBP 16,338,173.31 |
| Scored accounts | 3,154 |
| Overdue accounts | 775 |
| Trailing 12-month revenue at risk | GBP 480,186.03 |
| `callbook check` (LibreOffice 26.8.3.1) | 14 of 14 PASS |
| `callbook excel-check` | 7 of 7 groups PASS |
| Full build time, median of 5 (Apple M3 Ultra) | 23.542 s |
| LibreOffice recalculation of the book | 2.365 s |

Backtest, pooled over the 15 month-end cutoffs whose 90-day window lies
inside the data, with both rules listing 9,116 account-cutoffs:

| | Cadence rule | Flat 90-day rule |
|---|---:|---:|
| Precision (listed accounts that placed no order) | 56.3% | 62.8% |
| Recall (non-returning accounts that were listed) | 42.6% | 47.5% |
| Non-returning revenue captured | 42.2% | 38.4% |

The flat rule is the more precise of the two. The cadence rule finds the
customers with more revenue at stake. The sensitivity grid (thresholds 1.5 to
3, windows of 60, 90 and 120 days) gives the same picture at all 12 settings.

The rebuild changed no figure: the build record differs from 0.2.0 only in
its version, `site/data.json` only in the workbook hash, and the two backtest
CSVs not at all.

## Not checked

- Nobody has opened the workbook in desktop Excel yet. The formulas, the
  pivot table and the charts are checked in LibreOffice and by reading the
  file's XML; the ten steps in `docs/EXCEL_CHECKLIST.md`, pivot refresh
  among them, are all still open.
- The full data is not in the repository. CI builds and checks a book from
  the 18,905-line extract; the full-data results above come from one local
  run.
- The backtest uses one retailer's data from 2009 to 2011. "No order in the
  window" is not proof that a customer was lost.

The README's Limitations section has the full list.

## Reproduce

```
pip install -e ".[dev]"
callbook fetch
callbook build && callbook check && callbook excel-check
callbook backtest
callbook backtest --sensitivity
callbook backtest --floors
callbook bench --runs 5 --recalc --json artifacts/bench.json
pytest
```
