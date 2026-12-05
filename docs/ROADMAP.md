# Roadmap

Version 1.0.0 (2026-12-05) has all 20 items below built; the desktop Excel
checks in items 4, 5, 8 and 15 are still to be done by hand.

Version 0.1.0 was the foundation: fetch with a committed real-data extract,
SQL cleaning with counted reasons, the cadence rule, a workbook with live
SUMIFS/XLOOKUP formulas, named ranges and check cells, LibreOffice
recalculation tests, a timing benchmark and CI.

The rest of `docs/DESIGN.md` is built one pull request at a time, in this order:

1. Net cancellations against the orders they reverse (fixes gross revenue, e.g. customer 12346). Done.
2. Synthetic account-owner column, labelled as synthetic on every sheet that shows it. Done.
3. Country on the Data sheet and a Summary sheet built with SUMIFS. Done.
4. Native, refreshable Excel pivot table of revenue by country and month (pivot cache and table parts). Done; refresh in desktop Excel not yet checked by hand.
5. Native charts: monthly revenue and overdue revenue by country. Done; drawing in desktop Excel not yet checked by hand.
6. Backtest over rolling month-end cutoffs with no future data, with a leakage test. Done.
7. Cadence rule against the flat 90-day rule at equal list length: precision, recall, revenue captured. Done; the flat rule is more precise, the cadence rule captures slightly more revenue.
8. Backtest sheet and chart in the workbook. Done; drawing in desktop Excel not yet checked by hand.
9. Sensitivity of the backtest to threshold and window length. Done; the flat rule stays more precise and the cadence rule captures more revenue at all 12 settings.
10. A floor on the usual gap for very short-cycle accounts. Done; 14 days, chosen by a backtest of seven floors, captures the most lost revenue and lifts precision slightly.
11. Account Lookup with a 12-month history. Done; two real accounts match a DuckDB query month by month.
12. Data validation and conditional formatting. Done; the rules are read back from the file in tests and survive a LibreOffice save.
13. Static preview page with a download link. Done; `site/index.html` opens from disk and its values are tested against the recalculated workbook.
14. Headless-browser screenshot and GIF of the preview page. Done; Playwright captures `site/index.html`, and a test fails when the images are older than the page or the workbook.
15. Excel package compatibility tests and a manual desktop-Excel checklist. Done; `callbook excel-check` passes on the committed workbook, and the ten desktop Excel steps in `docs/EXCEL_CHECKLIST.md` are not yet confirmed by hand.
16. Benchmark extended to the backtest; README results regenerated from the real data. Done; in the 1.0.0 rerun on the full data the backtest and sensitivity grid are 88.7% of a 23.5 s build, and the pivot 48.4% of the workbook write.
17. Architecture diagram updated for the full system. Done; a test checks that every module in `src/callbook` is in the README module table and the sheet map against a built workbook.
18. CHANGELOG.md and a 0.2.0 release. Done; a test keeps the version in `pyproject.toml`, `__init__.py` and the newest CHANGELOG heading the same.
19. README CI badge, "What I learned" and "Next steps". Done; the badge points at ci.yml on main, and a test checks each figure in "What I learned" on the full data.
20. v1.0.0 release. Done; the workbook, preview, backtest CSVs and benchmark were rebuilt by 1.0.0 with unchanged figures, and the CHANGELOG 1.0.0 entry and `docs/RELEASE_NOTES_1.0.0.md` list the measured results.

Pivot refresh in desktop Excel will be stated as confirmed only after someone
has checked it by hand.
