# Desktop Excel checklist

LibreOffice is more forgiving than Microsoft Excel. A copy of the extract
book with the pivot table's content type removed opens in LibreOffice 26.8.3.1
with no message, the pivot rebuilt and every check PASS. Excel's rule is that
every part has a content type, and a file that breaks rules like that one gets
"We found a problem with some content in 'reorder-call-book.xlsx'. Do you want
us to try to recover as much as we can?" (the repair prompt). The formula
tests in this project all run in LibreOffice, so they cannot catch faults of
that kind. (A newer function written without its `_xlfn.` prefix is one fault
LibreOffice does show: a copy with plain `XLOOKUP` gave `#NAME?` in Account
Lookup in LibreOffice 26.8.3.1 too, as it would in Excel.)

This page has two halves:

1. What is checked automatically, by reading the XML inside the .xlsx file
   (`callbook excel-check` and `tests/test_excel_package.py`).
2. What can only be checked by a person opening the file in desktop Excel,
   with the status of each item. **None of the desktop Excel items has been
   confirmed by hand yet.** Nobody working on this project has opened the
   file in desktop Excel so far; the status column will say so until someone does.

## 1. Checked automatically (no Excel needed)

An .xlsx file is a zip folder of XML files ("parts"). `[Content_Types].xml`
says what kind of file each part is, and small `.rels` files say which part
points at which (the workbook at its sheets, the Pivot sheet at its pivot
table, the pivot table at its cache, and so on). Excel follows those links
when it opens the file. `callbook excel-check` follows them the same way and
checks the rules below. On the committed workbook it reads 33 parts, 25
links, 57 named ranges and 17,466 formulas and reports no problems:

```
$ callbook excel-check
PASS  content types
PASS  relationships
PASS  sheets
PASS  defined names
PASS  formulas
PASS  validation messages
PASS  pivot caches
checked 33 parts, 25 relationships, 57 defined names, 17466 formulas, 10 xlfn functions, 1 pivot caches
```

| Group | What Excel requires | How it is checked |
|---|---|---|
| Content types | Every part has a content type; every override names a part that exists; the type matches what points at it (a chart must be typed as a chart, a pivot table as a pivot table) | Each part looked up by override, then by file extension, then compared with the type of every link that targets it |
| Relationships | Link ids are unique in each `.rels` file; every target exists; every `r:id` used inside a part is declared in that part's `.rels`; no part is left unlinked | All `.rels` files read; every XML part scanned for `r:` attributes; a walk from the package root reaches every part |
| Sheets | Names of 1 to 31 characters, none of `[ ] : * ? / \`, not "History", unique ignoring case; one styles and one theme part | Read from `workbook.xml` |
| Defined names | Start with a letter, `_` or `\`; letters, digits, `_` and `.` only; not something that looks like a cell (`ABC1`, `R1C1`); unique in their scope ignoring case; sheet names with spaces in single quotes; ranges inside 1,048,576 rows and column XFD; the hidden `_xlnm._FilterDatabase` equal to the Call List's filter range | Each of the 57 names, plus the Call List `autoFilter` |
| Formulas | Functions added after Excel 2007 written with `_xlfn.` (`XLOOKUP` is stored as `_xlfn.XLOOKUP`; `FILTER` and `SORT` also need `_xlws.`); older functions without it; every name a formula uses is defined; formulas under 8,192 characters; a typed-in validation list under 255 characters | Cell formulas, validation rules, conditional formatting, named ranges and chart series. A function the checker does not know fails the check until someone looks it up and adds it to one of the two lists |
| Validation messages | Titles up to 32 characters, input message up to 255, error message up to 225 | Each data validation rule |
| Pivot cache | The workbook lists the cache under the id the pivot table uses, and both point at the same cache part; the cache points at its records; record count equals the records and the Data rows; every record has one value per field and points at real shared items; field names equal the Data header; every `count` attribute equals what it counts; the table's fields, row, column and value fields agree with the cache | Workbook, pivot table, cache definition and records read together |

The ten `_xlfn.XLOOKUP` formulas (Account Lookup B5 to B14) are the only
newer functions in the workbook. Everything else (`SUMIFS`, `COUNTIFS`,
`SUMPRODUCT`, `EDATE`, `GETPIVOTDATA` and so on) is in Excel 2007's list and
correctly has no prefix.

The tests prove the checker can fail. Each of 23 tests copies a freshly built
book, breaks one thing the way a writer bug would (among them: drops a content
type, points a link at a missing sheet, removes the `_xlfn.` from one XLOOKUP,
renames a named range so formulas lose it, changes the pivot table's cache id,
says 605 records where there are 606) and expects that exact complaint.

What these checks do not cover: whether Excel draws the charts the same way,
whether the pivot refreshes, how fast the file opens, and anything Excel
does that is not written down in the file format. That is the second half.

## 2. By hand in desktop Excel

Use desktop Excel that has XLOOKUP (Microsoft 365, Excel 2021 or later, on
Windows or Mac). Download `artifacts/reorder-call-book.xlsx` and work through
the steps in order. The expected values are from the committed workbook,
recalculated in LibreOffice 26.8.3.1 for the "Expected" column.

| # | Step | Expected | Status |
|---|---|---|---|
| 1 | Open the file (after "Enable Editing" if Excel shows the downloaded-file bar). | No repair prompt. Eleven sheets, Notes to Checks. | Not confirmed by hand |
| 2 | Account Lookup: read B5 to B14. | Numbers and text for customer B3, no `#NAME?`. The formula bar may show `XLOOKUP` with or without a leading `@`; note which. | Not confirmed by hand |
| 3 | Checks: read the last row ("All checks", cell E19). | PASS, with every row above it PASS. | Not confirmed by hand |
| 4 | Pivot: look at the table. | A pivot table (clicking in it shows the PivotTable tabs), countries down, months across. Grand total GBP 16,338,173.31. | Not confirmed by hand |
| 5 | Pivot: Data > Refresh All (or right-click > Refresh). | No error; grand total still GBP 16,338,173.31; Checks row "Pivot table grand total revenue (GBP)" still PASS. | Not confirmed by hand |
| 6 | Call List at threshold 2: read C2 and F2. | 775 OVERDUE accounts, GBP 480,186.03 at risk; OVERDUE rows shaded. | Not confirmed by hand |
| 7 | Assumptions B4: change 2 to 3. | Call List C2 becomes 575 and F2 GBP 245,813.92; shading follows; Charts bar chart changes. | Not confirmed by hand |
| 8 | Assumptions B4: type 11. | Excel refuses it with "Threshold out of range". Set it back to 2. | Not confirmed by hand |
| 9 | Charts and Backtest sheets. | Two charts on Charts (revenue by month, revenue at risk by country) and one on Backtest (precision by cutoff, both rules). | Not confirmed by hand |
| 10 | Save as a new file, close, open the copy. | No repair prompt; the Pivot sheet is still a pivot table. | Not confirmed by hand |

When someone works through the list, they should write the date, the Excel
version and the operating system here, change each status to "Confirmed" or
describe what happened instead, and update the README limitations to match.

Confirmed by: nobody yet.

Two things to expect that are not faults:

- The workbook asks Excel to recalculate every formula when it opens, so Excel
  will ask to save changes on closing even if nothing was edited.
- The pivot cache is set to refresh when the file opens. The Data sheet is
  25,431 rows, so the first open may take a moment.
