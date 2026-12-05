# How it works

This page explains the call book in plain terms, with one real account worked
by hand. You need nothing beyond school arithmetic and basic Excel.
For five made-up customers followed from raw order lines to the call list,
each step's arithmetic written out, see [WORKED_EXAMPLE.md](WORKED_EXAMPLE.md).

## The question

A sales operations analyst gives the sales team a weekly list of customers to
call. The usual shortcut is a flat rule: "call anyone who has not ordered in
90 days". That rule treats every customer the same:

- A customer who orders every 10 days and has gone quiet for 60 days is in
  trouble, but the 90-day rule stays silent for another month.
- A customer who orders twice a year is fine at 100 days, but the 90-day rule
  flags them anyway.

The call book instead compares each customer with their own habit.

## The rule in one line

    overdue ratio = days since the last order / the customer's usual gap between orders

The usual gap is the **median** of the gaps between the customer's order days
(the middle value once the gaps are sorted). The median is used instead of the
average because one long pause, such as a customer who skipped a whole winter,
would drag an average up and hide a real slowdown later.

Example from the real data: customer 18251's gaps have a median of 24 days, but
one gap was 358 days, which lifts the average to 90. Eighty-seven days after
their last order they are 3.6 usual gaps late by the median, and not even one
(0.97) by the average. Across all 3,154 scored accounts, using the average
would flag 683 accounts instead of 775. Whether the average would be better at
spotting customers who really stop buying is not tested.

If the ratio is at or above the threshold on the Assumptions sheet (2.0 to start
with: twice the usual gap), the customer is flagged OVERDUE.

### A floor under the usual gap

A customer who orders every 3 days has a usual gap of 3. After only 6 quiet
days the ratio is 6 / 3 = 2.0 and the customer is flagged, although a week
without an order is normal for almost anyone. So the gap the rule divides by
has a floor, the **minimum usual gap** on the Assumptions sheet (14 days to
start with):

    overdue ratio = days since the last order / MAX(usual gap, minimum usual gap)

| Usual gap | Days since last order | Without the floor | With a 14-day floor |
|---:|---:|---|---|
| 3 (below the floor) | 8 | 8 / 3 = 2.67, OVERDUE | 8 / 14 = 0.57 |
| 3 (below the floor) | 55 | 55 / 3 = 18.3, OVERDUE | 55 / 14 = 3.93, OVERDUE |
| 14 (at the floor) | 28 | 28 / 14 = 2.00, OVERDUE | 28 / 14 = 2.00, OVERDUE |
| 20 (above the floor) | 30 | 30 / 20 = 1.50 | 30 / 20 = 1.50 |

A fast buyer is still flagged once it has been quiet for 28 days (twice 14);
an account whose usual gap is 14 days or more is not affected at all. These
four rows are synthetic accounts in the tests, checked in SQL and in the
recalculated workbook. Type 0 in the cell to switch the floor off. Why 14 and
not 7 or 21 is explained in "Choosing the floor" below.

Customers with fewer than 3 order days have at most one gap, which is not a
habit. They are left off the call list and counted on the Notes sheet instead.

## One real account, by hand

Customer 16175 (United Kingdom) is in the committed extract of the real data.
Using every order up to 8 December 2011, the last order date in the extract:

| Order day | Revenue (GBP) | Days since previous order |
|---|---:|---:|
| 2010-05-25 | 289.65 | |
| 2010-07-16 | 316.70 | 52 |
| 2010-08-25 | 192.50 | 40 |
| 2011-04-13 | 272.86 | 231 |
| 2011-05-19 | 194.12 | 36 |
| 2011-06-23 | 269.91 | 35 |
| 2011-09-06 | 300.70 | 75 |

1. **Usual gap.** Sort the six gaps: 35, 36, 40, 52, 75, 231. With an even
   number of values the median is the average of the middle two:
   (40 + 52) / 2 = **46 days**. The 231-day pause does not move it; an average
   would have been 78 days.
2. **Days since last order.** 6 September 2011 to 8 December 2011 is
   24 + 31 + 30 + 8 = **93 days** (the rest of September, October, November, and
   8 days of December).
3. **Overdue ratio.** 93 / 46 = **2.02**. That is at least 2.0, so the account
   is **OVERDUE**.
4. **Revenue in the last 12 months.** The window is the as-of month and the 11
   months before it: January to December 2011. Orders in that window:
   272.86 + 194.12 + 269.91 + 300.70 = **GBP 1,037.59**. That is the revenue at
   risk if this customer has stopped ordering.

A test (`test_real_account_16175_matches_the_hand_calculation_in_how_it_works`
in `tests/test_cadence.py`) checks the code gets exactly these numbers. The
usual gap of 46 days is above the 14-day floor, so the floor does not change
this account.

## What happens to the raw data first

The raw file has 1,067,371 invoice lines. Before anything is counted, each line
gets either "kept" or exactly one reason to drop it. First, each line is
checked against these rules in this order:

| Reason | Why it is dropped |
|---|---|
| unparseable | the quantity, date or price is not a number or date, or the customer ID is not a positive whole number |
| sheet_overlap | 1 to 9 December 2010 is in both sheets of the source workbook; the earlier sheet's copy is dropped |
| missing_customer_id | an order with no customer cannot go on a call list |
| non_product_code | postage, carriage, discounts, bank charges, fees, manual adjustments, test items, gift vouchers (cancelled ones too) |
| duplicate_line (cancellations) | an exact copy of a cancellation line, so it cannot cancel twice |
| non_positive_quantity | returns not marked as cancellations |
| non_positive_price | free or zero-price lines |
| duplicate_line | an exact copy of another line on the same sheet |

Before these rules run, each customer ID is tidied into one form: "12345",
" 12345 ", "12345.0" (how a spreadsheet or pandas export often writes it) and
"012345" are all customer 12345, so one customer is never split into two
accounts with half the orders each. The source file has 0 IDs that need this;
it matters when the CSV comes from somewhere else.

Then cancellations are netted. A cancellation is a line whose invoice number
starts with C and whose quantity is negative. It says "take back this many
units of this item", but not which order it reverses. So the cancellation
takes its units back from the same customer's earlier kept lines of the same
item, the most recent order first (an order in the same minute counts as
earlier). That gives three more reasons:

| Reason | What it means |
|---|---|
| cancellation_matched | the cancellation took back units from at least one earlier kept line |
| cancellation_unmatched | there was no earlier kept line of that item for that customer, so nothing changes |
| cancelled_in_full | an order line whose every unit was taken back; it is dropped |

An order line cancelled only in part stays, with its quantity reduced and its
revenue recomputed at its own price. A cancellation bigger than what is left
to take back takes everything that is left; the excess is ignored.

A small example worked by hand: a customer orders 10 of an item, a week later
5 more, and the next day cancels 8. The 8 come off the newest order first: all
5 of the second order (dropped as cancelled_in_full) and 3 of the first, which
stays with 7 units. If the same customer later cancels 4 of an item they never
ordered, that cancellation is unmatched and changes nothing.

The real case that made this necessary: customer 12346 ordered 74,215 units of
one item at GBP 1.04 on 18 January 2011 (GBP 77,183.60) and cancelled all of it
16 minutes later. Counting that order made 12346 the second-largest account at
risk on the call list. Netted, the order disappears, the customer has only two
order days left (2 March and 28 June 2010), and with fewer than 3 order days it
is not scored at all.

The counts of kept lines plus every reason add back to the raw line count, and
the build stops if they do not.

Two invoices from the same customer on the same day are one **order day**, so a
same-day reorder cannot create a gap of 0 days.

## What is in the workbook

| Sheet | What it shows | Excel features |
|---|---|---|
| Notes | Source, licence, cleaning counts, what the data is not | |
| Assumptions | As-of date and overdue threshold (yellow cells you can change) | Named ranges `AsOfDate`, `OverdueThreshold`, `WindowStart` (an `EDATE` formula); data validation on the as-of date and the threshold |
| Call List | One row per scored account, overdue accounts first by revenue, with a synthetic owner | Live formulas: `=AsOfDate-E5`, `=G5/F5`, `=IF(H5>=OverdueThreshold,"OVERDUE","")`, `SUMIFS` over the Data sheet, `COUNTIF` and `SUM` totals; an owner filter (drop-down) with `COUNTIFS` and `SUMIFS` per owner; AutoFilter on every column; OVERDUE rows shaded by conditional formatting |
| Account Lookup | Type or pick a customer ID, see its call-list row (rank, synthetic owner) and its last 12 months | Drop-down list of the call list's IDs (data validation); `XLOOKUP` on the call list; 12 months from `EDATE(WindowStart,0..11)` with `SUMIFS` order days and revenue on Data |
| Summary | Revenue by country and month; the call list by country (accounts, overdue, revenue at risk) | `SUMIFS` and `COUNTIFS` over named ranges; grand total named `SummaryRevenueTotal` |
| Pivot | The same revenue by country and month, as a native pivot table | Pivot cache over the whole Data range, refreshed when the file opens; country in Rows, month in Columns, Sum of Revenue in Values |
| Charts | Revenue by month (line) and revenue at risk by country (bar) | Native Excel charts whose series point at Summary formula cells |
| Backtest | One row per past month-end: how the ratio rule and the 90-day rule did, and a chart of their precision | Counts written by Python; precision, recall and revenue captured as formulas; pooled row with `SUMIFS`; native line chart over the sheet's cells |
| Sensitivity | The backtest at four thresholds and three window lengths, one row each, and three small grids (threshold down, window across) | Counts written by Python; rates as formulas; grids read the table with two-condition `SUMIFS` over named ranges |
| Data | One row per customer per month per country: order days and revenue | Named ranges `DataCustomer`, `DataMonth`, `DataOrderDays`, `DataRevenue`, `DataCountry` |
| Checks | Workbook totals compared with the SQL pipeline, and the pooled backtest rates compared with Python | `PASS` only if they agree to the penny (rates: to 6 decimals), `FAIL` shown in red by conditional formatting; the pivot total is read with `GETPIVOTDATA`; the backtest rates are recomputed with `SUMPRODUCT` |

Python writes only the inputs (the monthly Data rows, each account's last order
date and usual gap, and the country and month labels on the Summary). Everything a reader acts on is a formula, so changing the
threshold to 3.0 in Excel immediately changes which accounts say OVERDUE and the
revenue-at-risk total. The tests do exactly that in LibreOffice and check the
result.

## Sheet-by-sheet map

The table above says what each sheet shows. This one says where each sheet
comes from: which Python module writes it, which cells hold plain values
typed in by Python, and which other sheets its formulas, charts and pivot
table read. The sheets are listed in the order of their tabs. Follow the
"Reads from" column and every number on the Call List leads back to two
sheets: Assumptions (the settings you can change) and Data (the monthly
order rows).

| Sheet | Written by | Plain values Python types in | Reads from |
|---|---|---|---|
| Notes | `workbook.py` | package version, source, licence, cleaning counts, caveats | none |
| Assumptions | `workbook.py` | as-of date, overdue threshold, minimum usual gap, minimum order days | none |
| Call List | `call_list_sheet.py`, owner names from `owners.py` | customer ID, country, order days, last order date, usual gap, synthetic owner | Assumptions, Data |
| Account Lookup | `lookup_sheet.py` | the first customer ID on the call list, in the yellow cell | Assumptions, Call List, Data |
| Summary | `summary_sheet.py` | country names and month labels | Call List, Data |
| Pivot | `pivot.py` (sheet created in `summary_sheet.py`) | a copy of the Data rows inside the pivot cache, refreshed when the file opens | Data |
| Charts | `charts.py` | none: both charts point at Summary cells | Summary |
| Backtest | `backtest_sheet.py` | counts per month-end cutoff from `backtest.py` | none |
| Sensitivity | `sensitivity_sheet.py` | counts per threshold and window from `sensitivity.py` | none |
| Data | `workbook.py` | one row per customer, month and country: order days and revenue | none |
| Checks | `checks_sheet.py` | the totals the SQL pipeline and Python expect | Call List, Summary, Pivot, Backtest, Data |

Backtest and Sensitivity read only their own cells: their counts come from
re-running the pipeline at past cutoffs in Python, not from today's Data
sheet, so changing the threshold on Assumptions does not change them. Data
and Assumptions read nothing, which is why they are the only places a number
enters the book. A test (`test_sheet_map_reads_from_matches_the_workbook` in
`tests/test_architecture.py`) builds the workbook, collects every other sheet
named in each sheet's formulas, named ranges, drop-down lists, chart series
and pivot source, and checks the result equals the "Reads from" column.
Another test checks that a module named in the "Written by" column exists and
holds the sheet's name. `workbook.py` writes Notes, Assumptions and Data
itself and calls the other modules in tab order; the colours, header row and
named-range helper they all use are in `sheetstyle.py`, and the inputs they
all read (`BookInputs`) are in `bookinputs.py`.

The preview page (`preview.py`) reads four of these sheets after LibreOffice
has recalculated them: Call List, Summary, Backtest and Checks.

## Totals by market (the Summary sheet)

A recurring sales report starts with "how much did we sell, where, and when".
The Summary sheet answers it with one formula per cell. For France in March
2011 the cell is

    =SUMIFS(DataRevenue, DataCountry, "France", DataMonth, 2011-03-01)

which reads: add up the Revenue column of the Data sheet on every row whose
country is France and whose month is March 2011. Each row of the table ends in
a total for the country, each column in a total for the month, and the bottom
right cell is the grand total. The Checks sheet compares that grand total with
the same total worked out in SQL straight from the cleaned order lines, so a
country left off the Summary, or a row counted twice, turns the check to FAIL.

The country on the Data sheet is the country printed on the invoice lines, so
revenue counts in the market it was billed to. Twelve customers in the full data
bought from more than one country; in 7 customer-months that happened within the
same month, and those customer-months get one Data row per country. No customer
has two countries on the same day.

The lower table is the call list by country: accounts on the list, how many are
OVERDUE and their revenue at risk, using `COUNTIFS(CallCountry, "France",
CallFlag, "OVERDUE")` and `SUMIFS(CallAtRisk, CallCountry, "France")`. The call
list gives each account one country (the one on most of its lines), so this
table uses that. It moves when the threshold changes, like the rest of the call
list.

A small example worked by hand (synthetic, and a test checks it): customer A in
France orders GBP 20 and GBP 10 in January and GBP 30 in March. Customer B orders
GBP 10 from Germany in January and two GBP 2.50 orders from Belgium in March.

| Country | Jan | Feb | Mar | Total |
|---|---:|---:|---:|---:|
| France | 30.00 | 0.00 | 30.00 | 60.00 |
| Germany | 10.00 | 0.00 | 0.00 | 10.00 |
| Belgium | 0.00 | 0.00 | 5.00 | 5.00 |
| All countries | 40.00 | 0.00 | 35.00 | 75.00 |

February has no orders but still gets a column, so a quiet month shows as 0
instead of disappearing. On the call-list table customer B counts under
Belgium, its main country (two lines against one from Germany).

## The same totals as a pivot table (the Pivot sheet)

The Summary answers the question with formulas someone wrote cell by cell. A
pivot table answers it the way most analysts do it in Excel: Insert >
PivotTable on the Data sheet, drag Country to Rows, Month to Columns and
Revenue to Values (Sum). The Pivot sheet is that pivot table, built by the
code instead of by hand, so it can be filtered, re-sorted, pivoted the other
way round like one made by hand.

A pivot table is not a grid of formulas. Inside the .xlsx file (a zip of XML
files) it is three parts:

| Part | What it holds |
|---|---|
| Pivot cache definition | Where the source is (`Data!A1:E25432` on the full data: the header row and every Data row) and one field per Data column, named after its header. For the grouping fields it lists each distinct value once: 41 countries, 25 months. It is marked "refresh on load". |
| Pivot cache records | A copy of every Data row (25,431). Country and month are stored as positions in those lists, the other columns as numbers. |
| Pivot table definition | Country is the row field, month the column field, "Sum of Revenue (GBP)" the value, and where the table sits on the Pivot sheet. |

"Refresh" means: read the source range again, rebuild the cache, redraw the
table. Because the cache says refresh on load, a spreadsheet program that
supports it rebuilds the pivot from the Data sheet every time the file opens,
so the pivot cannot quietly show older numbers than the Data sheet. The code
also writes the numbers a refreshed pivot would show into the cells, so a
program that does not rebuild pivots still shows them.

Two differences from the Summary are normal for a pivot: a country-month with
no sales is blank rather than 0, and a month with no sales at all has no
column. In the hand example above the pivot has columns for January and March
only, France shows 30.00 and 30.00, Germany 10.00 in January and a blank in
March, Belgium 5.00 in March, and the grand total is 75.00. A test checks
exactly that.

The Checks sheet reads the pivot's grand total with

    =GETPIVOTDATA("Sum of Revenue (GBP)", Pivot!$A$5)

the standard Excel way to pull a number out of a pivot, and compares it with
the SQL total. The tests go further: they unzip the file and check that the
three parts are there and linked to each other, that the source range covers
every Data row, that the field names are the Data headers and that the cached
records add up to the SQL revenue total. Then they empty the pivot cells in a
copy and open it in LibreOffice, which rebuilds the table from the definition;
every rebuilt cell must match SQL.

Not checked yet: opening and refreshing the file in desktop Excel. LibreOffice
handles it, but Excel is stricter about pivot files, and that will only be
claimed once someone has done it by hand (see the next section).

## Where Excel is stricter than LibreOffice

Because the .xlsx is a zip of XML files, some mistakes in it only matter to
Excel. Three examples:

- Every file in the zip must be listed in `[Content_Types].xml`. A copy with
  the pivot table's entry removed opened in LibreOffice with no message and
  every check PASS. Excel requires the entry, and a file that breaks its rules
  gets the "We found a problem with some content" repair prompt.
- XLOOKUP is newer than the 2007 file format, so Excel saves it as
  `_xlfn.XLOOKUP`. Without the prefix Excel shows `#NAME?`. (LibreOffice
  26.8 did the same on a test copy, so this one the formula tests would also
  catch.)
- The workbook, the pivot table and the pivot cache each name the cache by a
  number. If the pivot table says cache 2 and the workbook only lists cache 1,
  the pivot table points at nothing.

`callbook excel-check` unzips the file and checks rules like these without
needing Excel. On the committed workbook it reads 33 parts, 57 named ranges
and 17,466 formulas and finds no problem. The tests also break a copy on
purpose in 23 different ways and check that each break is reported, so a
checker that waved everything through would fail. What it cannot tell you is
how Excel actually behaves when you open the file, refresh the pivot or
change the threshold; `docs/EXCEL_CHECKLIST.md` lists those ten steps, and
none has been done by hand yet.

## Charts (the Charts sheet)

The weekly pack is read at a glance, so two charts sit on their own sheet:

- A line chart of total revenue by month. It plots the "All countries" row of
  the Summary (one point per month, Dec 2009 to Dec 2011 on the full data).
- A horizontal bar chart of revenue at risk by country. It plots the "Revenue
  at risk" column of the Summary's call-list table, countries in the same order
  as the Summary (largest revenue first).

A chart in Excel stores no numbers of its own that matter: each series is a
reference to a range of cells, for example `Summary!$C$47:$AA$47` for the
monthly line on the full data. Those cells are SUMIFS formulas. So when the
threshold goes from 2.0 to 3.0 on Assumptions, the call list flags fewer
accounts, the Summary's revenue at risk falls, and the bars get shorter, with
nothing rebuilt by hand.

By hand, with the small example above (as of 30 April 2011): customer A in
France has gaps of 15 and 39 days, a usual gap of 27, and 56 days since its last
order, so its ratio is 56 / 27 = 2.07. Customer B (Belgium) has gaps of 64 and 8
days, a usual gap of 36, and 33 days since, a ratio of 0.92.

| Threshold | France | Germany | Belgium |
|---:|---:|---:|---:|
| 2.0 | 60.00 | 0.00 | 0.00 |
| 2.1 | 0.00 | 0.00 | 0.00 |
| 0.9 | 60.00 | 0.00 | 15.00 |

The line chart shows 40.00, 0.00 and 35.00 for January to March whatever the
threshold. A test sets each threshold in a copy of the workbook, lets
LibreOffice recalculate it and reads the values LibreOffice stored for each
chart: they are the ones in this table.

Two things to read carefully. The last month on the line runs only to the
as-of date (9 December 2011 on the full data), so its low point is a part month,
not a collapse in sales. And the bars use each account's main country, the line
uses the country on the invoice.

## Account owners (synthetic)

A sales team splits its call book by owner, so each rep calls their own
accounts. The source data has no sales reps, so the workbook makes them up and
says so: the column header, the Account Lookup row and a note on the Notes sheet
all read "Owner (synthetic, not in the source data)".

Each account gets one of five invented names (Ana Brightwater, Bram Oakley,
Cleo Marsh, Dev Hollins, Esme Varga). The choice uses a hash of the customer
ID: a fixed scrambling of the text "owner:" plus the ID into a long number
(SHA-256). The same ID always gives the same number, so a customer keeps the
same owner every week, whatever the date or the order of the list. Take the
first 8 hexadecimal digits of that number, divide by 5 and keep the remainder:
0 is Ana, 1 Bram, 2 Cleo, 3 Dev, 4 Esme.

By hand for customer 16175: the first 8 digits are `9ce6a67d`. Since 16 leaves
1 over when divided by 5, the remainder of a hexadecimal number divided by 5 is
the remainder of the sum of its digits: 9 + 12 + 14 + 6 + 10 + 6 + 7 + 13 = 77,
and 77 leaves 2, so the owner is **Cleo Marsh**.

On the Call List, choose an owner in the yellow "Owner filter" cell to see that
owner's overdue count and revenue at risk; "All" shows the whole list. The
AutoFilter arrow on the owner column hides the other owners' rows.

## Looking up one account (the Account Lookup sheet)

A rep about to call an account wants two things: where it stands on the list,
and what it has been buying lately. Type the customer ID in the yellow cell.

The top half copies the account's row from the Call List with `XLOOKUP`: rank,
country, synthetic owner, usual gap, days since last order, overdue ratio, flag
and revenue in the last 12 months. The cell next to the ID says "on call list"
or "not on call list".

The bottom half is a 12-row month table. The first month is `WindowStart` on
the Assumptions sheet (the as-of month and the 11 before it start there), and
each row below adds one month with `EDATE(WindowStart, n)`, so the last row is
the as-of month. For each month, `SUMIFS` adds up the Data rows with this
customer ID and this month: order days in one column, revenue in the other.
Change the as-of date and the months move with it.

By hand for customer 16029, first on the full-data list. As of 9 December 2011
the window starts on 1 January 2011. The account ordered every month from
January to November (34 order days, GBP 47,347.41), with its biggest month in
October (5 order days, GBP 13,290.24). Its last order was on 1 November:
9 December minus 38 days is 1 November, which is why November shows 1 order day
and December shows 0. The 12 revenue rows add up to GBP 47,347.41, the same as
its "Revenue last 12 months" on the Call List, because both cover the same
window. The tests check every row against a separate DuckDB query.

An ID that is not on the list (for example 99999) shows "not on call list" for
status, rank, country and owner, and 0 in every month. An account that is in
the data but has fewer than 3 order days is also "not on call list", but its
months still show what it bought.

## Guard rails on the inputs

Other people will edit this workbook, and a single wrong value in a yellow cell
changes every flag. Excel's **data validation** refuses some values before they
land, and **conditional formatting** colours a cell by a rule, so the result is
easy to see.

What each yellow cell accepts:

| Cell | Accepts | Why that range | If you type something else |
|---|---|---|---|
| Overdue threshold (Assumptions B4) | A number from 1 to 10 | Below 1, an account is flagged before its usual gap has even passed. Ten times the usual gap is already far longer than any setting the backtest tried (1.5 to 3). | Excel refuses it with a message |
| As-of date (Assumptions B3) | From the build's as-of date to the last day of the month 11 months later; for the committed book, 2011-12-09 to 2012-11-30 | Each account's last order was taken from data that stops at the build date, so an earlier date would give negative days since last order (rebuild with `callbook build --as-of` instead). After the end date the 12-month window no longer reaches any month in the data, so every revenue would be 0. | Excel refuses it with a message |
| Customer ID (Account Lookup B3) | A drop-down of every account on the call list, in call order (overdue first) | Picking from the list avoids typing errors | Excel warns, and **Yes** keeps the ID, because an account left off the call list (fewer than 3 order days) still has a month history worth seeing |

The end date, worked by hand for the committed book: the as-of month is
December 2011. As of 30 November 2012, `WindowStart` is
`EDATE(1 Nov 2012, -11)` = 1 December 2011, so the window still holds the
December 2011 rows. One day later, as of 1 December 2012, it would start on
1 January 2012, after the last month in the data.

What gets coloured:

- **Call List:** every row whose Flag (column I) says OVERDUE is shaded light
  red from column A to column L. The rule is `$I5="OVERDUE"` over `A5:L3158`:
  the `$` fixes the column, so each row looks at its own Flag cell. Because the
  Flag is a formula over the threshold, raising the threshold un-shades rows at
  once. In the committed book the 775 overdue accounts are rows 5 to 779; row
  780 (customer 13807, ratio 1.99) is the first unshaded row.
- **Checks:** any `FAIL` in the Result column, including the "All checks" cell
  at the bottom, turns red and bold. In the committed book all 14 checks and
  the "All checks" cell say PASS, so nothing is red.

The tests read these rules back out of the saved file and check their cells and
formulas. On a three-account book worked by hand (ratios 3.0, 1.5 and 2.0
against a threshold of 2) LibreOffice flags rows 5 and 7 and not row 6, which
are the rows the shading rule picks. LibreOffice also writes the rules back out
unchanged when it saves the file.

Validation checks only what is typed into the cell. Pasting a value over the
cell gets around it, and so does changing a cell from a macro.

## Testing the rule on the past (the backtest)

A rule for who to call should be judged on what it would have said at the
time, then checked against what customers actually did next. The backtest does
that at every month-end from 30 June 2010 to 30 September 2011 (16 cutoffs):

1. **Pretend it is the cutoff day.** Keep only the invoice lines dated on or
   before that day, and clean them again from scratch.
2. **Score.** Work out every account's usual gap and overdue ratio as of that
   day, exactly as the call book does. An account with at least 3 order days
   and a ratio of 2.0 or more is **flagged**.
3. **Look ahead.** Using all the data, check whether the account placed an
   order in the next 90 days (the day after the cutoff up to cutoff + 90). If
   not, it is **non-returning** for that cutoff.

Then it asks whether the ratio rule picks out those accounts better than the
simple rule "no order in 90 days" (see "Ratio rule against the 90-day rule"
below).

### Why the data is cleaned again for every cutoff

Step 1 is the important one. Cleaning nets each cancellation against the
customer's earlier orders. If the whole file were cleaned once and then cut at
the cutoff, a cancellation made in April would already have removed a March
order when "looking" from 31 March. On 31 March nobody could know that, so the
backtest would be using the future. This is called **leakage**: the results
look better or worse than the rule could really have done.

A made-up example (it is one of the tests): a customer orders on 1, 11 and 21
January and again on 25 March, then cancels the 25 March order on 5 April.

| As of 31 March | Cleaned with only lines up to 31 March | Cleaned once with all the data |
|---|---|---|
| Last order | 25 March | 21 January |
| Gaps | 10, 10, 63, usual gap 10 | 10, 10, usual gap 10 |
| Days since last order | 6 | 69 |
| Overdue ratio | 0.6, not flagged | 6.9, flagged |

The left column is what an analyst would have seen. On the real data, cleaning
once would have changed the revenue in the last 12 months of 3,651 account
rows across the 16 cutoffs (by GBP 309,379.54 in total), the last order date or
number of order days of 69, removed 14 accounts entirely and changed 6 flags.

The test that guards this: run the backtest, then add orders and
cancellations dated after the cutoff and run it again. Every account's
numbers and flag at that cutoff must be the same. A second test does the same
with the real extract by deleting every line after a cutoff.

### A small case worked by hand

The made-up cases in this section and the next two were worked by hand
before the floor existed, and several have a usual gap of 10 days. To keep
the arithmetic as shown, their tests set the floor to 0.

The test file builds made-up customers and checks the sets at 31 March 2011
(window 1 April to 29 June: 30 + 31 + 29 = 90 days):

| Customer | Order days up to 31 March | Usual gap | Days since | Ratio | Flagged | Next order | Non-returning |
|---|---|---:|---:|---:|---|---|---|
| 1001 | 9 Feb, 19 Feb, 1 Mar | 10 | 30 | 3.00 | yes | none | yes |
| 1002 | 20 Jan, 19 Feb, 21 Mar | 30 | 10 | 0.33 | no | 20 Apr | no |
| 1003 | 1 Jan, 21 Jan, 10 Feb | 20 | 49 | 2.45 | yes | 29 Jun (last day of the window) | no |
| 1004 | 1 Dec, 15 Jan, 1 Mar | 45 | 30 | 0.67 | no | 30 Jun (one day too late) | yes |
| 1005 | 1 Feb, 1 Mar | 28 | 30 | 1.07 | no, only 2 order days | none | not scored |
| 1007 | 1, 11, 21 Jan, 25 Mar | 10 | 6 | 0.60 | no | none (25 Mar cancelled on 5 Apr) | yes |
| 1008 | 31 Jan, 28 Feb, 31 Mar | 29.5 | 0 | 0.00 | no | none | yes |

Customer 1006 first orders on 10 April, so it is not an account yet on 31
March. Flagged: {1001, 1003}. Non-returning (scored accounts): {1001, 1004,
1007, 1008}. Both: {1001}. An order on the cutoff day itself (1008) is history,
not a return.

The last cutoff, 30 September 2011, has a window that ends on 29 December, but
the data stops on 9 December, so only 70 of its 90 days are seen. Some
accounts counted as non-returning there may have ordered later in December.
The backtest marks that cutoff instead of hiding it.

## Ratio rule against the 90-day rule

### Making the comparison fair

A list of 1,000 names will catch more lost customers than a list of 100,
just by being longer. So both rules get a list of the same length:

1. The **90-day rule** lists every scored account with 90 or more days since
   its last order. Say that is N accounts.
2. The **ratio rule** lists the N scored accounts with the highest overdue
   ratio. (If two have the same ratio, the one quiet for longer goes first.)

Each list is then marked against what happened in the next 90 days:

- **Precision**: of the accounts on the list, how many placed no order. "When
  we call, how often is the customer really slipping away?"
- **Recall**: of all accounts that placed no order, how many were on the list.
  "How many of the lost customers did we reach?"
- **Revenue captured**: the last-12-months revenue of the listed accounts that
  placed no order, as a share of the last-12-months revenue of all accounts
  that placed no order. "How much of the money walking out did we call about?"

### A small case worked by hand

Made-up customers as of 31 March 2011 (one of the tests):

| Customer | Usual gap | Days since last order | Ratio | 12-month revenue | Ordered in next 90 days |
|---|---:|---:|---:|---:|---|
| 2001 | 120 | 90 | 0.75 | 30 | yes |
| 2002 | 150 | 150 | 1.00 | 200 | no |
| 2003 | 10 | 40 | 4.00 | 1,500 | no |
| 2004 | 20 | 60 | 3.00 | 30 | yes |
| 2005 | 30 | 10 | 0.33 | 30 | yes |
| 2006 | 40 | 110 | 2.75 | 150 | no |
| 2008 | 10 | 20 | 2.00 | 60 | no |

(2007 has only two order days, so it is not scored and is on neither list.)

- 90-day list: 2001, 2002, 2006, so N = 3.
- Ratio list, top 3: 2003, 2004, 2006.
- No order: 2002, 2003, 2006, 2008 (4 accounts, revenue 1,910).

| | Ratio rule | 90-day rule |
|---|---|---|
| Listed, no order | 2003, 2006 | 2002, 2006 |
| Precision | 2 / 3 = 66.7% | 2 / 3 = 66.7% |
| Recall | 2 / 4 = 50.0% | 2 / 4 = 50.0% |
| Revenue captured | 1,650 / 1,910 = 86.4% | 350 / 1,910 = 18.3% |

Same hit count, very different money: the ratio rule reached the fast buyer
2003 at 40 days, while the 90-day rule spent a call on 2001, a slow buyer
right on schedule. (With the 14-day floor, 2003's ratio is 40 / 14 = 2.86 and
2008's is 20 / 14 = 1.43. The ratio list's top 3 is the same, so the table
does not change, but 2008 is no longer flagged at 2.0.)

### What the real data says

Over the 15 month-ends whose 90-day window is fully in the data, the lists
held 9,116 account-months in total:

- The **90-day rule was more precise at every one of the 15 cutoffs**: 62.8% of
  its calls were to accounts that then placed no order, against 56.3% for the
  ratio rule. It also reached more of the lost accounts (recall 47.5% against
  42.6%).
- The **ratio rule reached slightly more of the lost revenue**: 42.2% against
  38.4%, and more at 14 of the 15 cutoffs.
- The two lists share 6,917 entries. The 2,199 that only the ratio rule
  lists are mostly frequent buyers who are late by their own standard; 67.1%
  of them ordered again anyway. The ones that did not were larger accounts.

These figures use the 14-day floor. Without it the ratio rule's precision was
55.6% and its revenue captured 41.8%.

So the honest answer is: the 90-day rule is better at finding who has gone
quiet for good; the ratio rule finds big accounts sooner but makes more calls
to customers who would have ordered anyway. A team with few calls to make and
a focus on revenue might still prefer the ratio; a team judged on catching
lost customers should not switch on this evidence.

### Seeing it in the workbook (the Backtest sheet)

The same comparison sits on the Backtest sheet, one row per month-end. Read a
row from left to right:

1. The counts: how many accounts could be scored, how many of them then
   placed no order in the next 90 days, and the list length N that both
   rules get.
2. For each list, how many of its N accounts placed no order (the "hits"),
   and their trailing 12-month revenue.
3. The rates, all formulas: precision = hits / N, recall = hits / all
   accounts with no order, revenue captured = hits' revenue / revenue of all
   accounts with no order.

Take the first row, 2010-06-30. The 90-day list has N = 77 accounts. 31 of
the ratio list's 77 placed no order, so its precision is 31 / 77 = 40.3%; 38
of the 90-day list's 77 did, 38 / 77 = 49.4%. 243 scorable accounts placed
no order, so recall is 31 / 243 = 12.8% against 38 / 243 = 15.6%.

The pooled row adds up the counts of the 15 rows whose window is complete
before dividing: 5,136 / 9,116 = 56.3% for the ratio rule and
5,726 / 9,116 = 62.8% for the 90-day rule. Adding first and then dividing
gives a busy month more weight than a quiet one, which is what a team making
all those calls would feel. The 2011-09-30 row is left out because its
window runs past the end of the data.

The chart under the table draws the two precision columns and the base rate
(the precision of a list picked at random) by month-end. The Checks sheet
works the pooled rates out again with a different formula (`SUMPRODUCT`) and
compares them with the numbers Python computed; all six agree.

## Does the answer depend on the settings? (the Sensitivity sheet)

Two numbers in the backtest were chosen, not found: the threshold (2.0, "call
when an account is twice its usual gap late") and the window (90 days, "it
counts as lost if it does not order within 90 days"). If the conclusion
flipped at 2.5 or at 60 days, it would be a fact about those two numbers,
not about the rule. So `callbook backtest --sensitivity` runs the test again
at every combination of four thresholds (1.5, 2.0, 2.5, 3.0) and three
windows (60, 90, 120 days): 12 runs.

### Keeping the 12 runs fair

- **Same month-ends in every run.** A 120-day window needs 120 days of data
  after the cutoff. The data stops on 9 December 2011, so the last month-end
  that works is 31 July 2011. Every run uses the same 14 month-ends (30 June
  2010 to 31 July 2011), even the 60-day runs that could have used more.
  Otherwise a difference between windows could just be a difference between
  months.
- **Same list length.** A threshold of 1.5 flags more accounts than 3.0, and
  a longer list catches more lost customers just by being longer. So each
  flagged list is compared with a list of the same length made the flat-rule
  way: the accounts with the most days since their last order.

The threshold only decides who gets flagged. It does not change anyone's
usual gap, days since last order or whether they ordered again. So the
package runs the backtest once per window and reads off all four thresholds
from the same scores.

### A small case worked by hand

Seven made-up customers as of 31 March 2011 (one of the tests). The windows
end on 30 May (60 days), 29 June (90) and 29 July (120).

| Customer | Usual gap | Days since last order | Ratio | Next order | No order in 60 / 90 / 120 days |
|---|---:|---:|---:|---|---|
| 4001 | 10 | 30 | 3.00 | none | yes / yes / yes |
| 4002 | 20 | 40 | 2.00 | 15 May | no / no / no |
| 4003 | 40 | 60 | 1.50 | 15 June | yes / no / no |
| 4004 | 30 | 80 | 2.67 | 20 July | yes / yes / no |
| 4005 | 60 | 90 | 1.50 | none | yes / yes / yes |
| 4006 | 100 | 120 | 1.20 | none | yes / yes / yes |
| 4007 | 5 | 5 | 1.00 | 2 April | no / no / no |

Flagged at each threshold, and the longest-silent list of the same length
(4006 has been quiet longest, then 4005, 4004, 4003, 4002):

| Threshold | Flagged | Length | Longest-silent list | Flagged with no order, 60 / 90 / 120 | Longest-silent with no order, 60 / 90 / 120 |
|---:|---|---:|---|---|---|
| 1.5 | 4001, 4002, 4003, 4004, 4005 | 5 | 4006, 4005, 4004, 4003, 4002 | 4 / 3 / 2 | 4 / 3 / 2 |
| 2.0 | 4001, 4002, 4004 | 3 | 4006, 4005, 4004 | 2 / 2 / 1 | 3 / 3 / 2 |
| 2.5 | 4001, 4004 | 2 | 4006, 4005 | 2 / 2 / 1 | 2 / 2 / 2 |
| 3.0 | 4001 | 1 | 4006 | 1 / 1 / 1 | 1 / 1 / 1 |

The list gets shorter as the threshold rises (5, 3, 2, 1) and its length does
not depend on the window; the tests check both. At threshold 2.0 and 90 days,
precision is 2 / 3 = 66.7% for the flagged list against 3 / 3 = 100% for the
longest-silent one. But the flagged list's lost accounts (4001 with GBP 300
and 4004 with GBP 150 in the last 12 months) hold GBP 450 of the GBP 540 that
all four lost accounts hold (83.3%); the longest-silent list holds GBP 240
(44.4%). The real data shows the same pattern, less sharply.

### What the real data says

Across all 12 combinations:

- The longest-silent list was **more precise in every one**, by 4.0 to 6.8
  percentage points.
- The flagged list **captured more of the lost revenue in every one**, by
  3.6 to 9.0 points, and the gap is largest at the highest threshold.
- The window changes the base rate most: 51.4% of accounts placed no order
  in the next 60 days, 41.4% in 90 and 34.4% in 120. So a precision of 55% is
  good with a 120-day window and poor with a 60-day one; always compare it
  with the base rate of the same window.

The answer from the 90-day backtest is not an accident of 2.0 and 90 days:
the ratio rule is a way to reach larger accounts earlier, not a better way to
find who has gone. The grid sits on the Sensitivity sheet; its three small
tables under the main one let you read across a row (one threshold, three
windows) or down a column (one window, four thresholds) and see that the sign
of each gap never changes.

## Choosing the floor

The floor is a third number someone has to choose, so it was chosen the same
way: by testing several on the past. The floor changes only the ratio, not
anyone's days since last order or whether they ordered again, so
`callbook backtest --floors` runs the 90-day backtest once and scores it with
floors of 0, 3, 7, 10, 14, 21 and 28 days. The 90-day list does not depend on
the floor, so N stays 9,116 over the 15 month-ends and the ratio list is
always compared with the same 90-day list.

| Floor (days) | Precision, ratio list | Revenue captured, ratio list |
|---:|---:|---:|
| 0 (no floor) | 55.6% | 41.8% |
| 7 | 55.7% | 41.9% |
| 14 | 56.3% | 42.2% |
| 21 | 57.1% | 41.8% |
| 28 | 57.7% | 41.7% |

(3 and 10 days are in `artifacts/backtest-gap-floor.csv` too.)

Precision rises with every step up, because a high floor ranks fast buyers
more and more by days of silence, which is what the 90-day rule does. Revenue
captured rises up to 14 days and then falls: a floor of 21 or 28 also holds
back ordinary two- and three-week buyers, some of them large. 14 days gives
the most revenue captured and some extra precision, and it did the same with
60-day and 120-day windows. That is why it is the default. The gains are
small (under one percentage point); the floor removes obvious false alarms,
it does not change the overall answer.

On the real call list as of 9 December 2011 the floor takes 13 accounts off
the OVERDUE list and adds none. The largest is customer 14156 from Ireland,
which was first on the list without the floor: it usually orders every 4
days, had been quiet for 9 days (ratio 9 / 4 = 2.25), and is now at
9 / 14 = 0.64. The list falls from 788 accounts and GBP 664,507.49 at risk to
775 accounts and GBP 480,186.03.

## Seeing it without Excel (the preview page)

Not every reviewer has Excel. `callbook preview` makes a web page,
`site/index.html`, that shows four sheets of the committed workbook: the Call
List, the Summary, the Backtest and the Checks. It works like this:

1. LibreOffice opens a copy of the workbook and recalculates every formula,
   exactly as the tests do. The page therefore shows what the formulas give,
   not what Python wrote into the cells.
2. Python reads the four sheets of that recalculated copy, cell by cell, and
   saves them as one JSON file, `site/data.json` (JSON is a plain-text format
   for tables and lists that any program can read).
3. The same JSON is copied into the page itself, and a short piece of plain
   JavaScript turns it into tables. Browsers refuse to let a page read a
   separate file from your own disk, but they do run what is inside the page,
   so a double-click on `site/index.html` is enough: no web server, no
   internet connection.
4. A button on the page downloads the workbook. The link is the relative path
   `../artifacts/reorder-call-book.xlsx`, so it works as long as the `site`
   and `artifacts` folders sit side by side, as they do in the repository.

The yellow note at the top says which settings the flags were calculated
with: threshold 2 times the usual gap, usual gap at least 14 days, as of
2011-12-09. The page is a snapshot. It cannot recalculate; to try another
threshold, open the workbook and change the yellow cell on the Assumptions
sheet.

Checking the page by hand against the account worked above: its first row is
customer 16029, last order 2011-11-01, usual gap 8.0 days, 38 days since the
last order and an overdue ratio of 2.71 (38 / 14, because the 8-day gap is
below the 14-day floor), OVERDUE, GBP 47,347.41 at risk. The line above the
table reads "3,154 scored accounts; 775 OVERDUE; revenue at risk GBP
480,186.03", the same figures as the Call List and the Summary's "All
countries" row.

The tests check that every exported value equals the recalculated cell it
came from, that the call list agrees with the SQL scores, that the JSON in the
page is the same as `data.json`, that the page was made from the committed
workbook (its SHA-256 fingerprint is recorded in the JSON), and that the
download link points at a file that exists. A last test opens the page from
disk in headless Chrome and reads the tables it drew.

The pictures of the page at the top of the README are taken the same way a
reader would see it. A script (`scripts/capture_preview.py`) uses Playwright,
a tool that drives a real Chromium browser without a screen, to open
`site/index.html` from disk. It saves one screenshot, then clicks the links
Call List, "Overdue accounts only", Summary, Backtest and Checks, and saves
one picture per click into a short looping GIF. Nobody edits the pictures.

A picture can go stale: if the workbook is rebuilt, the page changes but an
old screenshot would still show the old numbers. So the script also writes a
small record, `docs/preview-capture.json`, with the fingerprint (SHA-256) of
the page data and of the workbook it photographed, and the text the browser
showed in each picture. A test compares those fingerprints with the current
files and fails if they differ. Another test works out from the page data
what the pictures must say (3,154 accounts, 775 OVERDUE, GBP 480,186.03 at
risk; after the overdue switch, 50 of 775 rows shown) and checks the record
says the same.

## How the formulas are tested without Excel

openpyxl writes formulas but cannot calculate them. The tests open the workbook
in LibreOffice (free) without a screen, let it recalculate every formula, save
the results, and then compare those results with numbers computed separately
in SQL and in plain Python. XLOOKUP needs LibreOffice 24.8 or newer.

## How long it takes, and where the time goes

`callbook bench` runs the whole build five times and keeps the middle time of
each step, so one slow run does not decide the number. On the full data
(1,067,371 order lines, one Apple M3 Ultra) the build takes 23.542 s. Loading,
cleaning and scoring the lines take well under a second (0.616 s together).
The backtest takes 5.594 s and the sensitivity grid 15.294 s, 88.7% of the
total between them: the backtest cleans and scores the data again at each of
16 month-ends, so no future line leaks in, and the grid does that again for
three window lengths. Writing the workbook takes 2.038 s, and almost half of
it (0.987 s) is the pivot table, because a pivot keeps its own copy of all
25,431 Data rows inside the file so Excel can rebuild it without the formulas.

These numbers live in `artifacts/bench.json`. The README table is printed from
that file by the code, and a test fails if the README and the file disagree,
so nobody can tidy a number by hand.

## What this does not tell you

- "No order for twice the usual gap" is a reason to call, not proof the customer
  has left.
- The data is one UK online retailer from 2009 to 2011, mostly wholesale buyers
  of giftware. It is public research data, not any employer's data.
- Which order a cancellation reverses is a choice (the most recent one), not
  a fact in the data. For a customer who bought the same item several times,
  a different choice could move revenue between months.
- The comparison of the two rules has been repeated at thresholds 1.5 to 3.0
  and windows of 60 to 120 days, with the same answer, but on one data set.
  A different business could give a different answer.
- The 14-day floor suits this retailer's buyers. A business whose customers
  normally order daily or monthly would need to run the floor test on its
  own data.
