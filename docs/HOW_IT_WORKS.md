# How it works

This page explains the call book in plain terms, with one real account worked
by hand. You need nothing beyond school arithmetic and basic Excel.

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

If the ratio is at or above the threshold on the Assumptions sheet (2.0 to start
with: twice the usual gap), the customer is flagged OVERDUE.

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
in `tests/test_cadence.py`) checks the code gets exactly these numbers.

## What happens to the raw data first

The raw file has 1,067,371 invoice lines. Before anything is counted, each line
gets either "kept" or exactly one reason to drop it. First, each line is
checked against these rules in this order:

| Reason | Why it is dropped |
|---|---|
| unparseable | the quantity, date or price is not a number or date |
| sheet_overlap | 1 to 9 December 2010 is in both sheets of the source workbook; the earlier sheet's copy is dropped |
| missing_customer_id | an order with no customer cannot go on a call list |
| non_product_code | postage, carriage, discounts, bank charges, fees, manual adjustments, test items, gift vouchers (cancelled ones too) |
| duplicate_line (cancellations) | an exact copy of a cancellation line, so it cannot cancel twice |
| non_positive_quantity | returns not marked as cancellations |
| non_positive_price | free or zero-price lines |
| duplicate_line | an exact copy of another line on the same sheet |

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
| Assumptions | As-of date and overdue threshold (yellow cells you can change) | Named ranges `AsOfDate`, `OverdueThreshold`, `WindowStart` (an `EDATE` formula) |
| Call List | One row per scored account, overdue accounts first by revenue, with a synthetic owner | Live formulas: `=AsOfDate-E5`, `=G5/F5`, `=IF(H5>=OverdueThreshold,"OVERDUE","")`, `SUMIFS` over the Data sheet, `COUNTIF` and `SUM` totals; an owner filter (drop-down) with `COUNTIFS` and `SUMIFS` per owner; AutoFilter on every column |
| Account Lookup | Type a customer ID, see its row, including its synthetic owner | `XLOOKUP` on the call list, `SUMIFS` on Data |
| Summary | Revenue by country and month; the call list by country (accounts, overdue, revenue at risk) | `SUMIFS` and `COUNTIFS` over named ranges; grand total named `SummaryRevenueTotal` |
| Pivot | The same revenue by country and month, as a native pivot table | Pivot cache over the whole Data range, refreshed when the file opens; country in Rows, month in Columns, Sum of Revenue in Values |
| Charts | Revenue by month (line) and revenue at risk by country (bar) | Native Excel charts whose series point at Summary formula cells |
| Data | One row per customer per month per country: order days and revenue | Named ranges `DataCustomer`, `DataMonth`, `DataOrderDays`, `DataRevenue`, `DataCountry` |
| Checks | Workbook totals compared with the SQL pipeline | `PASS` only if they agree to the penny; the pivot total is read with `GETPIVOTDATA` |

Python writes only the inputs (the monthly Data rows, each account's last order
date and usual gap, and the country and month labels on the Summary). Everything a reader acts on is a formula, so changing the
threshold to 3.0 in Excel immediately changes which accounts say OVERDUE and the
revenue-at-risk total. The tests do exactly that in LibreOffice and check the
result.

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
claimed once someone has done it by hand.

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

## How the formulas are tested without Excel

openpyxl writes formulas but cannot calculate them. The tests open the workbook
in LibreOffice (free) without a screen, let it recalculate every formula, save
the results, and then compare those results with numbers computed separately
in SQL and in plain Python. XLOOKUP needs LibreOffice 24.8 or newer.

## What this does not tell you

- "No order for twice the usual gap" is a reason to call, not proof the customer
  has left.
- The data is one UK online retailer from 2009 to 2011, mostly wholesale buyers
  of giftware. It is public research data, not any employer's data.
- Which order a cancellation reverses is a choice (the most recent one), not
  a fact in the data. For a customer who bought the same item several times,
  a different choice could move revenue between months.
- Whether the ratio rule actually beats the 90-day rule has not been measured
  yet; the backtest that compares them is planned (docs/ROADMAP.md).
