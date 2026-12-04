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
gets either "kept" or exactly one reason to drop it, checked in this order:

| Reason | Why it is dropped |
|---|---|
| unparseable | the quantity, date or price is not a number or date |
| sheet_overlap | 1 to 9 December 2010 is in both sheets of the source workbook; the earlier sheet's copy is dropped |
| missing_customer_id | an order with no customer cannot go on a call list |
| cancellation | invoice numbers starting with C reverse an earlier order |
| non_product_code | postage, carriage, discounts, bank charges, fees, manual adjustments, test items, gift vouchers |
| non_positive_quantity | returns not marked as cancellations |
| non_positive_price | free or zero-price lines |
| duplicate_line | an exact copy of another line on the same sheet |

The counts of kept lines plus every reason add back to the raw line count, and
the build stops if they do not.

Two invoices from the same customer on the same day are one **order day**, so a
same-day reorder cannot create a gap of 0 days.

## What is in the workbook

| Sheet | What it shows | Excel features |
|---|---|---|
| Notes | Source, licence, cleaning counts, what the data is not | |
| Assumptions | As-of date and overdue threshold (yellow cells you can change) | Named ranges `AsOfDate`, `OverdueThreshold`, `WindowStart` (an `EDATE` formula) |
| Call List | One row per scored account, overdue accounts first by revenue | Live formulas: `=AsOfDate-E5`, `=G5/F5`, `=IF(H5>=OverdueThreshold,"OVERDUE","")`, `SUMIFS` over the Data sheet, `COUNTIF` and `SUM` totals |
| Account Lookup | Type a customer ID, see its row | `XLOOKUP` on the call list, `SUMIFS` on Data |
| Data | One row per customer per month: order days and revenue | Named ranges `DataCustomer`, `DataMonth`, `DataOrderDays`, `DataRevenue` |
| Checks | Workbook totals compared with the SQL pipeline | `PASS` only if they agree to the penny |

Python writes only the inputs (the monthly Data rows, each account's last order
date and usual gap). Everything a reader acts on is a formula, so changing the
threshold to 3.0 in Excel immediately changes which accounts say OVERDUE and the
revenue-at-risk total. The tests do exactly that in LibreOffice and check the
result.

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
- Revenue is gross: cancellation lines are dropped, not subtracted from the order
  they cancel. One customer (12346) placed a single very large order on
  2011-01-18 that was cancelled the same day, so its revenue is overstated.
  Netting cancellations is planned (docs/ROADMAP.md).
- Whether the ratio rule actually beats the 90-day rule has not been measured
  yet; the backtest that compares them is planned (docs/ROADMAP.md).
