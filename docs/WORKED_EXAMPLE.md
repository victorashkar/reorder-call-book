# A worked example you can check by hand

This page takes 21 order lines for five made-up customers and follows them all
the way to the call list. Every number below can be checked with a calendar
and a calculator, and every number is also what the code produces:
`tests/test_worked_example.py` runs the same file and compares its results
with the tables on this page.

The lines are synthetic. They are not from the UCI data and not from any
business; they were written to show each step once. They sit in
[`docs/worked_example/orders.csv`](worked_example/orders.csv), in the same
columns `callbook fetch` writes for the real data, so you can open the file in
Excel next to this page or build a call book from it yourself:

    callbook build --source docs/worked_example/orders.csv --out worked-example.xlsx --no-backtest

(`--no-backtest` because five customers are too few to backtest.) For the
ideas behind each step, see [HOW_IT_WORKS.md](HOW_IT_WORKS.md); this page only
does the arithmetic.

## The five customers

| Customer | Country | What the lines show |
|---|---|---|
| 20001 | United Kingdom | orders every 30 days, then goes quiet; also a postage line |
| 20002 | France | orders about twice a year |
| 20003 | United Kingdom | orders every 3 days, with two invoices on one day |
| 20004 | Germany | orders every 14 days, then places a large order and cancels it |
| 20005 | United Kingdom | only two orders |

There is also one line with no customer ID.

## Step 1: drop the lines that are not orders

The file has **21** lines. Four are dropped, each for one reason:

| Line (invoice) | Reason | Why |
|---|---|---|
| 900004, POST, GBP 18.00 | non_product_code | postage is not a product a customer reorders |
| 900018, no customer | missing_customer_id | a line with no customer cannot go on a call list |
| C900015, -100 units | cancellation_matched | the cancellation; it takes back 100 units from 20004's order of 12 April |
| 900014, 100 units | cancelled_in_full | all 100 units of the order were taken back, so the order is dropped |

21 - 4 = **17** kept lines. The kept lines plus the four dropped ones add back
to 21; the build stops if they ever do not.

Revenue of a line is quantity times price. The 17 kept lines add up to
**GBP 1,675.00**:

| Customer | Kept lines | Revenue (GBP) |
|---|---:|---:|
| 20001 | 4 lines of 10 x 10.00 | 400.00 |
| 20002 | 3 lines of 20 x 15.00 | 900.00 |
| 20003 | 5 lines of 5 x 5.00 | 125.00 |
| 20004 | 3 lines of 10 x 5.00 | 150.00 |
| 20005 | 2 lines of 4 x 12.50 | 100.00 |
| Total | 17 | 1,675.00 |

## Step 2: turn invoices into order days

Two invoices from one customer on the same day count as one **order day**.
Customer 20003 has invoices 900007 (10:00) and 900008 (16:00) on 14 June 2011,
so its five invoices make **4** order days: 11, 14, 17 and 20 June. Every other
customer has one invoice per day. That gives 16 order days in all.

## Step 3: pick the as-of date

The call book is scored as of the last order date in the file, **30 June 2011**
(customer 20005's second order). Days since last order are counted to that date.

## Step 4: usual gap, days since last order, overdue ratio

The usual gap is the median of the days between order days. The ratio divides
by the usual gap or the 14-day floor, whichever is larger. The threshold is
2.0. Counting days: from 10 January to 9 February is 21 days left in January
plus 9 in February, 30 days.

**20001.** Order days 10 Jan, 9 Feb, 11 Mar, 10 Apr 2011. Gaps 30, 30, 30;
median **30**. From 10 April to 30 June: 20 + 31 + 30 = **81** days.
81 / 30 = **2.70**, at least 2.0: **OVERDUE**.

**20002.** Order days 15 Jan 2010, 15 Jul 2010, 14 Jan 2011. Gaps: 15 Jan to
15 Jul 2010 is 16 + 28 + 31 + 30 + 31 + 30 + 15 = 181; 15 Jul 2010 to
14 Jan 2011 is 16 + 31 + 30 + 31 + 30 + 31 + 14 = 183. With two gaps the median
is their average, (181 + 183) / 2 = **182**. From 14 January to 30 June:
17 + 28 + 31 + 30 + 31 + 30 = **167** days. 167 / 182 = **0.92**: not overdue.
This customer is quiet, but no quieter than usual.

**20003.** Order days 11, 14, 17, 20 June. Gaps 3, 3, 3; median **3**. That is
below the 14-day floor, so the ratio divides by **14**. From 20 to 30 June:
**10** days. 10 / 14 = **0.71**: not overdue. Without the floor it would be
10 / 3 = 3.33 and flagged after ten quiet days, which is the false alarm the
floor is there to stop.

**20004.** After the cancellation, order days 1, 15, 29 March. Gaps 14, 14;
median **14**, equal to the floor. From 29 March to 30 June: 2 + 30 + 31 + 30
= **93** days. 93 / 14 = **6.64**: **OVERDUE**. Had the cancelled order of
12 April been counted, the last order would look 79 days old instead of 93,
and the account's revenue would have looked GBP 500 larger.

**20005.** Order days 2 May and 30 June: one gap. One gap is not a habit, so a
customer needs at least 3 order days to be scored. 20005 is **not on the call
list**; the Notes sheet counts it as 1 account not scored.

## Step 5: revenue in the last 12 months

The window is the as-of month and the 11 months before it: **1 July 2010 to
30 June 2011**. Only one customer has an order outside it: 20002's order of
15 January 2010 (GBP 300.00) is too old, so 20002's 12-month revenue is
300.00 + 300.00 = **GBP 600.00**, not 900.00. The others' 12-month revenue is
all of their revenue.

An account's **revenue at risk** is its 12-month revenue if it is OVERDUE, and
0 if not.

## Step 6: the call list

OVERDUE accounts come first, largest 12-month revenue first; the rest follow,
most overdue first. 20004 is far more overdue than 20001 but is worth less, so
it is called second.

| Rank | Customer | Order days | Last order | Usual gap | Gap used | Days since | Ratio | Flag | Revenue 12m (GBP) | At risk (GBP) |
|---:|---|---:|---|---:|---:|---:|---:|---|---:|---:|
| 1 | 20001 | 4 | 2011-04-10 | 30 | 30 | 81 | 2.70 | OVERDUE | 400.00 | 400.00 |
| 2 | 20004 | 3 | 2011-03-29 | 14 | 14 | 93 | 6.64 | OVERDUE | 150.00 | 150.00 |
| 3 | 20002 | 3 | 2011-01-14 | 182 | 182 | 167 | 0.92 | | 600.00 | 0.00 |
| 4 | 20003 | 4 | 2011-06-20 | 3 | 14 | 10 | 0.71 | | 125.00 | 0.00 |

The top of the Call List sheet then reads: **2** overdue accounts,
**GBP 550.00** revenue at risk (400.00 + 150.00).

If you change the threshold on the Assumptions sheet from 2 to 3, 20001
(2.70) drops off and only 20004 (6.64) stays: 1 overdue account, GBP 150.00 at
risk. The rank column does not move; it is the order on the day the book was
built.

## Step 7: what the flat 90-day rule would say

The flat rule lists every scored customer with 90 or more days since the last
order: **20002** (167 days) and **20004** (93 days). Compared with the call
list above:

- Both rules list 20004.
- The flat rule misses 20001, whose 81 quiet days are almost three of its
  usual 30-day gaps.
- The flat rule lists 20002, which orders about every six months and is not
  yet late by its own habit.

Five made-up customers prove nothing about which rule is better; they only
show how the two rules disagree. Whether the ratio rule does better on real
customers is what the backtest measures, on 16 month-ends of the real data
(see "Testing the rule on the past" in [HOW_IT_WORKS.md](HOW_IT_WORKS.md)).
