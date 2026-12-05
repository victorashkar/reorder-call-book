"""Backtest at month-end cutoffs: a synthetic case worked by hand, and leakage tests.

All customers in the synthetic case are made up.
"""

import datetime as dt
import random

import pytest

from decimal import Decimal

from callbook.backtest import (CutoffComparison, RuleScore, account_sets, compare_rules,
                               format_comparison, month_ends, pool, run_backtest)
from callbook.cadence import score
from callbook.clean import clean
from conftest import line

# The hand working (here and in docs/HOW_IT_WORKS.md) predates the usual gap floor and
# uses gaps of 10 days, so these synthetic cases are scored with no floor.
NO_FLOOR = 0
CUTOFF = dt.date(2011, 3, 31)  # window: 2011-04-01 .. 2011-06-29 (30 + 31 + 29 = 90 days)


def order(cust, day, price=10.0, qty=1, invoice=None, stock="22423"):
    return line(invoice or f"{cust}{day.replace('-', '')}", stock, qty,
                f"{day} 10:00:00", price, cust)


def cancel(cust, day, qty, stock="22423"):
    return line(f"C{cust}{day.replace('-', '')}", stock, -qty, f"{day} 11:00:00", 10.0, cust)


# Worked by hand, as of 2011-03-31 with threshold 2.0 and at least 3 order days.
SYNTHETIC = [
    # 1001: gaps 10, 10 -> usual gap 10; last 03-01 -> 30 days; ratio 3.0 -> flagged.
    #       No later order -> no order in the window.
    order("1001", "2011-02-09"), order("1001", "2011-02-19"), order("1001", "2011-03-01"),
    # 1002: gaps 30, 30; last 03-21 -> 10 days; ratio 0.33. Orders again 04-20.
    order("1002", "2011-01-20"), order("1002", "2011-02-19"), order("1002", "2011-03-21"),
    order("1002", "2011-04-20"),
    # 1003: gaps 20, 20; last 02-10 -> 18 + 31 = 49 days; ratio 2.45 -> flagged.
    #       Orders on 06-29, the last day of the window -> returned.
    order("1003", "2011-01-01"), order("1003", "2011-01-21"), order("1003", "2011-02-10"),
    order("1003", "2011-06-29"),
    # 1004: gaps 45, 45; last 03-01 -> 30 days; ratio 0.67. Next order 06-30, one day
    #       after the window -> no order in the window.
    order("1004", "2010-12-01"), order("1004", "2011-01-15"), order("1004", "2011-03-01"),
    order("1004", "2011-06-30"),
    # 1005: two order days -> one gap of 28 days and a ratio of 30 / 28 = 1.07, but too
    #       few order days to be scorable, so never flagged. No later order.
    order("1005", "2011-02-01"), order("1005", "2011-03-01"),
    # 1006: first order after the cutoff -> not an account at the cutoff.
    order("1006", "2011-04-10"), order("1006", "2011-07-15"),
    # 1007: orders 01-01, 01-11, 01-21, 03-25. The 03-25 order is cancelled in full on
    #       04-05, after the cutoff. On the cutoff day it was a real order: gaps 10, 10, 63
    #       -> usual gap 10; last 03-25 -> 6 days; ratio 0.6, not flagged. No later order.
    order("1007", "2011-01-01"), order("1007", "2011-01-11"), order("1007", "2011-01-21"),
    order("1007", "2011-03-25", qty=5, stock="99999"), cancel("1007", "2011-04-05", 5, stock="99999"),
    # 1008: an order on the cutoff day is history, not a return; ratio 0. No later order.
    order("1008", "2011-01-31"), order("1008", "2011-02-28"), order("1008", "2011-03-31"),
]


@pytest.fixture
def synthetic(raw_con):
    con = raw_con([list(r) for r in SYNTHETIC])
    result = run_backtest(con, [CUTOFF], min_gap=NO_FLOOR)
    return con, result


def test_synthetic_case_gives_the_hand_worked_sets(synthetic):
    con, result = synthetic
    got = account_sets(con, CUTOFF)
    assert got["accounts"] == {"1001", "1002", "1003", "1004", "1005", "1007", "1008"}
    assert got["scorable"] == {"1001", "1002", "1003", "1004", "1007", "1008"}
    assert got["flagged"] == {"1001", "1003"}
    assert got["non_returning"] == {"1001", "1004", "1007", "1008"}
    assert got["non_returning_all"] == {"1001", "1004", "1005", "1007", "1008"}
    assert got["flagged"] & got["non_returning"] == {"1001"}

    (r,) = result.cutoffs
    assert (r.window_end, r.window_complete, result.data_end) == (
        dt.date(2011, 6, 29), True, dt.date(2011, 7, 15))
    assert (r.accounts, r.scorable, r.flagged, r.non_returning, r.flagged_non_returning) == (
        7, 6, 2, 4, 1)


def test_synthetic_ratios_match_the_hand_working(synthetic):
    con, _ = synthetic
    got = dict(con.execute(
        "SELECT customer_id, round(overdue_ratio, 4) FROM backtest_accounts").fetchall())
    assert got == {"1001": 3.0, "1002": round(10 / 30, 4), "1003": 2.45,
                   "1004": round(30 / 45, 4), "1005": round(30 / 28, 4), "1007": 0.6, "1008": 0.0}


def test_adding_orders_after_the_cutoff_does_not_change_its_flags(raw_con):
    def scores(rows):
        con = raw_con([list(r) for r in rows])
        run_backtest(con, [CUTOFF], min_gap=NO_FLOOR)
        return con.execute(
            "SELECT customer_id, orders, last_order, median_gap_days, days_since_last, "
            "overdue_ratio, revenue_12m, scorable, flagged FROM backtest_accounts "
            "ORDER BY customer_id").fetchall()

    later = [
        order("1001", "2011-04-02"),                       # flagged account comes back
        order("1003", "2011-04-01", price=500.0),          # big order the next morning
        order("1005", "2011-05-01"),                       # a third order day, too late to count
        order("1009", "2011-04-15"),                       # a brand-new customer
        cancel("1002", "2011-04-01", 1),                   # cancels part of 1002's history
        cancel("1008", "2011-04-03", 1),                   # cancels the cutoff-day order
    ]
    before = scores(SYNTHETIC)
    after = scores(SYNTHETIC + later)
    assert after == before


def test_the_later_cancellation_would_leak_if_cleaned_once(raw_con):
    """Without re-cleaning per cutoff, 1007's cancellation on 04-05 reaches back and
    removes its 03-25 order: last order 01-21, 69 days, ratio 6.9, flagged."""
    con = raw_con([list(r) for r in SYNTHETIC])
    clean(con)  # all the data, including the April cancellation
    score(con, as_of=CUTOFF, min_gap=NO_FLOOR)
    leaked = con.execute(
        "SELECT last_order, days_since_last, overdue_ratio FROM account_cadence "
        "WHERE customer_id = '1007'").fetchone()
    assert leaked == (dt.date(2011, 1, 21), 69, 6.9)


def test_truncating_the_extract_after_each_cutoff_changes_nothing(extract_con):
    """Real data: the flags at each cutoff equal those from the extract with every line
    after that cutoff deleted."""
    cutoffs = month_ends(dt.date(2010, 6, 30), dt.date(2011, 9, 30))
    run_backtest(extract_con, cutoffs)
    query = ("SELECT customer_id, orders, last_order, overdue_ratio, revenue_12m, flagged "
             "FROM backtest_accounts WHERE cutoff = ? ORDER BY customer_id")
    full = {c: extract_con.execute(query, [c]).fetchall() for c in cutoffs}

    extract_con.execute("CREATE TABLE all_raw AS SELECT * FROM raw_lines")
    for c in random.Random(6).sample(cutoffs, 4):
        extract_con.execute(
            "CREATE OR REPLACE TABLE raw_lines AS SELECT * FROM all_raw "
            "WHERE CAST(invoice_date AS TIMESTAMP) < ? + INTERVAL 1 DAY", [c])
        run_backtest(extract_con, [c])
        assert extract_con.execute(query, [c]).fetchall() == full[c], c
        assert full[c], c


def test_month_ends_cover_the_issue_range():
    got = month_ends(dt.date(2010, 6, 30), dt.date(2011, 9, 30))
    assert len(got) == 16
    assert got[0] == dt.date(2010, 6, 30) and got[-1] == dt.date(2011, 9, 30)
    assert dt.date(2011, 2, 28) in got and dt.date(2010, 12, 31) in got


def test_window_past_the_data_is_marked_incomplete(synthetic):
    con, _ = synthetic
    result = run_backtest(con, [dt.date(2011, 4, 30), dt.date(2011, 5, 31)])
    # Data ends 2011-07-15. 04-30 + 90 = 07-29 and 05-31 + 90 = 08-29 both run past it.
    assert [r.window_complete for r in result.cutoffs] == [False, False]
    result = run_backtest(con, [CUTOFF], window_days=30)
    assert result.cutoffs[0].window_end == dt.date(2011, 4, 30)
    # 30-day window: 1002 (04-20) returns; 1003 (06-29) now does not.
    assert account_sets(con, CUTOFF)["non_returning"] == {"1001", "1003", "1004", "1007", "1008"}


def test_backtest_leaves_raw_lines_and_clean_lines_whole(synthetic):
    con, _ = synthetic
    assert con.execute("SELECT count(*) FROM raw_lines").fetchone()[0] == len(SYNTHETIC)
    assert con.execute("SELECT max(order_date) FROM clean_lines").fetchone()[0] == dt.date(2011, 7, 15)


# Rule comparison, worked by hand as of 2011-03-31 (window 2011-04-01 .. 2011-06-29).
# Trailing 12 months = 2010-04-01 .. 2011-03-31. Every customer here is made up.
COMPARE = [
    # 2001: gaps 120, 120 -> ratio 90 / 120 = 0.75; 90 days quiet. Returns 04-30.
    order("2001", "2010-05-05"), order("2001", "2010-09-02"), order("2001", "2010-12-31"),
    order("2001", "2011-04-30"),
    # 2002: gaps 150, 150 -> 150 days, ratio 1.0. No later order. 12-month revenue
    #       100 + 100 = 200 (the 2010-01-05 order is older than 12 months).
    order("2002", "2010-01-05", 100.0), order("2002", "2010-06-04", 100.0),
    order("2002", "2010-11-01", 100.0),
    # 2003: gaps 10, 10 -> 40 days, ratio 4.0. No later order. Revenue 1,500.
    order("2003", "2011-01-30", 500.0), order("2003", "2011-02-09", 500.0),
    order("2003", "2011-02-19", 500.0),
    # 2004: gaps 20, 20 -> 60 days, ratio 3.0. Returns 05-01.
    order("2004", "2010-12-21"), order("2004", "2011-01-10"), order("2004", "2011-01-30"),
    order("2004", "2011-05-01"),
    # 2005: gaps 30, 30 -> 10 days, ratio 0.33. Returns 04-20; its 07-15 order makes the
    #       data run past the window, so the window is complete.
    order("2005", "2011-01-20"), order("2005", "2011-02-19"), order("2005", "2011-03-21"),
    order("2005", "2011-04-20"), order("2005", "2011-07-15"),
    # 2006: gaps 40, 40 -> 110 days, ratio 2.75. No later order. Revenue 150.
    order("2006", "2010-09-22", 50.0), order("2006", "2010-11-01", 50.0),
    order("2006", "2010-12-11", 50.0),
    # 2007: two order days, not scorable: on neither list and not counted as non-returning.
    order("2007", "2010-06-01"), order("2007", "2010-07-01"),
    # 2008: gaps 10, 10 -> 20 days, ratio 2.0. No later order. Revenue 60.
    order("2008", "2011-02-19", 20.0), order("2008", "2011-03-01", 20.0),
    order("2008", "2011-03-11", 20.0),
]


def test_rule_comparison_matches_the_hand_working(raw_con):
    """Flat list (90+ days): 2001 (90), 2002 (150), 2006 (110) -> N = 3.
    Cadence top 3 by ratio: 2003 (4.0), 2004 (3.0), 2006 (2.75).
    Non-returning scorable: 2002, 2003, 2006, 2008 (4 of 7), revenue 200+1500+150+60 = 1,910.
    Cadence hits 2003, 2006: precision 2/3, recall 2/4, revenue 1,650 / 1,910.
    Flat hits 2002, 2006: precision 2/3, recall 2/4, revenue 350 / 1,910."""
    con = raw_con([list(r) for r in COMPARE])
    result = run_backtest(con, [CUTOFF], min_gap=NO_FLOOR)
    (c,) = compare_rules(con, result)

    assert (c.cutoff, c.window_complete, c.scorable, c.non_returning) == (CUTOFF, True, 7, 4)
    assert c.revenue_non_returning == Decimal("1910.00")
    assert c.cadence == RuleScore(3, 2, Decimal("1650.00"))
    assert c.flat == RuleScore(3, 2, Decimal("350.00"))
    assert c.shared == RuleScore(1, 1, Decimal("150.00"))  # 2006 is on both lists
    assert c.cadence.precision() == c.flat.precision() == pytest.approx(2 / 3)
    assert c.recall(c.cadence) == c.recall(c.flat) == 0.5
    assert c.revenue_share(c.cadence) == pytest.approx(1650 / 1910)
    assert c.revenue_share(c.flat) == pytest.approx(350 / 1910)

    # A 100-day flat rule lists only 2002 (150) and 2006 (110) -> N = 2; cadence top 2 = 2003, 2004.
    (c,) = compare_rules(con, result, flat_days=100)
    assert c.flat == RuleScore(2, 2, Decimal("350.00"))
    assert c.cadence == RuleScore(2, 1, Decimal("1500.00"))
    assert c.shared == RuleScore(0, 0, 0)

    text = format_comparison(compare_rules(con, result))
    row = next(l for l in text.splitlines() if l.startswith("2011-03-31"))
    assert row.split() == ["2011-03-31", "3", "1", "4", "57.1%", "66.7%", "66.7%", "50.0%", "50.0%",
                           "86.4%", "18.3%"]


def test_cadence_list_breaks_ties_by_days_then_revenue_then_id(raw_con):
    """Three made-up accounts with ratio 2.0 and one flat-rule account: N = 1."""
    rows = [
        # 3001: gaps 45, 45 -> 90 days, ratio 2.0, revenue 30; on the flat list.
        order("3001", "2010-10-02"), order("3001", "2010-11-16"), order("3001", "2010-12-31"),
        # 3002 and 3003: gaps 30, 30 -> 60 days, ratio 2.0; 3003 has more revenue.
        order("3002", "2010-12-01"), order("3002", "2010-12-31"), order("3002", "2011-01-30"),
        order("3003", "2010-12-01", 9.0), order("3003", "2010-12-31", 9.0),
        order("3003", "2011-01-30", 9.0),
    ]
    con = raw_con([list(r) for r in rows])
    result = run_backtest(con, [CUTOFF], min_gap=NO_FLOOR)
    got = con.execute("SELECT customer_id, days_since_last, overdue_ratio FROM backtest_accounts "
                      "ORDER BY customer_id").fetchall()
    assert got == [("3001", 90, 2.0), ("3002", 60, 2.0), ("3003", 60, 2.0)]
    (c,) = compare_rules(con, result)
    # Ratios tie; 3001 has the longest silence, so it heads the cadence list too.
    assert c.cadence == c.flat == RuleScore(1, 1, Decimal("30.00"))
    (c,) = compare_rules(con, result, flat_days=60)
    # N = 3: everyone is on both lists.
    assert c.cadence.listed == c.flat.listed == 3


def test_no_account_past_the_flat_rule_gives_an_empty_list(synthetic):
    con, result = synthetic
    (c,) = compare_rules(con, result)
    # Longest silence in the first fixture is 49 days (1003).
    assert c.flat.listed == c.cadence.listed == 0
    assert c.cadence.precision() is None and c.recall(c.cadence) == 0


def test_pooling_adds_counts_and_skips_incomplete_windows():
    def cut(day, complete, scorable, lost, rev, cad, flat, shared=(1, 1, Decimal("5"))):
        return CutoffComparison(dt.date(2011, 1, day), complete, scorable, lost, Decimal(rev),
                                RuleScore(*cad), RuleScore(*flat), RuleScore(*shared))

    pooled = pool([
        cut(1, True, 10, 4, "100", (2, 1, Decimal("60")), (2, 2, Decimal("30"))),
        cut(2, True, 20, 6, "300", (5, 3, Decimal("90")), (5, 1, Decimal("200"))),
        cut(3, False, 99, 99, "999", (9, 9, Decimal("999")), (9, 9, Decimal("999"))),
    ])
    assert (pooled.scorable, pooled.non_returning, pooled.revenue_non_returning) == (30, 10, 400)
    assert pooled.cadence == RuleScore(7, 4, Decimal("150"))
    assert pooled.flat == RuleScore(7, 3, Decimal("230"))
    assert pooled.shared == RuleScore(2, 2, Decimal("10"))
    # Pooled precision is 4 / 7, not the mean of 1/2 and 3/5.
    assert pooled.cadence.precision() == pytest.approx(4 / 7)
    assert pooled.recall(pooled.flat) == pytest.approx(3 / 10)
    assert pooled.revenue_share(pooled.cadence) == pytest.approx(150 / 400)
    assert pool([cut(3, False, 1, 1, "1", (1, 1, 1), (1, 1, 1))]) is None
