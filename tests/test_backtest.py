"""Backtest at month-end cutoffs: a synthetic case worked by hand, and leakage tests.

All customers in the synthetic case are made up.
"""

import datetime as dt
import random

import pytest

from callbook.backtest import account_sets, month_ends, run_backtest
from callbook.cadence import score
from callbook.clean import clean
from conftest import line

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
    result = run_backtest(con, [CUTOFF])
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
        run_backtest(con, [CUTOFF])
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
    score(con, as_of=CUTOFF)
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
