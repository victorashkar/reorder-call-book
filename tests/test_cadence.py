"""Median gap, overdue ratio and trailing revenue, worked by hand on synthetic accounts."""

import datetime as dt
from decimal import Decimal

import pytest

from callbook.cadence import score
from callbook.clean import clean
from conftest import line

AS_OF = dt.date(2011, 4, 1)


def order(cust, day, price=10.0, invoice=None, country="United Kingdom"):
    return line(invoice or f"{cust}{day.replace('-', '')}", "22423", 1,
                f"{day} 10:00:00", price, cust, country)


@pytest.fixture
def cadence(raw_con):
    con = raw_con([
        # 1001: gaps 10, 20, 20 -> median 20. Last 2011-02-20 -> 40 days to 2011-04-01.
        order("1001", "2011-01-01"), order("1001", "2011-01-11"),
        order("1001", "2011-01-31"), order("1001", "2011-02-20"),
        # 1002: a single order -> no gap, not scorable.
        order("1002", "2011-03-01"),
        # 1003: two invoices on 2011-03-01 are one order day; gaps 14, 14 -> median 14.
        order("1003", "2011-03-01", invoice="9001"), order("1003", "2011-03-01", invoice="9002"),
        order("1003", "2011-03-15"), order("1003", "2011-03-29"),
        # 1004: gaps 2, 10, 30, 1 -> sorted 1, 2, 10, 30 -> median (2 + 10) / 2 = 6.
        order("1004", "2011-01-01"), order("1004", "2011-01-03"), order("1004", "2011-01-13"),
        order("1004", "2011-02-12"), order("1004", "2011-02-13"),
        # 1005: an order after the cutoff must be ignored.
        order("1005", "2011-03-01"), order("1005", "2011-03-11"), order("1005", "2011-03-21"),
        order("1005", "2011-05-01", price=999.0),
    ])
    clean(con)
    score(con, as_of=AS_OF, min_orders=3)
    rows = con.execute(
        "SELECT customer_id, orders, median_gap_days, days_since_last, overdue_ratio, "
        "revenue_12m, scorable FROM account_cadence ORDER BY customer_id").fetchall()
    return con, {r[0]: r[1:] for r in rows}


def test_median_gap_and_ratio(cadence):
    _, got = cadence
    assert got["1001"] == (4, 20.0, 40, 2.0, Decimal("40.00"), True)
    assert got["1003"][:4] == (3, 14.0, 3, pytest.approx(3 / 14))
    assert got["1004"][:4] == (5, 6.0, 47, pytest.approx(47 / 6))


def test_single_order_account_is_not_scorable(cadence):
    _, got = cadence
    orders, median, days_since, ratio, _, scorable = got["1002"]
    assert (orders, median, days_since, ratio, scorable) == (1, None, 31, None, False)


def test_same_day_invoices_are_one_order_day(cadence):
    con, got = cadence
    assert got["1003"][0] == 3
    assert con.execute(
        "SELECT invoices FROM order_days WHERE customer_id = '1003' AND order_date = '2011-03-01'"
    ).fetchone()[0] == 2


def test_orders_after_cutoff_are_ignored(cadence):
    _, got = cadence
    # Three orders, 10-day gaps, last 2011-03-21 -> 11 days; the May order (999.00) is unseen.
    assert got["1005"] == (3, 10.0, 11, 1.1, Decimal("30.00"), True)


def test_trailing_12_months_starts_at_first_of_month(raw_con):
    # As of 2011-04-01 the window is 2010-05-01 .. 2011-04-01.
    con = raw_con([
        order("2001", "2010-04-30", price=100.0),
        order("2001", "2010-05-01", price=7.0),
        order("2001", "2011-04-01", price=3.0),
    ])
    clean(con)
    score(con, as_of=AS_OF)
    assert con.execute("SELECT revenue_12m, revenue_all FROM account_cadence").fetchone() == (
        Decimal("10.00"), Decimal("110.00"))


def test_country_is_the_most_common_one(raw_con):
    con = raw_con([
        order("3001", "2011-01-01", country="France", invoice="1"),
        order("3001", "2011-01-02", country="Belgium", invoice="2"),
        order("3001", "2011-01-03", country="Belgium", invoice="3"),
    ])
    clean(con)
    score(con, as_of=AS_OF)
    assert con.execute("SELECT country FROM account_cadence").fetchone()[0] == "Belgium"


def test_account_months_roll_up_order_days(cadence):
    con, _ = cadence
    got = con.execute(
        "SELECT month_start, order_days, revenue FROM account_months "
        "WHERE customer_id = '1001' ORDER BY 1").fetchall()
    assert got == [(dt.date(2011, 1, 1), 3, Decimal("30.00")), (dt.date(2011, 2, 1), 1, Decimal("10.00"))]


def test_real_account_16175_matches_the_hand_calculation_in_how_it_works(extract_con):
    """docs/HOW_IT_WORKS.md works this real account by hand; keep the two in step."""
    clean(extract_con)
    as_of = score(extract_con)
    assert as_of == dt.date(2011, 12, 8)
    gaps = [g for (g,) in extract_con.execute(
        "SELECT date_diff('day', lag(order_date) OVER (ORDER BY order_date), order_date) "
        "FROM order_days WHERE customer_id = '16175' ORDER BY order_date").fetchall()][1:]
    assert gaps == [52, 40, 231, 36, 35, 75]  # sorted: 35 36 40 | 52 75 231 -> median 46
    row = extract_con.execute(
        "SELECT orders, median_gap_days, last_order, days_since_last, overdue_ratio, revenue_12m "
        "FROM account_cadence WHERE customer_id = '16175'").fetchone()
    assert row == (7, 46.0, dt.date(2011, 9, 6), 93, pytest.approx(93 / 46), Decimal("1037.59"))
