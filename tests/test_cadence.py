"""Median gap, overdue ratio and trailing revenue, worked by hand on synthetic accounts."""

import datetime as dt
from decimal import Decimal

import pytest

from callbook.cadence import DEFAULT_MIN_GAP, score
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
    # The default floor is 14 days: 1001 (median 20) is above it, 1003 (median 14) is
    # at it, 1004 (median 6) is below it and is divided by 14, not 6.
    _, got = cadence
    assert got["1001"] == (4, 20.0, 40, 2.0, Decimal("40.00"), True)
    assert got["1003"][:4] == (3, 14.0, 3, pytest.approx(3 / 14))
    assert got["1004"][:4] == (5, 6.0, 47, pytest.approx(47 / 14))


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
    # The median of 10 is below the 14-day floor, so the ratio is 11 / 14.
    assert got["1005"] == (3, 10.0, 11, pytest.approx(11 / 14), Decimal("30.00"), True)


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


# --- The floor on the usual gap ------------------------------------------------------
# As of 2011-04-01, threshold 2.0, worked by hand:
#
# | Account | Order days                   | Median gap | Days since | No floor     | Floor 14      |
# |---------|------------------------------|-----------:|-----------:|--------------|---------------|
# | 6001    | 03-15, 03-18, 03-21, 03-24   |  3 (below) |  8         | 8/3 = 2.67 F | 8/14 = 0.57   |
# | 6002    | 01-30, 02-02, 02-05          |  3 (below) | 55         | 55/3 = 18.3 F| 55/14 = 3.93 F|
# | 6003    | 02-04, 02-18, 03-04          | 14 (at)    | 28         | 28/14 = 2.0 F| 28/14 = 2.0 F |
# | 6004    | 01-21, 02-10, 03-02          | 20 (above) | 30         | 30/20 = 1.5  | 30/20 = 1.5   |
# | 6005    | 02-25, 03-07, 03-17          | 10 (below) | 15         | 15/10 = 1.5  | 15/14 = 1.07  |
#
# F = flagged (ratio >= 2.0). The floor unflags 6001, a 3-day buyer quiet for 8 days,
# but not 6002, a 3-day buyer quiet for 55 days.
FLOOR_CASE = {
    "6001": ["2011-03-15", "2011-03-18", "2011-03-21", "2011-03-24"],
    "6002": ["2011-01-30", "2011-02-02", "2011-02-05"],
    "6003": ["2011-02-04", "2011-02-18", "2011-03-04"],
    "6004": ["2011-01-21", "2011-02-10", "2011-03-02"],
    "6005": ["2011-02-25", "2011-03-07", "2011-03-17"],
}


def _floor_scores(raw_con, **kw):
    con = raw_con([order(c, d) for c, days in FLOOR_CASE.items() for d in days])
    clean(con)
    score(con, as_of=AS_OF, **kw)
    return {c: (m, used, days, ratio) for c, m, used, days, ratio in con.execute(
        "SELECT customer_id, median_gap_days, gap_used_days, days_since_last, overdue_ratio "
        "FROM account_cadence ORDER BY customer_id").fetchall()}


def test_default_floor_is_14_days():
    assert DEFAULT_MIN_GAP == 14


def test_floor_at_below_and_above(raw_con):
    got = _floor_scores(raw_con)  # default floor, 14 days
    assert got["6001"] == (3.0, 14.0, 8, pytest.approx(8 / 14))        # below: floored
    assert got["6002"] == (3.0, 14.0, 55, pytest.approx(55 / 14))      # below: floored, still late
    assert got["6003"] == (14.0, 14.0, 28, 2.0)                        # at the floor: unchanged
    assert got["6004"] == (20.0, 20.0, 30, 1.5)                        # above: unchanged
    assert got["6005"] == (10.0, 14.0, 15, pytest.approx(15 / 14))
    assert {c for c, (*_, r) in got.items() if r >= 2.0} == {"6002", "6003"}


def test_no_floor_divides_by_the_median(raw_con):
    got = _floor_scores(raw_con, min_gap=0)
    assert {c: (used, round(r, 4)) for c, (_, used, _, r) in got.items()} == {
        "6001": (3.0, round(8 / 3, 4)), "6002": (3.0, round(55 / 3, 4)), "6003": (14.0, 2.0),
        "6004": (20.0, 1.5), "6005": (10.0, 1.5)}
    assert {c for c, (*_, r) in got.items() if r >= 2.0} == {"6001", "6002", "6003"}


def test_a_higher_floor_only_lowers_ratios(raw_con):
    got = _floor_scores(raw_con, min_gap=21)
    # 6004's median of 20 is now below the floor too: 30 / 21.
    assert got["6004"] == (20.0, 21.0, 30, pytest.approx(30 / 21))
    assert got["6003"][3] == pytest.approx(28 / 21)
    assert {c for c, (*_, r) in got.items() if r >= 2.0} == {"6002"}


def test_floor_leaves_unscorable_accounts_without_a_ratio(raw_con):
    con = raw_con([order("7001", "2011-03-01")])
    clean(con)
    score(con, as_of=AS_OF)
    assert con.execute("SELECT median_gap_days, gap_used_days, overdue_ratio, scorable "
                       "FROM account_cadence").fetchone() == (None, None, None, False)


def test_negative_floor_is_rejected(raw_con):
    con = raw_con([order("7001", "2011-03-01")])
    clean(con)
    with pytest.raises(ValueError, match="min_gap"):
        score(con, as_of=AS_OF, min_gap=-1)


def test_score_with_no_kept_lines_raises_a_clear_error(raw_con):
    con = raw_con([order("", "2011-03-01")])  # no customer ID: dropped
    clean(con)
    with pytest.raises(ValueError, match="no kept order lines"):
        score(con)
