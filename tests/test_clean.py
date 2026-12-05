"""Cleaning rules on hand-made synthetic lines, then reconciliation on the real extract."""

from decimal import Decimal

import pytest

from callbook.clean import REASONS, clean
from callbook.sqlrun import connect, load_raw_csv
from conftest import REPO, line

RAW_CSV = REPO / "data" / "raw" / "online_retail_ii.csv"

D = "2011-03-01 10:00:00"


def reasons(con):
    return dict(con.execute(
        "SELECT invoice || '/' || stock_code || '/' || source_row, exclusion_reason "
        "FROM classified_lines").fetchall())


def test_each_rule_on_one_line(raw_con):
    con = raw_con([
        line("500", "85123A", 6, D, 2.55, "1001", row=2),            # kept
        line("C501", "21212", -6, D, 0.55, "1001", row=3),           # cancellation, nothing to net
        line("502", "85123A", 6, D, 2.55, "", row=4),                # no customer
        line("503", "POST", 1, D, 18.00, "1001", row=5),             # postage
        line("504", "gift_0001_20", 1, D, 20.00, "1001", row=6),     # gift voucher
        line("505", "22423", -3, D, 12.75, "1001", row=7),           # return without C
        line("506", "22423", 3, D, 0, "1001", row=8),                # free line
        line("500", "85123A", 6, D, 2.55, "1001", row=9),            # copy of row 2
        line("507", "22423", "x", D, 1.00, "1001", row=10),          # bad quantity
    ])
    report = clean(con)
    assert reasons(con) == {
        "500/85123A/2": None,
        "C501/21212/3": "cancellation_unmatched",
        "502/85123A/4": "missing_customer_id",
        "503/POST/5": "non_product_code",
        "504/gift_0001_20/6": "non_product_code",
        "505/22423/7": "non_positive_quantity",
        "506/22423/8": "non_positive_price",
        "500/85123A/9": "duplicate_line",
        "507/22423/10": "unparseable",
    }
    assert report.raw_rows == 9 and report.kept_rows == 1 and report.reconciles
    # 6 x 2.55 = 15.30
    assert con.execute("SELECT revenue FROM clean_lines").fetchone()[0] == Decimal("15.30")


def test_first_rule_wins(raw_con):
    # A cancelled postage line with no customer counts once, as missing_customer_id.
    con = raw_con([line("C600", "POST", -1, D, 18.0, "", row=2)])
    report = clean(con)
    assert report.excluded["missing_customer_id"] == 1
    assert sum(report.excluded.values()) == 1


def test_sheet_overlap_drops_the_earlier_sheets_copy(raw_con):
    con = raw_con([
        line("700", "22423", 1, "2010-11-30 09:00:00", 5.0, "1001", sheet="Year 2009-2010", row=2),
        line("701", "22423", 1, "2010-12-02 09:00:00", 5.0, "1001", sheet="Year 2009-2010", row=3),
        line("701", "22423", 1, "2010-12-02 09:00:00", 5.0, "1001", sheet="Year 2010-2011", row=2),
    ])
    clean(con)
    got = con.execute(
        "SELECT invoice, source_sheet, exclusion_reason FROM classified_lines ORDER BY 1, 2"
    ).fetchall()
    assert got == [
        ("700", "Year 2009-2010", None),
        ("701", "Year 2009-2010", "sheet_overlap"),
        ("701", "Year 2010-2011", None),
    ]


def test_revenue_rounds_each_line_to_the_penny(raw_con):
    # 7 x 0.145 = 1.015 -> 1.02 (half away from zero); 3 x 0.001 = 0.003 -> 0.00
    con = raw_con([
        line("800", "22423", 7, D, 0.145, "1001", row=2),
        line("801", "PADS", 3, D, 0.001, "1001", row=3),
    ])
    clean(con)
    got = con.execute("SELECT invoice, revenue FROM clean_lines ORDER BY 1").fetchall()
    assert got == [("800", Decimal("1.02")), ("801", Decimal("0.00"))]


def test_real_extract_reconciles(extract_con):
    report = clean(extract_con)
    assert report.raw_rows == 18905
    assert report.reconciles
    assert set(report.excluded) == set(REASONS)
    # The extract contains every kind of line the rules target.
    for reason in ("sheet_overlap", "missing_customer_id", "non_product_code",
                   "cancellation_matched", "cancellation_unmatched", "cancelled_in_full"):
        assert report.excluded[reason] > 0, reason


# --- Netting cancellations. All lines below are synthetic, worked by hand. ---

def outcome(con):
    """invoice/stock -> (exclusion reason, quantity left after cancellations, revenue)."""
    rows = con.execute(
        "SELECT c.invoice || '/' || c.stock_code, c.exclusion_reason, "
        "       k.quantity, k.revenue "
        "FROM classified_lines c LEFT JOIN clean_lines k USING (source_sheet, source_row)"
    ).fetchall()
    return {key: (reason, qty, rev) for key, reason, qty, rev in rows}


def test_full_cancel_removes_the_order(raw_con):
    # Shaped like customer 12346: one order cancelled in full 16 minutes later.
    con = raw_con([
        line("900", "23166", 120, "2011-01-18 10:01:00", 1.04, "2001"),
        line("C901", "23166", -120, "2011-01-18 10:17:00", 1.04, "2001"),
    ])
    report = clean(con)
    assert outcome(con) == {
        "900/23166": ("cancelled_in_full", None, None),
        "C901/23166": ("cancellation_matched", None, None),
    }
    assert report.kept_rows == 0 and report.reconciles
    # No kept line, so no order day and no revenue for the customer.
    assert con.execute("SELECT count(*) FROM clean_lines").fetchone()[0] == 0


def test_partial_cancel_reduces_quantity_and_revenue(raw_con):
    # 24 ordered at 2.10, 10 cancelled next day: 14 x 2.10 = 29.40 left.
    con = raw_con([
        line("910", "22423", 24, "2011-03-01 09:00:00", 2.10, "2002"),
        line("C911", "22423", -10, "2011-03-02 11:00:00", 2.10, "2002"),
    ])
    report = clean(con)
    assert outcome(con) == {
        "910/22423": (None, 14, Decimal("29.40")),
        "C911/22423": ("cancellation_matched", None, None),
    }
    assert report.kept_rows == 1 and report.reconciles
    assert con.execute(
        "SELECT ordered_quantity, cancelled_quantity FROM clean_lines").fetchone() == (24, 10)


def test_cancel_with_no_earlier_order_is_unmatched(raw_con):
    # The customer's only order of this item comes after the cancellation, and
    # another customer's earlier order of the same item is not theirs to cancel.
    con = raw_con([
        line("920", "85099B", 10, "2011-04-01 09:00:00", 1.95, "2999"),
        line("C921", "85099B", -10, "2011-04-02 09:00:00", 1.95, "2003"),
        line("922", "85099B", 10, "2011-04-03 09:00:00", 1.95, "2003"),
    ])
    report = clean(con)
    assert outcome(con) == {
        "920/85099B": (None, 10, Decimal("19.50")),
        "C921/85099B": ("cancellation_unmatched", None, None),
        "922/85099B": (None, 10, Decimal("19.50")),
    }
    assert report.excluded["cancellation_unmatched"] == 1
    assert report.excluded["cancellation_matched"] == 0
    assert report.kept_rows == 2 and report.reconciles


def test_cancel_takes_from_the_most_recent_order_first(raw_con):
    # Orders of 10 then 5; a cancel of 8 takes all 5 from the later order and
    # 3 from the earlier one. Then an order of 3 and a cancel of 4: 3 from the
    # newest order, 1 more from the first order (7 - 1 = 6 left).
    con = raw_con([
        line("930", "21212", 10, "2011-05-01 09:00:00", 0.55, "2004"),
        line("931", "21212", 5, "2011-05-08 09:00:00", 0.55, "2004"),
        line("C932", "21212", -8, "2011-05-09 09:00:00", 0.55, "2004"),
        line("933", "21212", 3, "2011-05-20 09:00:00", 0.55, "2004"),
        line("C934", "21212", -4, "2011-05-21 09:00:00", 0.55, "2004"),
    ])
    report = clean(con)
    assert outcome(con) == {
        "930/21212": (None, 6, Decimal("3.30")),
        "931/21212": ("cancelled_in_full", None, None),
        "C932/21212": ("cancellation_matched", None, None),
        "933/21212": ("cancelled_in_full", None, None),
        "C934/21212": ("cancellation_matched", None, None),
    }
    assert report.reconciles


def test_cancel_larger_than_the_order_keeps_the_excess_unmatched(raw_con):
    # 6 ordered, 10 cancelled: the 6 are taken back, 4 had no order to reverse.
    con = raw_con([
        line("940", "22197", 6, "2011-06-01 09:00:00", 0.85, "2005"),
        line("C941", "22197", -10, "2011-06-01 09:30:00", 0.85, "2005"),
    ])
    clean(con)
    assert outcome(con)["940/22197"] == ("cancelled_in_full", None, None)
    assert con.execute(
        "SELECT exclusion_reason, unmatched_quantity FROM classified_lines "
        "WHERE invoice = 'C941'").fetchone() == ("cancellation_matched", 4)


def test_same_minute_cancel_matches_and_copies_do_not_cancel_twice(raw_con):
    # A cancel stamped the same minute as its order still reverses it. An exact
    # copy of the cancel line is a duplicate and takes nothing back. A cancelled
    # postage line is a non-product line, not a cancellation.
    con = raw_con([
        line("950", "84879", 16, "2011-07-01 09:00:00", 1.69, "2006", row=2),
        line("C951", "84879", -8, "2011-07-01 09:00:00", 1.69, "2006", row=3),
        line("C951", "84879", -8, "2011-07-01 09:00:00", 1.69, "2006", row=4),
        line("C952", "POST", -1, "2011-07-01 09:00:00", 18.00, "2006", row=5),
    ])
    report = clean(con)
    assert reasons(con) == {
        "950/84879/2": None,
        "C951/84879/3": "cancellation_matched",
        "C951/84879/4": "duplicate_line",
        "C952/POST/5": "non_product_code",
    }
    assert con.execute("SELECT quantity FROM clean_lines").fetchone()[0] == 8
    assert report.reconciles


def _net_by_hand(rows):
    """Independent netting in plain Python: a pile per customer and item, last in first out."""
    events = sorted(rows, key=lambda r: (r["cust"], r["stock"], r["ts"], r["cancel"],
                                         r["sheet"], r["row"]))
    left, piles = {}, {}
    for r in events:
        pile = piles.setdefault((r["cust"], r["stock"]), [])
        if not r["cancel"]:
            left[(r["sheet"], r["row"])] = r["qty"]
            pile.append((r["sheet"], r["row"]))
            continue
        want = -r["qty"]
        while want and pile:
            key = pile[-1]
            take = min(want, left[key])
            left[key] -= take
            want -= take
            if left[key] == 0:
                pile.pop()
    return {k: v for k, v in left.items() if v > 0}


def _check_against_python(con):
    rows = [
        dict(zip(("sheet", "row", "cust", "stock", "ts", "qty", "cancel"), r))
        for r in con.execute(
            "SELECT source_sheet, source_row, customer_id, stock_code, invoice_ts, quantity, "
            "       upper(invoice) LIKE 'C%' FROM classified_lines "
            "WHERE exclusion_reason IS NULL OR exclusion_reason LIKE 'cancel%'"
        ).fetchall()
    ]
    sql_left = dict(
        ((s, r), q) for s, r, q in
        con.execute("SELECT source_sheet, source_row, quantity FROM clean_lines").fetchall()
    )
    assert sql_left == _net_by_hand(rows)
    return con.execute(
        "SELECT count(*) FROM clean_lines WHERE cancelled_quantity > 0").fetchone()[0]


def test_sql_netting_matches_plain_python_on_the_real_extract(extract_con):
    clean(extract_con)
    # The extract has partly cancelled lines too, not only full cancels.
    assert _check_against_python(extract_con) > 0


@pytest.mark.skipif(not RAW_CSV.exists(), reason="full data not fetched (callbook fetch)")
def test_sql_netting_matches_plain_python_on_the_full_data():
    con = connect()
    load_raw_csv(con, RAW_CSV)
    report = clean(con)
    assert report.reconciles
    assert _check_against_python(con) > 0


# Customer IDs as they arrive from other exports. A CSV saved from pandas or a
# spreadsheet often writes the ID as 12345.0 or with a stray space or leading
# zero; those are the same customer and must become one account. An ID that is
# not a whole number cannot be matched to anyone and is counted, not crashed on.

@pytest.mark.xfail(strict=True, reason="bug: customer ID formatting splits or crashes accounts")
def test_customer_id_formatting_does_not_split_an_account(raw_con):
    # Four orders a month apart by one customer, the ID written four ways.
    # Hand count: 1 account, 4 order days, gaps 31, 28, 31 days -> median 31.
    con = raw_con([
        line("900", "22423", 1, "2010-01-01 10:00:00", 5.0, "12345", row=2),
        line("901", "22423", 1, "2010-02-01 10:00:00", 5.0, " 12345 ", row=3),
        line("902", "22423", 1, "2010-03-01 10:00:00", 5.0, "12345.0", row=4),
        line("903", "22423", 1, "2010-04-01 10:00:00", 5.0, "012345", row=5),
    ])
    report = clean(con)
    assert report.kept_rows == 4 and report.reconciles
    assert con.execute("SELECT DISTINCT customer_id FROM clean_lines").fetchall() == [("12345",)]

    from callbook.cadence import score
    score(con)
    assert con.execute(
        "SELECT customer_id, orders, median_gap_days, scorable FROM account_cadence"
    ).fetchall() == [("12345", 4, 31.0, True)]


@pytest.mark.xfail(strict=True, reason="bug: customer ID formatting splits or crashes accounts")
def test_customer_id_formatting_does_not_hide_a_duplicate_line(raw_con):
    # The same line twice, the second copy with the ID as a float: one is a duplicate.
    con = raw_con([
        line("910", "22423", 2, D, 5.0, "12345", row=2),
        line("910", "22423", 2, D, 5.0, "12345.0", row=3),
    ])
    report = clean(con)
    assert report.kept_rows == 1 and report.excluded["duplicate_line"] == 1


@pytest.mark.xfail(strict=True, reason="bug: customer ID formatting splits or crashes accounts")
def test_customer_id_that_is_not_a_whole_number_is_unparseable(raw_con):
    con = raw_con([
        line("920", "22423", 1, D, 5.0, "12345", row=2),     # kept
        line("921", "22423", 1, D, 5.0, "ABC", row=3),       # not a number
        line("922", "22423", 1, D, 5.0, "12345.5", row=4),   # not a whole number
        line("923", "22423", 1, D, 5.0, "-12345", row=5),    # not a positive ID
        line("924", "22423", 1, D, 5.0, "   ", row=6),       # blank: still missing
    ])
    report = clean(con)
    assert reasons(con) == {
        "920/22423/2": None,
        "921/22423/3": "unparseable",
        "922/22423/4": "unparseable",
        "923/22423/5": "unparseable",
        "924/22423/6": "missing_customer_id",
    }
    assert report.raw_rows == 5 and report.kept_rows == 1 and report.reconciles


@pytest.mark.xfail(strict=True, reason="bug: customer ID formatting splits or crashes accounts")
def test_build_survives_float_and_text_customer_ids(tmp_path):
    # Before the fix the float ID crashed gather_inputs (int('12345.0')) and the
    # text ID crashed DuckDB (CAST('ABC' AS BIGINT)) instead of being counted.
    import csv

    from callbook.fetch import CSV_HEADER
    from callbook.pipeline import build

    rows = [line(str(930 + i), "22423", 1, f"2010-0{i + 1}-01 10:00:00", 5.0, "12345.0", row=i + 2)
            for i in range(4)]
    rows.append(line("940", "22423", 1, "2010-04-01 10:00:00", 5.0, "ABC", row=6))
    src = tmp_path / "raw.csv"
    with open(src, "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(CSV_HEADER)
        w.writerows(rows)
    result = build(src, tmp_path / "book.xlsx", backtest=False)
    assert result.clean_report.kept_rows == 4
    assert result.clean_report.excluded["unparseable"] == 1
    assert [a.customer_id for a in result.inputs.accounts] == [12345]
