"""Cleaning rules on hand-made synthetic lines, then reconciliation on the real extract."""

from decimal import Decimal

from callbook.clean import REASONS, clean
from conftest import line

D = "2011-03-01 10:00:00"


def reasons(con):
    return dict(con.execute(
        "SELECT invoice || '/' || stock_code || '/' || source_row, exclusion_reason "
        "FROM classified_lines").fetchall())


def test_each_rule_on_one_line(raw_con):
    con = raw_con([
        line("500", "85123A", 6, D, 2.55, "1001", row=2),            # kept
        line("C501", "85123A", -6, D, 2.55, "1001", row=3),          # cancellation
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
        "C501/85123A/3": "cancellation",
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
    for reason in ("sheet_overlap", "missing_customer_id", "cancellation", "non_product_code"):
        assert report.excluded[reason] > 0, reason
