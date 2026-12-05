"""docs/WORKED_EXAMPLE.md works five synthetic customers by hand; keep the page and the code in step.

The page's tables are read back from the Markdown, so editing a number there
without the code agreeing (or the other way round) fails here.
"""

import datetime as dt
import re
from decimal import Decimal

import pytest
from openpyxl import load_workbook

from callbook.cadence import score
from callbook.clean import clean
from callbook.pipeline import build, gather_inputs
from callbook.sqlrun import connect, load_raw_csv
from conftest import REPO

DOC = REPO / "docs" / "WORKED_EXAMPLE.md"
ORDERS = REPO / "docs" / "worked_example" / "orders.csv"


def _section(heading: str) -> str:
    text = DOC.read_text(encoding="utf-8")
    start = text.index(heading)
    end = text.find("\n## ", start + len(heading))
    return text[start:end if end != -1 else None]


def _table_rows(section: str) -> list[list[str]]:
    rows = []
    for ln in section.splitlines():
        if ln.startswith("|") and not ln.startswith("|---") and not ln.startswith("|--"):
            rows.append([c.strip() for c in ln.strip().strip("|").split("|")])
    return rows[1:]  # drop the header


@pytest.fixture(scope="module")
def scored():
    con = connect()
    load_raw_csv(con, ORDERS)
    report = clean(con)
    as_of = score(con)
    yield con, report, as_of
    con.close()


def test_the_lines_are_labelled_synthetic():
    assert "synthetic" in DOC.read_text(encoding="utf-8").lower()
    assert all("SYNTHETIC" in ln or "POSTAGE" in ln
               for ln in ORDERS.read_text(encoding="utf-8").splitlines()[1:])


def test_step_1_dropped_lines_and_kept_revenue(scored):
    con, report, _ = scored
    assert report.raw_rows == 21 and report.kept_rows == 17 and report.reconciles
    assert {k: v for k, v in report.excluded.items() if v} == {
        "non_product_code": 1, "missing_customer_id": 1,
        "cancellation_matched": 1, "cancelled_in_full": 1}
    # Each dropped line named on the page has that reason.
    dropped = dict(con.execute(
        "SELECT invoice || '/' || stock_code, exclusion_reason FROM classified_lines "
        "WHERE exclusion_reason IS NOT NULL").fetchall())
    assert dropped == {"900004/POST": "non_product_code", "900018/10001": "missing_customer_id",
                       "C900015/10004": "cancellation_matched", "900014/10004": "cancelled_in_full"}
    # The revenue table on the page, customer by customer.
    by_customer = dict(con.execute(
        "SELECT customer_id, sum(revenue) FROM clean_lines GROUP BY 1").fetchall())
    page = {r[0]: Decimal(r[2].replace(",", "")) for r in _table_rows(_section("## Step 1"))
            if r[0].isdigit()}
    assert by_customer == page
    assert sum(by_customer.values()) == Decimal("1675.00")


def test_step_2_and_3_order_days_and_as_of(scored):
    con, _, as_of = scored
    assert as_of == dt.date(2011, 6, 30)
    assert con.execute("SELECT count(*) FROM order_days").fetchone()[0] == 16
    days = con.execute("SELECT order_date, invoices FROM order_days "
                       "WHERE customer_id = '20003' ORDER BY 1").fetchall()
    assert days == [(dt.date(2011, 6, d), 2 if d == 14 else 1) for d in (11, 14, 17, 20)]


def test_step_4_customer_20005_is_not_scored(scored):
    con, _, _ = scored
    assert con.execute("SELECT orders, scorable FROM account_cadence "
                       "WHERE customer_id = '20005'").fetchone() == (2, False)


def test_step_6_call_list_matches_the_table_on_the_page(scored):
    con, report, as_of = scored
    inputs = gather_inputs(con, as_of, report)
    page = _table_rows(_section("## Step 6"))
    assert [a.customer_id for a in inputs.accounts] == [int(r[1]) for r in page]
    got = {c: rest for c, *rest in con.execute(
        "SELECT customer_id, orders, last_order, median_gap_days, gap_used_days, days_since_last, "
        "overdue_ratio, revenue_12m FROM account_cadence WHERE scorable").fetchall()}
    for rank, cust, orders, last, gap, used, since, ratio, flag, rev, at_risk in page:
        g_orders, g_last, g_gap, g_used, g_since, g_ratio, g_rev = got[cust]
        assert (g_orders, g_last.isoformat(), g_gap, g_used, g_since) == (
            int(orders), last, float(gap), float(used), int(since))
        assert f"{g_ratio:.2f}" == ratio
        assert (flag == "OVERDUE") == (g_ratio >= 2.0)
        assert g_rev == Decimal(rev)
        assert Decimal(at_risk) == (g_rev if flag == "OVERDUE" else 0)
    assert sum(Decimal(r[10]) for r in page) == Decimal("550.00")


def test_threshold_3_and_the_flat_90_day_rule(scored):
    con, _, _ = scored

    def ids(where):
        return [c for (c,) in con.execute(
            f"SELECT customer_id FROM account_cadence WHERE scorable AND {where} ORDER BY 1"
        ).fetchall()]

    assert ids("overdue_ratio >= 3") == ["20004"]
    assert ids("days_since_last >= 90") == ["20002", "20004"]


def test_the_command_on_the_page_builds_the_book(tmp_path):
    cmd = re.search(r"^    (callbook build .*)$", DOC.read_text(encoding="utf-8"), re.M).group(1)
    assert "--source docs/worked_example/orders.csv" in cmd and "--no-backtest" in cmd
    result = build(ORDERS, tmp_path / "worked-example.xlsx", backtest=False)
    ws = load_workbook(result.path)["Call List"]
    assert [ws.cell(row=r, column=2).value for r in range(5, 9)] == [20001, 20004, 20002, 20003]
    assert ws.cell(row=9, column=2).value is None


def test_recalculated_call_list_totals(tmp_path, soffice):
    from callbook.recalc import recalculate

    result = build(ORDERS, tmp_path / "worked-example.xlsx", backtest=False)
    wb = load_workbook(recalculate(result.path, tmp_path / "out", soffice), data_only=True)
    ws = wb["Call List"]
    assert ws["C2"].value == 2
    assert ws["F2"].value == pytest.approx(550.00)
    assert [round(ws.cell(row=r, column=8).value, 2) for r in range(5, 9)] == [2.70, 6.64, 0.92, 0.71]
    assert [ws.cell(row=r, column=9).value or "" for r in range(5, 9)] == ["OVERDUE", "OVERDUE", "", ""]
    checks = wb["Checks"]
    results = [v for r in range(4, checks.max_row + 1) if (v := checks.cell(row=r, column=5).value)]
    assert results and set(results) == {"PASS"}
