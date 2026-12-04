"""Open the built workbook in LibreOffice, recalculate every formula, and compare the
results with values computed independently in Python and SQL."""

import datetime as dt
import shutil

import pytest
from openpyxl import load_workbook

from callbook.cadence import score
from callbook.clean import clean
from callbook.pipeline import build
from callbook.recalc import recalculate
from callbook.sqlrun import connect, load_raw_csv
from callbook.workbook import CALL_FIRST_ROW
from conftest import EXTRACT_CSV

pytestmark = pytest.mark.libreoffice

ERRORS = ("#N/A", "#NAME?", "#REF!", "#VALUE!", "#DIV/0!", "#NUM!", "#NULL!")


@pytest.fixture(scope="module")
def book(tmp_path_factory, soffice):
    tmp = tmp_path_factory.mktemp("recalc")
    result = build(EXTRACT_CSV, tmp / "book.xlsx")
    values = load_workbook(recalculate(result.path, tmp / "out", soffice), data_only=True)
    return result, values, tmp


@pytest.fixture(scope="module")
def sql_accounts():
    con = connect()
    load_raw_csv(con, EXTRACT_CSV)
    clean(con)
    score(con)
    rows = con.execute(
        "SELECT CAST(customer_id AS BIGINT), days_since_last, overdue_ratio, revenue_12m "
        "FROM account_cadence WHERE scorable").fetchall()
    return {r[0]: r[1:] for r in rows}


def call_rows(ws):
    rows = []
    for r in range(CALL_FIRST_ROW, ws.max_row + 1):
        vals = [ws.cell(row=r, column=c).value for c in range(1, 13)]
        if vals[1] is None:
            break
        rows.append(vals)
    return rows


def test_no_cell_holds_an_error_value(book):
    _, wb, _ = book
    bad = [(ws.title, c.coordinate, c.value)
           for ws in wb.worksheets for row in ws.iter_rows() for c in row
           if isinstance(c.value, str) and c.value in ERRORS]
    assert bad == []


def test_every_check_cell_passes(book):
    _, wb, _ = book
    ws = wb["Checks"]
    results = [ws.cell(row=r, column=5).value for r in range(4, 10)]
    assert results == ["PASS"] * 6
    assert ws["E11"].value == "PASS"


def test_call_list_formulas_match_sql(book, sql_accounts):
    _, wb, _ = book
    rows = call_rows(wb["Call List"])
    assert len(rows) == len(sql_accounts) == 80
    for _, cust, _, _, _, _, days, ratio, flag, rev12, at_risk, _ in rows:
        exp_days, exp_ratio, exp_rev = sql_accounts[cust]
        assert days == exp_days
        assert ratio == pytest.approx(exp_ratio)
        assert (flag or "") == ("OVERDUE" if exp_ratio >= 2.0 else "")  # "" reads back as None
        assert rev12 == pytest.approx(float(exp_rev), abs=0.005)
        assert at_risk == pytest.approx(float(exp_rev) if flag else 0.0, abs=0.005)


def test_sumifs_matches_a_plain_python_sum_over_the_data_sheet(book):
    """Independent of SQL: re-add the Data sheet rows in Python for every account."""
    result, wb, _ = book
    start = dt.date(2011, 1, 1)  # EDATE(2011-12-01, -11)
    assert wb["Assumptions"]["B6"].value.date() == start
    by_cust = {}
    for m in result.inputs.months:
        if start <= m.month_start <= result.as_of:
            by_cust[m.customer_id] = by_cust.get(m.customer_id, 0.0) + m.revenue
    for row in call_rows(wb["Call List"]):
        assert row[9] == pytest.approx(round(by_cust.get(row[1], 0.0), 2), abs=0.005)


def test_summary_cells(book):
    _, wb, _ = book
    ws = wb["Call List"]
    rows = call_rows(ws)
    overdue = [r for r in rows if r[8] == "OVERDUE"]
    assert ws["C2"].value == len(overdue) == 21
    assert ws["F2"].value == pytest.approx(sum(r[9] for r in overdue), abs=0.005)


def test_xlookup_returns_the_call_list_row(book):
    _, wb, _ = book
    look = wb["Account Lookup"]
    first = call_rows(wb["Call List"])[0]
    assert look["B3"].value == first[1]
    got = [look.cell(row=r, column=2).value for r in range(5, 15)]
    assert got == [first[0], first[2], first[11], first[3], first[4], first[5], first[6],
                   first[7], first[8], first[9]]


def test_changing_the_threshold_reflows_the_flags(book, soffice, sql_accounts):
    result, _, tmp = book
    copy = tmp / "threshold3.xlsx"
    shutil.copy(result.path, copy)
    wb = load_workbook(copy)
    wb["Assumptions"]["B4"] = 3.0
    wb.save(copy)
    values = load_workbook(recalculate(copy, tmp / "out3", soffice), data_only=True)
    flagged = {r[1] for r in call_rows(values["Call List"]) if r[8] == "OVERDUE"}
    expected = {c for c, (_, ratio, _) in sql_accounts.items() if ratio >= 3.0}
    assert flagged == expected
    assert 0 < len(flagged) < 21  # a higher bar flags fewer accounts than at 2.0
    assert values["Call List"]["C2"].value == len(expected)


def test_lookup_of_an_unknown_id_says_so(book, soffice):
    result, _, tmp = book
    copy = tmp / "unknown.xlsx"
    shutil.copy(result.path, copy)
    wb = load_workbook(copy)
    wb["Account Lookup"]["B3"] = 99999
    wb.save(copy)
    values = load_workbook(recalculate(copy, tmp / "out_unknown", soffice), data_only=True)
    look = values["Account Lookup"]
    assert look["B5"].value == "not on call list"
    assert look["B7"].value is None  # owner: XLOOKUP falls back to "", read back as None
    assert look["B15"].value == 0  # SUMIFS over no rows


def test_owner_filter_splits_the_totals(book, soffice):
    """Pick each synthetic owner in turn; the filtered totals must add back to the whole list."""
    from callbook.owners import OWNER_LABEL, OWNERS

    result, values, tmp = book
    rows = call_rows(values["Call List"])
    all_ws = values["Call List"]
    assert all_ws["I3"].value == all_ws["C2"].value == 21  # "All" shows the whole list
    assert all_ws["F3"].value == pytest.approx(all_ws["F2"].value, abs=0.005)
    count_sum = risk_sum = 0
    for i, owner in enumerate(OWNERS):
        copy = tmp / f"owner{i}.xlsx"
        shutil.copy(result.path, copy)
        wb = load_workbook(copy)
        wb["Call List"]["C3"] = owner
        wb.save(copy)
        ws = load_workbook(recalculate(copy, tmp / f"out_owner{i}", soffice), data_only=True)["Call List"]
        mine = [r for r in rows if r[11] == owner and r[8] == "OVERDUE"]
        assert ws["I3"].value == len(mine)
        assert ws["F3"].value == pytest.approx(sum(r[10] for r in mine), abs=0.005)
        assert ws["L4"].value == OWNER_LABEL
        count_sum += ws["I3"].value
        risk_sum += ws["F3"].value
    assert count_sum == 21
    assert risk_sum == pytest.approx(all_ws["F2"].value, abs=0.01)
