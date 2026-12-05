"""Open the built workbook in LibreOffice, recalculate every formula, and compare the
results with values computed independently in Python and SQL."""

import datetime as dt
import shutil

import pytest
from openpyxl import load_workbook

from callbook.cadence import score
from callbook.clean import clean
from callbook.pipeline import build, gather_inputs
from callbook.recalc import recalculate
from callbook.sqlrun import connect, load_raw_csv
from callbook.call_list_sheet import CALL_FIRST_ROW
from callbook.lookup_sheet import HISTORY_HEADER_ROW
from conftest import EXTRACT_CSV, line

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
    # 8 workbook checks, then 6 backtest checks (the build runs the backtest by default).
    results = [ws.cell(row=r, column=5).value for r in range(4, 18)]
    assert results == ["PASS"] * 14
    assert ws["A12"].value == "Backtest pooled precision, cadence rule"
    assert ws["E19"].value == "PASS"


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
    assert wb["Assumptions"]["B7"].value.date() == start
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
    # The Summary's overdue-by-country table moves with the threshold too.
    assert summary_tables(values["Summary"])[5][1] == len(expected)


def test_lookup_of_an_unknown_id_says_so(book, soffice):
    result, _, tmp = book
    copy = tmp / "unknown.xlsx"
    shutil.copy(result.path, copy)
    wb = load_workbook(copy)
    wb["Account Lookup"]["B3"] = 99999
    wb.save(copy)
    values = load_workbook(recalculate(copy, tmp / "out_unknown", soffice), data_only=True)
    look = values["Account Lookup"]
    assert look["C3"].value == "not on call list"
    assert look["B5"].value == "not on call list"
    assert look["B7"].value == "not on call list"  # owner
    assert look["B15"].value == 0  # SUMIFS over no rows
    assert history(look) == [(m, 0, 0) for m in WINDOW_MONTHS]
    assert look[f"B{HISTORY_HEADER_ROW + 13}"].value == 0
    assert look[f"C{HISTORY_HEADER_ROW + 13}"].value == 0


# The 12 months from WindowStart (2011-01-01) to the as-of month (2011-12).
WINDOW_MONTHS = [dt.date(2011, m, 1) for m in range(1, 13)]


def history(ws):
    """The Account Lookup month table: [(month, order days, revenue)] for its 12 rows."""
    rows = []
    for r in range(HISTORY_HEADER_ROW + 1, HISTORY_HEADER_ROW + 13):
        month, days, revenue = (ws.cell(row=r, column=c).value for c in (1, 2, 3))
        rows.append((month.date(), days, round(revenue, 2)))
    return rows


def duckdb_history(customer_id):
    """Order days and revenue per month for one customer, straight from the clean lines.

    Independent of the Data sheet: it counts distinct order dates in clean_lines,
    not the account-month rows the workbook is built from."""
    con = connect()
    load_raw_csv(con, EXTRACT_CSV)
    clean(con)
    as_of = score(con)
    got = {m: (int(d), round(float(r), 2)) for m, d, r in con.execute(
        "SELECT CAST(date_trunc('month', order_date) AS DATE), count(DISTINCT order_date), sum(revenue) "
        "FROM clean_lines WHERE customer_id = ? AND order_date <= ? GROUP BY 1",
        [str(customer_id), as_of]).fetchall()}
    return [(m, *got.get(m, (0, 0.0))) for m in WINDOW_MONTHS]


def test_lookup_history_of_two_real_accounts_matches_duckdb(book, soffice):
    """16175 is first on the extract's call list, so the built book opens on it.
    12409 is not overdue: DuckDB has it ordering once in June 2011 (GBP 6,196.29)
    and once in September 2011 (GBP 4,860.64), so 10 of its 12 rows are zero and
    the total is 11,056.93, its revenue last 12 months on the Call List."""
    result, values, tmp = book
    look = values["Account Lookup"]
    assert look["B3"].value == 16175
    assert look["C3"].value == "on call list"
    assert history(look) == duckdb_history(16175)
    assert sum(r[2] for r in history(look)) == pytest.approx(look["B14"].value, abs=0.005)

    copy = tmp / "lookup12409.xlsx"
    shutil.copy(result.path, copy)
    wb = load_workbook(copy)
    wb["Account Lookup"]["B3"] = 12409
    wb.save(copy)
    look = load_workbook(recalculate(copy, tmp / "out12409", soffice), data_only=True)["Account Lookup"]
    expected = duckdb_history(12409)
    assert [r for r in expected if r[1]] == [(dt.date(2011, 6, 1), 1, 6196.29), (dt.date(2011, 9, 1), 1, 4860.64)]
    assert history(look) == expected
    total = HISTORY_HEADER_ROW + 13
    assert look[f"A{total}"].value == "12 months"
    assert look[f"B{total}"].value == 2
    assert look[f"C{total}"].value == pytest.approx(11056.93, abs=0.005)
    assert look["B14"].value == pytest.approx(11056.93, abs=0.005)  # Revenue last 12 months
    rank = look["B5"].value
    row = call_rows(values["Call List"])[rank - 1]
    assert row[1] == 12409
    assert look["B7"].value == row[11]  # synthetic owner from the same Call List row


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


def summary_tables(ws):
    """Read both Summary tables: {(country, month): revenue}, row totals, grand total,
    and the call-list table {country: (accounts, overdue, revenue_12m, at_risk)}."""
    from callbook.summary_sheet import SUMMARY_HEADER_ROW

    top = SUMMARY_HEADER_ROW
    months = {}
    for c in range(3, ws.max_column + 1):
        v = ws.cell(row=top, column=c).value
        if v is None:
            break
        months[c] = v.date()
    cells, row_totals = {}, {}
    r = top + 1
    while ws.cell(row=r, column=1).value != "All countries":
        country = ws.cell(row=r, column=1).value
        row_totals[country] = ws.cell(row=r, column=2).value
        for c, m in months.items():
            cells[(country, m)] = ws.cell(row=r, column=c).value
        r += 1
    grand = ws.cell(row=r, column=2).value
    month_totals = {m: ws.cell(row=r, column=c).value for c, m in months.items()}
    while ws.cell(row=r, column=1).value != "Country":
        r += 1
    call = {}
    r += 1
    while ws.cell(row=r, column=1).value != "All countries":
        call[ws.cell(row=r, column=1).value] = tuple(ws.cell(row=r, column=c).value for c in range(2, 6))
        r += 1
    call_total = tuple(ws.cell(row=r, column=c).value for c in range(2, 6))
    return cells, row_totals, month_totals, grand, call, call_total


@pytest.fixture(scope="module")
def sql_by_country():
    """Independent DuckDB GROUP BY totals, straight from the clean lines and the cadence table."""
    con = connect()
    load_raw_csv(con, EXTRACT_CSV)
    clean(con)
    as_of = score(con)
    by_month = {(c, m): float(v) for c, m, v in con.execute(
        "SELECT country, CAST(date_trunc('month', order_date) AS DATE), sum(revenue) "
        "FROM clean_lines WHERE order_date <= ? GROUP BY 1, 2", [as_of]).fetchall()}
    call = {c: (n, int(o), float(r12), float(risk)) for c, n, o, r12, risk in con.execute(
        "SELECT country, count(*), count(*) FILTER (WHERE overdue_ratio >= 2.0), sum(revenue_12m), "
        "coalesce(sum(revenue_12m) FILTER (WHERE overdue_ratio >= 2.0), 0) "
        "FROM account_cadence WHERE scorable GROUP BY country").fetchall()}
    return by_month, call


def test_summary_revenue_by_country_and_month_matches_duckdb(book, sql_by_country):
    _, wb, _ = book
    cells, row_totals, month_totals, grand, _, _ = summary_tables(wb["Summary"])
    by_month, _ = sql_by_country
    assert len(row_totals) == 8  # countries in the extract
    assert len({m for _, m in cells}) == 25  # Dec 2009 to Dec 2011
    for key, value in cells.items():
        assert value == pytest.approx(round(by_month.get(key, 0.0), 2), abs=0.005), key
    for country, total in row_totals.items():
        exp = sum(v for (c, _), v in by_month.items() if c == country)
        assert total == pytest.approx(round(exp, 2), abs=0.005), country
    for month, total in month_totals.items():
        exp = sum(v for (_, m), v in by_month.items() if m == month)
        assert total == pytest.approx(round(exp, 2), abs=0.005), month
    assert grand == pytest.approx(round(sum(by_month.values()), 2), abs=0.005)
    assert wb["Checks"]["A7"].value.startswith("Summary sheet grand total")
    assert wb["Checks"]["B7"].value == pytest.approx(grand, abs=0.005)


def test_summary_overdue_by_country_matches_duckdb(book, sql_by_country):
    _, wb, _ = book
    _, _, _, _, call, call_total = summary_tables(wb["Summary"])
    _, sql_call = sql_by_country
    for country, (n, overdue, rev12, risk) in call.items():
        exp = sql_call.get(country, (0, 0, 0.0, 0.0))
        assert (n, overdue) == exp[:2], country
        assert rev12 == pytest.approx(round(exp[2], 2), abs=0.005), country
        assert risk == pytest.approx(round(exp[3], 2), abs=0.005), country
    assert set(sql_call) <= set(call)  # every call-list country has a Summary row
    ws = wb["Call List"]
    assert call_total[0] == 80
    assert call_total[1] == ws["C2"].value == 21
    assert call_total[3] == pytest.approx(ws["F2"].value, abs=0.005)


def test_summary_by_hand_on_synthetic_orders(raw_con, tmp_path, soffice):
    """Synthetic orders small enough to add up by hand.

    Customer 31 (France): 2 x 10.00 on 2011-01-10, 1 x 10.00 on 2011-01-25,
    3 x 10.00 on 2011-03-05. Customer 32: 4 x 2.50 from Germany on 2011-01-15,
    then 1 x 2.50 from Belgium on 2011-03-20 and 2011-03-28. No orders in February.

        Country   Jan 2011  Feb 2011  Mar 2011  Total
        France       30.00      0.00     30.00  60.00
        Germany      10.00      0.00      0.00  10.00
        Belgium       0.00      0.00      5.00   5.00
        All          40.00      0.00     35.00  75.00

    As of 2011-04-30 customer 31 has gaps 15 and 39 days (median 27) and 56 days
    since its last order: ratio 2.07, OVERDUE, GBP 60.00 at risk. Customer 32 has
    gaps 64 and 8 (median 36), 33 days since: ratio 0.92, not overdue. Its main
    country is Belgium (2 lines) over Germany (1 line).
    """
    from callbook.workbook import write_book

    con = raw_con([
        line("6001", "22423", 2, "2011-01-10 09:00:00", 10.0, "31", country="France"),
        line("6002", "22423", 1, "2011-01-25 09:00:00", 10.0, "31", country="France"),
        line("6003", "22423", 3, "2011-03-05 09:00:00", 10.0, "31", country="France"),
        line("6004", "22424", 4, "2011-01-15 09:00:00", 2.5, "32", country="Germany"),
        line("6005", "22424", 1, "2011-03-20 09:00:00", 2.5, "32", country="Belgium"),
        line("6006", "22424", 1, "2011-03-28 09:00:00", 2.5, "32", country="Belgium"),
    ])
    report = clean(con)
    inputs = gather_inputs(con, score(con, as_of=dt.date(2011, 4, 30)), report)
    path = write_book(inputs, tmp_path / "hand.xlsx")
    wb = load_workbook(recalculate(path, tmp_path / "out", soffice), data_only=True)
    cells, row_totals, month_totals, grand, call, call_total = summary_tables(wb["Summary"])
    jan, feb, mar = dt.date(2011, 1, 1), dt.date(2011, 2, 1), dt.date(2011, 3, 1)
    assert list(row_totals) == ["France", "Germany", "Belgium"]
    assert row_totals == {"France": 60.0, "Germany": 10.0, "Belgium": 5.0}
    assert [cells[("France", m)] for m in (jan, feb, mar)] == [30.0, 0.0, 30.0]
    assert [cells[("Belgium", m)] for m in (jan, feb, mar)] == [0.0, 0.0, 5.0]
    assert month_totals == {jan: 40.0, feb: 0.0, mar: 35.0}
    assert grand == 75.0
    assert call == {"France": (1, 1, 60.0, 60.0), "Germany": (0, 0, 0.0, 0.0),
                    "Belgium": (1, 0, 15.0, 0.0)}
    assert call_total == (2, 1, 75.0, 60.0)
    assert wb["Checks"]["E13"].value == "PASS"


def test_gap_floor_in_the_recalculated_workbook(raw_con, tmp_path, soffice):
    """The hand-worked floor case of test_cadence (FLOOR_CASE), as Excel formulas.

    As of 2011-04-01 with the default floor of 14 days the Call List divides by
    MAX(usual gap, MinGap): 6001 8/14, 6002 55/14, 6003 28/14 (at the floor), 6004
    30/20 (above it), 6005 15/14. Setting MinGap to 0 on Assumptions divides by the
    median again and flags 6001 (8/3); setting it to 21 leaves only 6002 flagged.
    """
    from callbook.workbook import write_book
    from test_cadence import AS_OF, FLOOR_CASE, order

    con = raw_con([order(c, d) for c, days in FLOOR_CASE.items() for d in days])
    report = clean(con)
    inputs = gather_inputs(con, score(con, as_of=AS_OF), report)
    assert inputs.min_gap == 14
    path = write_book(inputs, tmp_path / "floor.xlsx")

    def recalculated(min_gap, name):
        wb = load_workbook(path)
        assert wb["Assumptions"]["A5"].value == "Minimum usual gap (days)"
        if min_gap is not None:
            wb["Assumptions"]["B5"] = min_gap
        copy = tmp_path / f"{name}.xlsx"
        wb.save(copy)
        values = load_workbook(recalculate(copy, tmp_path / name, soffice), data_only=True)
        rows = call_rows(values["Call List"])
        return ({r[1]: (r[5], r[6], round(r[7], 4)) for r in rows},
                {r[1] for r in rows if r[8] == "OVERDUE"}, values)

    ratios, flagged, values = recalculated(None, "floor14")
    assert values["Assumptions"]["B5"].value == 14
    assert ratios == {6001: (3, 8, round(8 / 14, 4)), 6002: (3, 55, round(55 / 14, 4)),
                      6003: (14, 28, 2.0), 6004: (20, 30, 1.5), 6005: (10, 15, round(15 / 14, 4))}
    assert flagged == {6002, 6003}
    assert values["Checks"]["E10"].value == "PASS"  # error values on the call list: 0
    # The call order comes from SQL with the same floor: overdue first, larger revenue
    # first (both GBP 30.00, a tie), then the higher ratio; then the rest by ratio.
    assert [a.customer_id for a in inputs.accounts] == [6002, 6003, 6004, 6005, 6001]

    ratios, flagged, _ = recalculated(0, "floor0")
    assert ratios[6001] == (3, 8, round(8 / 3, 4))
    assert ratios[6005] == (10, 15, 1.5)
    assert flagged == {6001, 6002, 6003}

    ratios, flagged, _ = recalculated(21, "floor21")
    assert ratios[6004] == (20, 30, round(30 / 21, 4))
    assert flagged == {6002}
