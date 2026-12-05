"""Structure of the written workbook: sheets, named ranges and formulas (no recalculation)."""

import datetime as dt

import pytest
from openpyxl import load_workbook

from callbook.cadence import score
from callbook.clean import clean
from callbook.pipeline import build, gather_inputs
from callbook.bookinputs import Account, AccountMonth, BookInputs
from callbook.call_list_sheet import CALL_FIRST_ROW
from callbook.lookup_sheet import HISTORY_HEADER_ROW
from callbook.workbook import write_book
from conftest import EXTRACT_CSV, line


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("book") / "book.xlsx"
    result = build(EXTRACT_CSV, path)
    return result, load_workbook(path)


def _ref(wb, name):
    dn = wb.defined_names[name]
    (sheet, ref), = dn.destinations
    return sheet, ref


def test_sheets_in_order(built):
    _, wb = built
    assert wb.sheetnames == ["Notes", "Assumptions", "Call List", "Account Lookup", "Summary", "Pivot", "Charts",
                            "Backtest", "Sensitivity", "Data", "Checks"]
    assert wb.active.title == "Call List"


def test_named_ranges_cover_every_data_row(built):
    result, wb = built
    n = len(result.inputs.months)
    assert n == 606  # account-month rows in the extract up to 2011-12-08
    assert _ref(wb, "DataCustomer") == ("Data", f"$A$2:$A${n + 1}")
    assert _ref(wb, "DataRevenue") == ("Data", f"$D$2:$D${n + 1}")
    ws = wb["Data"]
    assert ws.cell(row=n + 1, column=1).value is not None
    assert ws.cell(row=n + 2, column=1).value is None


def test_named_inputs_point_at_assumption_cells(built):
    result, wb = built
    assert _ref(wb, "AsOfDate") == ("Assumptions", "$B$3")
    assert _ref(wb, "OverdueThreshold") == ("Assumptions", "$B$4")
    ws = wb["Assumptions"]
    assert ws["B3"].value.date() == result.as_of == dt.date(2011, 12, 8)
    assert ws["B4"].value == 2.0


def test_call_list_cells_are_formulas(built):
    result, wb = built
    ws = wb["Call List"]
    r = CALL_FIRST_ROW
    assert ws[f"G{r}"].value == f"=AsOfDate-E{r}"
    assert ws[f"I{r}"].value == f'=IF(H{r}>=OverdueThreshold,"OVERDUE","")'
    assert ws[f"J{r}"].value.startswith("=SUMIFS(DataRevenue,DataCustomer,")
    last = CALL_FIRST_ROW + len(result.inputs.accounts) - 1
    assert _ref(wb, "CallFlag") == ("Call List", f"$I${CALL_FIRST_ROW}:$I${last}")


def test_lookup_uses_xlookup_with_excel_prefix(built):
    _, wb = built
    formulas = [c.value for c in wb["Account Lookup"]["B"] if isinstance(c.value, str)]
    xl = [f for f in formulas if "XLOOKUP" in f]
    assert len(xl) == 10
    # Without the _xlfn. prefix desktop Excel shows #NAME? for newer functions.
    assert all("_xlfn.XLOOKUP(" in f for f in xl)


def test_lookup_history_is_twelve_edate_months_of_sumifs(built):
    _, wb = built
    ws = wb["Account Lookup"]
    first = HISTORY_HEADER_ROW + 1
    assert [ws.cell(row=HISTORY_HEADER_ROW, column=c).value for c in (1, 2, 3)] == [
        "Month", "Order days", "Revenue (GBP)"]
    assert [ws.cell(row=first + i, column=1).value for i in range(12)] == [
        f"=EDATE(WindowStart,{i})" for i in range(12)]
    assert ws[f"B{first}"].value == f"=SUMIFS(DataOrderDays,DataCustomer,LookupCustomer,DataMonth,$A{first})"
    assert ws[f"C{first + 11}"].value == (
        f"=SUMIFS(DataRevenue,DataCustomer,LookupCustomer,DataMonth,$A{first + 11})")
    assert ws[f"C{first + 12}"].value == f"=SUM(C{first}:C{first + 11})"
    assert _ref(wb, "LookupHistRevenue") == ("Account Lookup", f"$C${first}:$C${first + 11}")


def test_call_order_puts_overdue_first_by_revenue(raw_con):
    """Synthetic accounts: the call order is set in SQL, so check it through gather_inputs."""

    def orders(cust, days, price):
        return [line(f"{cust}{i}", "22423", 1, f"{d} 10:00:00", price, cust, row=0)
                for i, d in enumerate(days)]

    rows = (
        # 11: gap 10, last 2011-03-21 -> 11 days -> ratio 1.1 (not overdue)
        orders("11", ["2011-03-01", "2011-03-11", "2011-03-21"], 500.0)
        # 12: gap 10, last 2011-02-09 -> 51 days -> ratio 5.1, 3 x 20 = 60 revenue
        + orders("12", ["2011-01-20", "2011-01-30", "2011-02-09"], 20.0)
        # 13: gap 10, last 2011-03-01 -> 31 days -> ratio 3.1, 3 x 90 = 270 revenue
        + orders("13", ["2011-02-09", "2011-02-19", "2011-03-01"], 90.0)
    )
    con = raw_con(rows)
    report = clean(con)
    as_of = score(con, as_of=dt.date(2011, 4, 1))
    inputs = gather_inputs(con, as_of, report)
    # Overdue first, larger trailing revenue first (13 before 12), then the rest.
    assert [a.customer_id for a in inputs.accounts] == [13, 12, 11]
    assert inputs.expected["scorable_revenue_12m"] == 1500.0 + 60.0 + 270.0


def test_write_book_handles_a_minimal_synthetic_input(tmp_path):
    inputs = BookInputs(
        as_of=dt.date(2011, 4, 1),
        months=[AccountMonth(1, dt.date(2011, 1, 1), 2, 10.0, "Synthetic")],
        accounts=[Account(1, "Synthetic", 3, dt.date(2011, 1, 20), 9.5)],
        expected={"revenue_total": 10.0, "account_months": 1, "order_days": 2,
                  "scorable_accounts": 1, "scorable_revenue_12m": 10.0,
                  "summary_revenue_total": 10.0},
    )
    wb = load_workbook(write_book(inputs, tmp_path / "mini.xlsx"))
    assert wb["Call List"]["B5"].value == 1
    assert _ref(wb, "CallCustomer") == ("Call List", "$B$5:$B$5")


def test_data_sheet_has_country_and_a_named_range(built):
    result, wb = built
    n = len(result.inputs.months)
    assert _ref(wb, "DataCountry") == ("Data", f"$E$2:$E${n + 1}")
    ws = wb["Data"]
    assert ws["E1"].value == "Country"
    assert {ws.cell(row=r, column=5).value for r in range(2, n + 2)} == {
        m.country for m in result.inputs.months}


def test_summary_cells_are_sumifs_over_named_ranges(built):
    from callbook.summary_sheet import SUMMARY_HEADER_ROW

    _, wb = built
    ws = wb["Summary"]
    r = SUMMARY_HEADER_ROW + 1
    assert ws[f"A{r}"].value == "United Kingdom"  # largest market in the extract
    assert ws[f"C{r}"].value == f"=SUMIFS(DataRevenue,DataCountry,$A{r},DataMonth,C${SUMMARY_HEADER_ROW})"
    assert _ref(wb, "SummaryRevenueTotal")[0] == "Summary"
    formulas = [c.value for row in ws.iter_rows(min_row=r) for c in row
                if isinstance(c.value, str) and c.value.startswith("=")]
    assert any(f.startswith('=COUNTIFS(CallCountry,') and '"OVERDUE"' in f for f in formulas)
    assert any(f.startswith("=SUMIFS(CallAtRisk,CallCountry,") for f in formulas)


def test_summary_labels_by_hand():
    """Synthetic rows: countries ordered by revenue, months filled in where none were sold."""
    from callbook.summary_sheet import summary_countries, summary_months

    months = [
        AccountMonth(1, dt.date(2010, 11, 1), 1, 30.0, "France"),
        AccountMonth(2, dt.date(2011, 2, 1), 1, 50.0, "Germany"),
        AccountMonth(3, dt.date(2010, 12, 1), 2, 25.0, "France"),
        AccountMonth(4, dt.date(2011, 1, 1), 1, 55.0, "EIRE"),
    ]
    # France 30 + 25 = 55 ties EIRE 55 (alphabetical: EIRE first); Germany 50.
    assert summary_countries(months) == ["EIRE", "France", "Germany"]
    assert summary_months(months) == [dt.date(2010, 11, 1), dt.date(2010, 12, 1),
                                      dt.date(2011, 1, 1), dt.date(2011, 2, 1)]


def test_an_account_buying_from_two_countries_in_a_month_gets_two_rows(raw_con):
    """Synthetic: customer 21 orders from France then Belgium in March 2011."""
    con = raw_con([
        line("5001", "22423", 2, "2011-03-02 10:00:00", 10.0, "21", country="France"),
        line("5002", "22423", 1, "2011-03-20 10:00:00", 10.0, "21", country="Belgium"),
        line("5003", "22423", 3, "2011-04-05 10:00:00", 10.0, "21", country="France"),
    ])
    report = clean(con)
    as_of = score(con, as_of=dt.date(2011, 4, 30))
    inputs = gather_inputs(con, as_of, report)
    got = [(m.month_start.isoformat(), m.country, m.order_days, m.revenue) for m in inputs.months]
    assert got == [("2011-03-01", "Belgium", 1, 10.0),
                   ("2011-03-01", "France", 1, 20.0),
                   ("2011-04-01", "France", 1, 30.0)]
    assert inputs.expected["summary_revenue_total"] == inputs.expected["revenue_total"] == 60.0
    assert inputs.expected["order_days"] == 3
    assert [a.country for a in inputs.accounts] == ["France"]  # main country: 2 of 3 lines
