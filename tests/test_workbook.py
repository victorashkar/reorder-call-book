"""Structure of the written workbook: sheets, named ranges and formulas (no recalculation)."""

import datetime as dt

import pytest
from openpyxl import load_workbook

from callbook.cadence import score
from callbook.clean import clean
from callbook.pipeline import build, gather_inputs
from callbook.workbook import CALL_FIRST_ROW, Account, AccountMonth, BookInputs, write_book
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
    assert wb.sheetnames == ["Notes", "Assumptions", "Call List", "Account Lookup", "Data", "Checks"]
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
        months=[AccountMonth(1, dt.date(2011, 1, 1), 2, 10.0)],
        accounts=[Account(1, "Synthetic", 3, dt.date(2011, 1, 20), 9.5)],
        expected={"revenue_total": 10.0, "account_months": 1, "order_days": 2,
                  "scorable_accounts": 1, "scorable_revenue_12m": 10.0},
    )
    wb = load_workbook(write_book(inputs, tmp_path / "mini.xlsx"))
    assert wb["Call List"]["B5"].value == 1
    assert _ref(wb, "CallCustomer") == ("Call List", "$B$5:$B$5")
