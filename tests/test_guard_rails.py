"""Data validation on the input cells and conditional formatting on the flags.

The rules are read back from the saved .xlsx (openpyxl parses the sheet XML), so
these tests see what Excel will see. One test reads them back again from the copy
LibreOffice wrote, to show a second engine understood them.
"""

import datetime as dt

import pytest
from openpyxl import load_workbook

from callbook.pipeline import build
from callbook.recalc import recalculate
from callbook.bookinputs import Account, AccountMonth, BookInputs
from callbook.call_list_sheet import CALL_FIRST_ROW
from callbook.workbook import as_of_bounds, write_book
from conftest import EXTRACT_CSV


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("guard") / "book.xlsx"
    result = build(EXTRACT_CSV, path)
    return result, load_workbook(path)


def validations(ws):
    """{cell range: rule} for every data validation on a sheet."""
    return {str(dv.sqref): dv for dv in ws.data_validations.dataValidation}


def cf_rules(ws):
    """[(range, rule)] for every conditional format on a sheet."""
    return [(str(cf.sqref), rule) for cf in ws.conditional_formatting for rule in cf.rules]


# --- as-of date bounds, worked by hand ---------------------------------------

def test_as_of_bounds_by_hand():
    # Extract build: data stops 2011-12-08. As of 2012-11-30, WindowStart is
    # EDATE(2012-11-01, -11) = 2011-12-01, which still holds the December rows;
    # as of 2012-12-01 it would be 2012-01-01 and hold none.
    assert as_of_bounds(dt.date(2011, 12, 8)) == (dt.date(2011, 12, 8), dt.date(2012, 11, 30))
    # Full data stops 2011-12-09: same month, same latest date.
    assert as_of_bounds(dt.date(2011, 12, 9)) == (dt.date(2011, 12, 9), dt.date(2012, 11, 30))
    # A January build ends in December of the same year; a leap day rolls to January.
    assert as_of_bounds(dt.date(2011, 1, 31)) == (dt.date(2011, 1, 31), dt.date(2011, 12, 31))
    assert as_of_bounds(dt.date(2012, 2, 29)) == (dt.date(2012, 2, 29), dt.date(2013, 1, 31))


# --- data validation ----------------------------------------------------------

def test_threshold_is_a_decimal_from_1_to_10(built):
    _, wb = built
    dv = validations(wb["Assumptions"])["B4"]
    assert wb.defined_names["OverdueThreshold"].attr_text == "'Assumptions'!$B$4"
    assert (dv.type, dv.operator, dv.formula1, dv.formula2) == ("decimal", "between", "1.0", "10.0")
    assert dv.errorStyle == "stop" and dv.showErrorMessage and not dv.allow_blank
    assert "1 to 10" in dv.error


def test_as_of_date_runs_from_the_build_date_to_eleven_months_on(built):
    result, wb = built
    assert result.as_of == dt.date(2011, 12, 8)
    dv = validations(wb["Assumptions"])["B3"]
    assert wb.defined_names["AsOfDate"].attr_text == "'Assumptions'!$B$3"
    assert (dv.type, dv.operator) == ("date", "between")
    assert (dv.formula1, dv.formula2) == ("DATE(2011,12,8)", "DATE(2012,11,30)")
    assert dv.errorStyle == "stop" and dv.showErrorMessage and not dv.allow_blank
    assert "2011-12-08 to 2012-11-30" in dv.error


def test_only_the_two_editable_assumptions_are_validated(built):
    _, wb = built
    assert sorted(validations(wb["Assumptions"])) == ["B3", "B4"]


def test_lookup_id_is_a_list_of_the_call_list_ids_that_warns(built):
    result, wb = built
    ws = wb["Account Lookup"]
    (dv,) = ws.data_validations.dataValidation
    assert str(dv.sqref) == "B3"
    assert wb.defined_names["LookupCustomer"].attr_text == "'Account Lookup'!$B$3"
    assert (dv.type, dv.formula1) == ("list", "CallCustomer")
    last = CALL_FIRST_ROW + len(result.inputs.accounts) - 1
    assert wb.defined_names["CallCustomer"].attr_text == f"'Call List'!$B${CALL_FIRST_ROW}:$B${last}"
    # Warning, not stop: an ID left off the call list can still be looked up.
    assert dv.errorStyle == "warning" and dv.showErrorMessage
    # The default lookup ID is the first entry of the list.
    assert ws["B3"].value == wb["Call List"][f"B{CALL_FIRST_ROW}"].value


def test_owner_filter_keeps_its_own_dropdown(built):
    _, wb = built
    assert list(validations(wb["Call List"])) == ["C3"]


# --- conditional formatting -----------------------------------------------------

def test_overdue_rows_are_shaded_across_the_call_list(built):
    result, wb = built
    ((rng, rule),) = cf_rules(wb["Call List"])
    last = CALL_FIRST_ROW + len(result.inputs.accounts) - 1
    assert rng == f"A{CALL_FIRST_ROW}:L{last}"
    assert rule.type == "expression"
    # Column I is absolute, the row relative, so each row reads its own Flag cell.
    assert rule.formula == [f'$I{CALL_FIRST_ROW}="OVERDUE"']
    assert wb["Call List"].cell(row=CALL_FIRST_ROW - 1, column=9).value == "Flag"
    assert rule.dxf.fill.fgColor.rgb.endswith("FFC7CE")


def test_fail_is_red_on_every_check_and_the_total(built):
    _, wb = built
    ws = wb["Checks"]
    ((rng, rule),) = cf_rules(ws)
    total = wb.defined_names["ChecksAll"].attr_text.split("$")[-1]
    assert rng == f"E4:E{total}"
    assert ws["E3"].value == "Result" and ws[f"A{total}"].value == "All checks"
    assert (rule.type, rule.operator, rule.formula) == ("cellIs", "equal", ['"FAIL"'])
    assert rule.dxf.fill.fgColor.rgb.endswith("FFC7CE") and rule.dxf.font.b


def test_an_empty_call_list_gets_no_rules_over_empty_ranges(tmp_path):
    inputs = BookInputs(
        as_of=dt.date(2011, 12, 8),
        months=[AccountMonth(1, dt.date(2011, 12, 1), 1, 10.0, "United Kingdom")],
        accounts=[],
        expected={"revenue_total": 10.0, "account_months": 1, "order_days": 1, "scorable_accounts": 0,
                  "scorable_revenue_12m": 0.0, "summary_revenue_total": 10.0},
    )
    wb = load_workbook(write_book(inputs, tmp_path / "empty.xlsx"))
    assert cf_rules(wb["Call List"]) == []
    assert wb["Account Lookup"].data_validations.dataValidation == []
    assert sorted(validations(wb["Assumptions"])) == ["B3", "B4"]


def test_rules_hand_checked_on_three_accounts(tmp_path, soffice):
    """Three accounts as of 2011-12-08, gap 10 days each (above no floor):
    last order 2011-11-08 -> 30 days, ratio 3.0, OVERDUE;
    last order 2011-11-23 -> 15 days, ratio 1.5, not;
    last order 2011-11-18 -> 20 days, ratio 2.0, OVERDUE (>= 2).
    So rows 5 and 7 of the Call List match the shading rule and row 6 does not."""
    as_of = dt.date(2011, 12, 8)
    accounts = [Account(101, "United Kingdom", 5, dt.date(2011, 11, 8), 10.0),
                Account(102, "United Kingdom", 5, dt.date(2011, 11, 23), 10.0),
                Account(103, "United Kingdom", 5, dt.date(2011, 11, 18), 10.0)]
    months = [AccountMonth(a.customer_id, dt.date(2011, 11, 1), 5, 100.0, "United Kingdom") for a in accounts]
    inputs = BookInputs(as_of=as_of, months=months, accounts=accounts,
                        expected={"revenue_total": 300.0, "account_months": 3, "order_days": 15,
                                  "scorable_accounts": 3, "scorable_revenue_12m": 300.0,
                                  "summary_revenue_total": 300.0})
    path = write_book(inputs, tmp_path / "three.xlsx")
    ((rng, rule),) = cf_rules(load_workbook(path)["Call List"])
    assert rng == "A5:L7" and rule.formula == ['$I5="OVERDUE"']

    out = recalculate(path, tmp_path / "out", soffice)
    values = load_workbook(out, data_only=True)
    flags = [values["Call List"][f"I{r}"].value for r in (5, 6, 7)]
    assert flags == ["OVERDUE", None, "OVERDUE"]  # LibreOffice saves "" as an empty cell
    assert values["Checks"]["E4"].value == "PASS"

    # LibreOffice wrote its own copy of the rules; they survive the round trip.
    again = load_workbook(out)
    assert [(r, x.formula) for r, x in cf_rules(again["Call List"])] == [("A5:L7", ['$I5="OVERDUE"'])]
    assert [(r, x.operator, x.formula) for r, x in cf_rules(again["Checks"])] == [
        (f"E4:E{again.defined_names['ChecksAll'].attr_text.split('$')[-1]}", "equal", ['"FAIL"'])]
    dv = validations(again["Assumptions"])
    assert (dv["B4"].type, float(dv["B4"].formula1), float(dv["B4"].formula2)) == ("decimal", 1.0, 10.0)
    assert dv["B3"].type == "date"
    assert again["Account Lookup"].data_validations.dataValidation[0].type == "list"
