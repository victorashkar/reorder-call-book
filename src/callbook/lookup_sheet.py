"""The Account Lookup sheet: type a customer ID, read its call-list row and 12-month history.

The call-list fields come back through XLOOKUP over the Call List named
ranges; the monthly history is SUMIFS over the Data sheet, so it also works
for an account that is not on the call list.
"""

from __future__ import annotations

from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .bookinputs import BookInputs
from .call_list_sheet import CALL_FIRST_ROW
from .owners import OWNER_LABEL
from .sheetstyle import BOLD, DATE_FMT, INPUT_FILL, MONEY_FMT, MONTH_FMT, define_name, header_cell, title


LOOKUP_FIELDS = [
    # label, formula, number format
    ("Rank on call list", '=_xlfn.XLOOKUP(LookupCustomer,CallCustomer,\'Call List\'!$A${f}:$A${l},"not on call list")', "0"),
    ("Country", '=_xlfn.XLOOKUP(LookupCustomer,CallCustomer,CallCountry,"not on call list")', "@"),
    (OWNER_LABEL, '=_xlfn.XLOOKUP(LookupCustomer,CallCustomer,CallOwner,"not on call list")', "@"),
    ("Order days", '=_xlfn.XLOOKUP(LookupCustomer,CallCustomer,CallOrders,"")', "0"),
    ("Last order", '=_xlfn.XLOOKUP(LookupCustomer,CallCustomer,CallLastOrder,"")', DATE_FMT),
    ("Usual gap (days)", '=_xlfn.XLOOKUP(LookupCustomer,CallCustomer,CallUsualGap,"")', "0.0"),
    ("Days since last order", '=_xlfn.XLOOKUP(LookupCustomer,CallCustomer,CallDaysSince,"")', "0"),
    ("Overdue ratio", '=_xlfn.XLOOKUP(LookupCustomer,CallCustomer,CallRatio,"")', "0.00"),
    ("Flag", '=_xlfn.XLOOKUP(LookupCustomer,CallCustomer,CallFlag,"")', "@"),
    ("Revenue last 12 months (GBP)", '=_xlfn.XLOOKUP(LookupCustomer,CallCustomer,CallRevenue12m,"")', MONEY_FMT),
    ("Revenue, all months in Data (GBP)", "=SUMIFS(DataRevenue,DataCustomer,LookupCustomer)", MONEY_FMT),
    ("Order days, all months in Data", "=SUMIFS(DataOrderDays,DataCustomer,LookupCustomer)", "0"),
]


def add_lookup_sheet(wb: Workbook, inputs: BookInputs, call_last: int) -> None:
    ws = wb.create_sheet("Account Lookup")
    title(ws, "Account lookup (type a customer ID in the yellow cell)")
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 18
    ws["A3"] = "Customer ID"
    ws["A3"].font = BOLD
    ws["B3"] = inputs.accounts[0].customer_id if inputs.accounts else None
    ws["B3"].fill = INPUT_FILL
    define_name(wb, "LookupCustomer", ws.title, "$B$3")
    if inputs.accounts:
        # A dropdown of the call list, in call order. An ID that is not on it only
        # warns, because the history below still works for accounts left off the list.
        ids = DataValidation(
            type="list", formula1="CallCustomer", allow_blank=False,
            showErrorMessage=True, showInputMessage=True, errorStyle="warning",
            errorTitle="Not on the call list",
            error=("This customer ID is not on the call list. Choose Yes to look it up anyway: "
                   "the 12-month history still reads the Data sheet."),
            promptTitle="Customer ID",
            prompt="Pick an account from the call list (overdue first) or type a customer ID.",
        )
        ids.add("B3")
        ws.add_data_validation(ids)
    ws["C3"] = '=IF(COUNTIF(CallCustomer,LookupCustomer)=0,"not on call list","on call list")'
    ws["C3"].font = BOLD
    for r, (label, formula, fmt) in enumerate(LOOKUP_FIELDS, start=5):
        ws.cell(row=r, column=1, value=label)
        cell = ws.cell(row=r, column=2,
                       value=formula.replace("{f}", str(CALL_FIRST_ROW)).replace("{l}", str(call_last)))
        cell.number_format = fmt
    _lookup_history(wb, ws)


HISTORY_MONTHS = 12
HISTORY_HEADER_ROW = 19  # Month | Order days | Revenue; the months start on the next row


def _lookup_history(wb: Workbook, ws) -> None:
    """The looked-up account's last 12 months, one row per month.

    Months are EDATE(WindowStart, 0..11), so the last row is the as-of month and
    the 12 rows cover the same window as "Revenue last 12 months". Each row is a
    SUMIFS over the Data sheet; a customer ID with no Data rows shows zeros.
    """
    top = HISTORY_HEADER_ROW
    ws.cell(row=top - 1, column=1,
            value="Last 12 months (from WindowStart on Assumptions to the as-of month)").font = BOLD
    for col, label in enumerate(["Month", "Order days", "Revenue (GBP)"], start=1):
        header_cell(ws, top, col, label, wrap=False)
    ws.column_dimensions["C"].width = 16
    first, last = top + 1, top + HISTORY_MONTHS
    for i in range(HISTORY_MONTHS):
        r = first + i
        ws.cell(row=r, column=1, value=f"=EDATE(WindowStart,{i})").number_format = MONTH_FMT
        ws.cell(row=r, column=2,
                value=f"=SUMIFS(DataOrderDays,DataCustomer,LookupCustomer,DataMonth,$A{r})").number_format = "0"
        ws.cell(row=r, column=3,
                value=f"=SUMIFS(DataRevenue,DataCustomer,LookupCustomer,DataMonth,$A{r})").number_format = MONEY_FMT
    total = last + 1
    ws.cell(row=total, column=1, value="12 months").font = BOLD
    for col, fmt in ((2, "0"), (3, MONEY_FMT)):
        letter = get_column_letter(col)
        cell = ws.cell(row=total, column=col, value=f"=SUM({letter}{first}:{letter}{last})")
        cell.number_format = fmt
        cell.font = BOLD
    for name, col in (("LookupHistMonth", "A"), ("LookupHistOrderDays", "B"), ("LookupHistRevenue", "C")):
        define_name(wb, name, ws.title, f"${col}${first}:${col}${last}")
