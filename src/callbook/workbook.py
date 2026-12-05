"""Write the call book .xlsx: live formulas, named ranges and check cells.

Python only writes inputs (the Data rows, each account's last order date and
usual gap, the row and column labels of the Summary) and formulas. Everything a reader acts on (days since last order,
overdue ratio, flag, trailing revenue, lookups, checks) is an Excel formula, so
changing the threshold or the as-of date in Excel changes the answer.
"""

from __future__ import annotations

import datetime as dt
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import TYPE_CHECKING

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from . import __version__
from .backtest_sheet import BacktestRow, BacktestSettings, add_backtest_sheet
from .sensitivity_sheet import add_sensitivity_sheet

if TYPE_CHECKING:  # sensitivity imports backtest, which imports this module
    from .sensitivity import SensitivityResult
from .charts import add_charts_sheet
from .owners import ALL_OWNERS, OWNER_LABEL, OWNERS, owner_for
from .pivot import PivotSpec, add_pivot

DEFAULT_THRESHOLD = 2.0

HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="305496")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
TITLE_FONT = Font(bold=True, size=14)
DATE_FMT = "yyyy-mm-dd"
MONEY_FMT = "#,##0.00"

CALL_FIRST_ROW = 5  # header on row 4

# Guard rails on the yellow input cells.
THRESHOLD_MIN, THRESHOLD_MAX = 1.0, 10.0
# Excel's built-in "light red fill with dark red text", used for OVERDUE rows and FAIL checks.
FLAG_FILL = PatternFill("solid", fgColor="FFC7CE", bgColor="FFC7CE")
FLAG_FONT = Font(color="9C0006")
FAIL_FONT = Font(color="9C0006", bold=True)


def as_of_bounds(as_of: dt.date) -> tuple[dt.date, dt.date]:
    """The as-of dates the workbook accepts without a rebuild.

    Earliest: the build's own as-of date. The Data sheet and each account's last
    order were cut at that date, so an earlier date would give negative days since
    last order. Latest: the last day of the month 11 months later, the last as-of
    date whose trailing 12-month window (WindowStart) still contains the build's
    as-of month; after that the window holds no Data rows and every revenue is 0.
    """
    y, m = divmod(as_of.month - 1 + 12, 12)  # first day of the month 12 months later
    first_after = dt.date(as_of.year + y, m + 1, 1)
    return as_of, first_after - dt.timedelta(days=1)


def _excel_date(d: dt.date) -> str:
    return f"DATE({d.year},{d.month},{d.day})"


@dataclass(frozen=True)
class AccountMonth:
    customer_id: int
    month_start: dt.date
    order_days: int
    revenue: float
    country: str  # as on the invoice lines


@dataclass(frozen=True)
class Account:
    customer_id: int
    country: str
    orders: int
    last_order: dt.date
    median_gap_days: float


@dataclass
class BookInputs:
    as_of: dt.date
    months: list[AccountMonth]
    accounts: list[Account]  # scorable accounts, already in call order
    expected: dict[str, float]  # totals computed in SQL, for the Checks sheet
    notes: list[tuple[str, str]] = field(default_factory=list)
    threshold: float = DEFAULT_THRESHOLD
    min_orders: int = 3
    min_gap: float = 0.0  # floor on the usual gap; the pipeline passes cadence.DEFAULT_MIN_GAP
    # One row per backtest cutoff; no Backtest sheet when None.
    backtest: list[BacktestRow] | None = None
    backtest_settings: BacktestSettings | None = None
    # The threshold x window grid; no Sensitivity sheet when None.
    sensitivity: SensitivityResult | None = None


def _name(wb: Workbook, name: str, sheet: str, ref: str) -> None:
    wb.defined_names[name] = DefinedName(name, attr_text=f"'{sheet}'!{ref}")


def _header(ws, row: int, labels: list[str], widths: list[int]) -> None:
    for col, (label, width) in enumerate(zip(labels, widths), start=1):
        cell = ws.cell(row=row, column=col, value=label)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(col)].width = width


def _notes_sheet(wb: Workbook, inputs: BookInputs) -> None:
    ws = wb.active
    ws.title = "Notes"
    ws["A1"] = "Reorder call book"
    ws["A1"].font = TITLE_FONT
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 100
    rows = [
        ("Version", f"reorder-call-book {__version__}. CHANGELOG.md in the repository lists "
                    "what changed in each version."),
        ("What this is", "Accounts judged against their own ordering rhythm: days since last order "
                         "divided by the account's median gap between order days, or by the "
                         "minimum usual gap on Assumptions if that is larger."),
        ("Data", "UCI Online Retail II (Chen, D., 2012), CC BY 4.0, "
                 "https://archive.ics.uci.edu/dataset/502/online+retail+ii"),
        ("Whose data", "Public research data from one UK online retailer, 2009-2011. "
                       "Not the data or work of any employer."),
        ("Caution", "No order in a window is not proof that a customer was lost."),
        (OWNER_LABEL, f"The source has no sales reps. Each account is given one of {len(OWNERS)} "
                      "made-up names by a hash of its customer ID, so it keeps the same owner on "
                      "every build. Use it to split the call list, not as a fact about the customer."),
        ("Country", "Data and the top of Summary use the country on the invoice lines, so revenue "
                    "counts in the market it was billed to. The Call List and the bottom of Summary "
                    "use each account's main country (the one on most of its lines)."),
        *inputs.notes,
    ]
    for i, (k, v) in enumerate(rows, start=3):
        ws.cell(row=i, column=1, value=k).font = Font(bold=True)
        ws.cell(row=i, column=2, value=v).alignment = Alignment(wrap_text=True)


def _assumptions_sheet(wb: Workbook, inputs: BookInputs) -> None:
    ws = wb.create_sheet("Assumptions")
    ws["A1"] = "Assumptions (yellow cells can be changed)"
    ws["A1"].font = TITLE_FONT
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 80
    rows = [
        ("As-of date", inputs.as_of, DATE_FMT, "AsOfDate", True,
         "Days since last order are counted to this date. Accepted: the build's as-of date "
         "to the end of the month 11 months later (the trailing window must reach the data)."),
        ("Overdue threshold (x usual gap)", inputs.threshold, "0.00", "OverdueThreshold", True,
         "An account is OVERDUE when days since last order / MAX(usual gap, minimum usual gap) >= this. "
         "Accepted: 1 to 10."),
        ("Minimum usual gap (days)", inputs.min_gap, "0", "MinGap", True,
         "Floor on the usual gap, so an account that orders every 2-3 days is not flagged "
         "after a few quiet days. 0 = no floor. Default chosen from the gap-floor backtest."),
        ("Minimum order days to score", inputs.min_orders, "0", "MinOrders", False,
         "Applied when the book was built: accounts with fewer order days are left off."),
        ("Trailing 12-month window starts", "=EDATE(DATE(YEAR(AsOfDate),MONTH(AsOfDate),1),-11)",
         DATE_FMT, "WindowStart", False,
         "The as-of month and the 11 months before it."),
    ]
    for r, (label, value, fmt, name, editable, note) in enumerate(rows, start=3):
        ws.cell(row=r, column=1, value=label)
        cell = ws.cell(row=r, column=2, value=value)
        cell.number_format = fmt
        if editable:
            cell.fill = INPUT_FILL
        ws.cell(row=r, column=3, value=note)
        _name(wb, name, ws.title, f"$B${r}")
    _assumption_validations(ws, inputs)


def _assumption_validations(ws, inputs: BookInputs) -> None:
    """Reject an as-of date outside the data's reach and a threshold outside 1 to 10."""
    earliest, latest = as_of_bounds(inputs.as_of)
    as_of = DataValidation(
        type="date", operator="between", formula1=_excel_date(earliest), formula2=_excel_date(latest),
        allow_blank=False, showErrorMessage=True, showInputMessage=True, errorStyle="stop",
        errorTitle="As-of date out of range",
        error=(f"Enter a date from {earliest.isoformat()} to {latest.isoformat()}. The data stops at "
               f"{earliest.isoformat()}; for an earlier date, rebuild with callbook build --as-of."),
        promptTitle="As-of date",
        prompt=f"A date from {earliest.isoformat()} to {latest.isoformat()}.",
    )
    as_of.add("B3")
    threshold = DataValidation(
        type="decimal", operator="between", formula1=str(THRESHOLD_MIN), formula2=str(THRESHOLD_MAX),
        allow_blank=False, showErrorMessage=True, showInputMessage=True, errorStyle="stop",
        errorTitle="Threshold out of range",
        error=("Enter a number from 1 to 10. Below 1 an account is flagged before its usual gap "
               "has passed."),
        promptTitle="Overdue threshold",
        prompt="A number from 1 to 10 (times the usual gap). Default 2.",
    )
    threshold.add("B4")
    ws.add_data_validation(as_of)
    ws.add_data_validation(threshold)


DATA_HEADERS = ["Customer ID", "Month", "Order days", "Revenue (GBP)", "Country"]


def _data_sheet(wb: Workbook, inputs: BookInputs) -> int:
    ws = wb.create_sheet("Data")
    _header(ws, 1, DATA_HEADERS, [13, 12, 11, 15, 20])
    for r, m in enumerate(inputs.months, start=2):
        ws.cell(row=r, column=1, value=m.customer_id)
        ws.cell(row=r, column=2, value=m.month_start).number_format = DATE_FMT
        ws.cell(row=r, column=3, value=m.order_days)
        ws.cell(row=r, column=4, value=m.revenue).number_format = MONEY_FMT
        ws.cell(row=r, column=5, value=m.country)
    last = len(inputs.months) + 1
    ws.freeze_panes = "A2"
    for name, col in [("DataCustomer", "A"), ("DataMonth", "B"),
                      ("DataOrderDays", "C"), ("DataRevenue", "D"), ("DataCountry", "E")]:
        _name(wb, name, ws.title, f"${col}$2:${col}${last}")
    return last


CALL_COLUMNS = [
    # header, width, named range
    ("Rank", 6, None),
    ("Customer ID", 12, "CallCustomer"),
    ("Country", 18, "CallCountry"),
    ("Order days", 9, "CallOrders"),
    ("Last order", 12, "CallLastOrder"),
    ("Usual gap (days, median)", 12, "CallUsualGap"),
    ("Days since last order", 11, "CallDaysSince"),
    ("Overdue ratio", 10, "CallRatio"),
    ("Flag", 11, "CallFlag"),
    ("Revenue last 12 months (GBP)", 15, "CallRevenue12m"),
    ("Revenue at risk (GBP)", 15, "CallAtRisk"),
    (OWNER_LABEL, 20, "CallOwner"),
]
CALL_LAST_COL = get_column_letter(len(CALL_COLUMNS))


def _call_list_sheet(wb: Workbook, inputs: BookInputs) -> int:
    ws = wb.create_sheet("Call List")
    ws["A1"] = "Call list: accounts past their own usual ordering gap"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "Overdue accounts"
    ws["C2"] = '=COUNTIF(CallFlag,"OVERDUE")'
    ws["E2"] = "Revenue at risk"
    ws["F2"] = "=SUM(CallAtRisk)"
    ws["F2"].number_format = MONEY_FMT
    ws["H2"] = "Threshold"
    ws["I2"] = "=OverdueThreshold"
    # Owner filter: pick one synthetic owner to see that owner's share of the totals.
    ws["A3"] = "Owner filter (synthetic)"
    ws["C3"] = ALL_OWNERS
    ws["C3"].fill = INPUT_FILL
    _name(wb, "OwnerFilter", ws.title, "$C$3")
    choices = DataValidation(type="list", formula1='"' + ",".join((ALL_OWNERS, *OWNERS)) + '"',
                             allow_blank=False)
    choices.add("C3")
    ws.add_data_validation(choices)
    ws["E3"] = "Owner's revenue at risk"
    ws["F3"] = '=IF(OwnerFilter="All",SUM(CallAtRisk),SUMIFS(CallAtRisk,CallOwner,OwnerFilter))'
    ws["F3"].number_format = MONEY_FMT
    ws["H3"] = "Owner's overdue"
    ws["I3"] = ('=IF(OwnerFilter="All",COUNTIF(CallFlag,"OVERDUE"),'
                'COUNTIFS(CallFlag,"OVERDUE",CallOwner,OwnerFilter))')
    ws["K3"] = OWNER_LABEL + ": made-up names, see Notes."
    for ref in ("A2", "E2", "H2", "A3", "E3", "H3"):
        ws[ref].font = Font(bold=True)

    _header(ws, 4, [c[0] for c in CALL_COLUMNS], [c[1] for c in CALL_COLUMNS])
    ws.row_dimensions[4].height = 45
    for i, a in enumerate(inputs.accounts):
        r = CALL_FIRST_ROW + i
        ws.cell(row=r, column=1, value=i + 1)
        ws.cell(row=r, column=2, value=a.customer_id)
        ws.cell(row=r, column=3, value=a.country)
        ws.cell(row=r, column=4, value=a.orders)
        ws.cell(row=r, column=5, value=a.last_order).number_format = DATE_FMT
        ws.cell(row=r, column=6, value=a.median_gap_days).number_format = "0.0"
        ws.cell(row=r, column=7, value=f"=AsOfDate-E{r}").number_format = "0"
        ws.cell(row=r, column=8, value=f'=IF(MAX(F{r},MinGap)>0,G{r}/MAX(F{r},MinGap),"")').number_format = "0.00"
        ws.cell(row=r, column=9, value=f'=IF(H{r}>=OverdueThreshold,"OVERDUE","")')
        ws.cell(row=r, column=10, value=(
            f'=SUMIFS(DataRevenue,DataCustomer,B{r},'
            f'DataMonth,">="&WindowStart,DataMonth,"<="&AsOfDate)'
        )).number_format = MONEY_FMT
        ws.cell(row=r, column=11, value=f'=IF(I{r}="OVERDUE",J{r},0)').number_format = MONEY_FMT
        ws.cell(row=r, column=12, value=owner_for(a.customer_id))
    last = CALL_FIRST_ROW + len(inputs.accounts) - 1
    for col, (_, _, name) in enumerate(CALL_COLUMNS, start=1):
        if name:
            letter = get_column_letter(col)
            _name(wb, name, ws.title, f"${letter}${CALL_FIRST_ROW}:${letter}${last}")
    ws.freeze_panes = f"C{CALL_FIRST_ROW}"
    ws.auto_filter.ref = f"A4:{CALL_LAST_COL}{last}"
    if inputs.accounts:
        # Shade the whole row of every OVERDUE account; it follows the threshold.
        ws.conditional_formatting.add(
            f"A{CALL_FIRST_ROW}:{CALL_LAST_COL}{last}",
            FormulaRule(formula=[f'$I{CALL_FIRST_ROW}="OVERDUE"'], fill=FLAG_FILL, font=FLAG_FONT))
    return last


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


def _lookup_sheet(wb: Workbook, inputs: BookInputs, call_last: int) -> None:
    ws = wb.create_sheet("Account Lookup")
    ws["A1"] = "Account lookup (type a customer ID in the yellow cell)"
    ws["A1"].font = TITLE_FONT
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 18
    ws["A3"] = "Customer ID"
    ws["A3"].font = Font(bold=True)
    ws["B3"] = inputs.accounts[0].customer_id if inputs.accounts else None
    ws["B3"].fill = INPUT_FILL
    _name(wb, "LookupCustomer", ws.title, "$B$3")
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
    ws["C3"].font = Font(bold=True)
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
            value="Last 12 months (from WindowStart on Assumptions to the as-of month)").font = Font(bold=True)
    for col, label in enumerate(["Month", "Order days", "Revenue (GBP)"], start=1):
        cell = ws.cell(row=top, column=col, value=label)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
    ws.column_dimensions["C"].width = 16
    first, last = top + 1, top + HISTORY_MONTHS
    for i in range(HISTORY_MONTHS):
        r = first + i
        ws.cell(row=r, column=1, value=f"=EDATE(WindowStart,{i})").number_format = "mmm yyyy"
        ws.cell(row=r, column=2,
                value=f"=SUMIFS(DataOrderDays,DataCustomer,LookupCustomer,DataMonth,$A{r})").number_format = "0"
        ws.cell(row=r, column=3,
                value=f"=SUMIFS(DataRevenue,DataCustomer,LookupCustomer,DataMonth,$A{r})").number_format = MONEY_FMT
    total = last + 1
    ws.cell(row=total, column=1, value="12 months").font = Font(bold=True)
    for col, fmt in ((2, "0"), (3, MONEY_FMT)):
        letter = get_column_letter(col)
        cell = ws.cell(row=total, column=col, value=f"=SUM({letter}{first}:{letter}{last})")
        cell.number_format = fmt
        cell.font = Font(bold=True)
    for name, col in (("LookupHistMonth", "A"), ("LookupHistOrderDays", "B"), ("LookupHistRevenue", "C")):
        _name(wb, name, ws.title, f"${col}${first}:${col}${last}")


SUMMARY_HEADER_ROW = 5  # revenue by country and month; countries start on the next row


def summary_countries(months: list[AccountMonth]) -> list[str]:
    """Countries in the Data rows, largest total revenue first (ties: alphabetical)."""
    totals: dict[str, float] = {}
    for m in months:
        totals[m.country] = totals.get(m.country, 0.0) + m.revenue
    return sorted(totals, key=lambda c: (-round(totals[c], 2), c))


def summary_months(months: list[AccountMonth]) -> list[dt.date]:
    """Every calendar month from the first to the last Data month, gaps included."""
    if not months:
        return []
    first = min(m.month_start for m in months)
    last = max(m.month_start for m in months)
    out, y, mo = [], first.year, first.month
    while (y, mo) <= (last.year, last.month):
        out.append(dt.date(y, mo, 1))
        y, mo = (y + 1, 1) if mo == 12 else (y, mo + 1)
    return out


def summary_months_present(months: list[AccountMonth]) -> list[dt.date]:
    """Months that have at least one Data row, in order (a pivot shows only these)."""
    return sorted({m.month_start for m in months})


@dataclass(frozen=True)
class SummaryLayout:
    """Where the Summary sheet put its blocks, so the Charts sheet can point at them."""
    month_header_row: int  # month labels, columns first_month_col..last_month_col
    first_month_col: int
    last_month_col: int
    revenue_total_row: int  # "All countries" revenue per month (SUM of the SUMIFS cells)
    call_first_row: int  # call list by country: country in A, revenue at risk in E
    call_last_row: int


def _summary_sheet(wb: Workbook, inputs: BookInputs) -> SummaryLayout:
    """Totals by market. Python writes only the labels; every number is SUMIFS/COUNTIFS."""
    ws = wb.create_sheet("Summary")
    ws["A1"] = "Summary: revenue by country"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("Every number is a SUMIFS or COUNTIFS over the Data and Call List named ranges. "
                "The Checks sheet compares the grand total with SQL.")
    countries = summary_countries(inputs.months)
    months = summary_months(inputs.months)
    n = len(countries)

    # Part 1: revenue by country (rows) and month (columns), from the Data sheet.
    top = SUMMARY_HEADER_ROW
    ws.cell(row=top - 1, column=1, value="Revenue by country and month (GBP), "
                                         "country as on the invoice lines").font = Font(bold=True)
    _header(ws, top, ["Country", "Total"], [24, 16])
    month_col0 = 3
    for j, month in enumerate(months):
        col = month_col0 + j
        cell = ws.cell(row=top, column=col, value=month)
        cell.number_format = "mmm yyyy"
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        ws.column_dimensions[get_column_letter(col)].width = 12
    last_col = get_column_letter(month_col0 + len(months) - 1) if months else "B"
    first_row, last_row = top + 1, top + n
    for i, country in enumerate(countries):
        r = first_row + i
        ws.cell(row=r, column=1, value=country)
        ws.cell(row=r, column=2, value=f"=SUM(C{r}:{last_col}{r})").number_format = MONEY_FMT
        for j in range(len(months)):
            col = get_column_letter(month_col0 + j)
            ws[f"{col}{r}"] = f"=SUMIFS(DataRevenue,DataCountry,$A{r},DataMonth,{col}${top})"
            ws[f"{col}{r}"].number_format = MONEY_FMT
    total_row = last_row + 1
    ws.cell(row=total_row, column=1, value="All countries").font = Font(bold=True)
    for col in range(2, month_col0 + len(months)):
        letter = get_column_letter(col)
        cell = ws.cell(row=total_row, column=col, value=f"=SUM({letter}{first_row}:{letter}{last_row})")
        cell.number_format = MONEY_FMT
        cell.font = Font(bold=True)
    _name(wb, "SummaryRevenueTotal", ws.title, f"$B${total_row}")

    # Part 2: the call list by each account's main country. Moves with the threshold.
    head = total_row + 3
    ws.cell(row=head - 1, column=1, value="Call list by country, account's main country "
                                          "(changes with the overdue threshold)").font = Font(bold=True)
    labels = ["Country", "Accounts on call list", "Overdue accounts",
              "Revenue last 12 months (GBP)", "Revenue at risk (GBP)"]
    for col, label in enumerate(labels, start=1):
        cell = ws.cell(row=head, column=col, value=label)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[head].height = 45
    for i, country in enumerate(countries):
        r = head + 1 + i
        ws.cell(row=r, column=1, value=country)
        ws.cell(row=r, column=2, value=f"=COUNTIFS(CallCountry,$A{r})")
        ws.cell(row=r, column=3, value=f'=COUNTIFS(CallCountry,$A{r},CallFlag,"OVERDUE")')
        ws.cell(row=r, column=4, value=f"=SUMIFS(CallRevenue12m,CallCountry,$A{r})").number_format = MONEY_FMT
        ws.cell(row=r, column=5, value=f"=SUMIFS(CallAtRisk,CallCountry,$A{r})").number_format = MONEY_FMT
    call_total = head + n + 1
    ws.cell(row=call_total, column=1, value="All countries").font = Font(bold=True)
    for col in range(2, 6):
        letter = get_column_letter(col)
        cell = ws.cell(row=call_total, column=col, value=f"=SUM({letter}{head + 1}:{letter}{head + n})")
        cell.font = Font(bold=True)
        if col >= 4:
            cell.number_format = MONEY_FMT
    _name(wb, "SummaryAtRiskTotal", ws.title, f"$E${call_total}")
    ws.freeze_panes = f"B{first_row}"
    return SummaryLayout(month_header_row=top, first_month_col=month_col0,
                         last_month_col=month_col0 + len(months) - 1, revenue_total_row=total_row,
                         call_first_row=head + 1, call_last_row=head + n)


PIVOT_ANCHOR_ROW = 5  # top-left cell of the pivot table on the Pivot sheet
PIVOT_VALUE_CAPTION = "Sum of Revenue (GBP)"


def _pivot_sheet(wb: Workbook, inputs: BookInputs):
    """A native pivot table over the whole Data range: country down, month across, sum of revenue."""
    ws = wb.create_sheet("Pivot")
    ws["A1"] = "Pivot: revenue by country and month"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = ("A native Excel pivot table over the whole Data sheet. Its cache is set to refresh "
                "when the file opens; right-click it and choose Refresh after changing the Data sheet.")
    ws["A3"] = ("Same numbers as the top of the Summary sheet, built by the pivot engine instead of "
                "SUMIFS. Checks reads its grand total with GETPIVOTDATA and compares it with SQL.")
    rows = [(m.customer_id, m.month_start, m.order_days, m.revenue, m.country) for m in inputs.months]
    spec = PivotSpec(
        headers=DATA_HEADERS, rows=rows,
        row_field=DATA_HEADERS.index("Country"), col_field=DATA_HEADERS.index("Month"),
        value_field=DATA_HEADERS.index("Revenue (GBP)"),
        row_order=summary_countries(inputs.months), col_order=summary_months_present(inputs.months),
        value_caption=PIVOT_VALUE_CAPTION,
    )
    table = add_pivot(ws, spec, "Data", PIVOT_ANCHOR_ROW, MONEY_FMT, "mmm yyyy")
    ws.column_dimensions["A"].width = 24
    for col in range(2, len(spec.col_order) + 3):
        ws.column_dimensions[get_column_letter(col)].width = 13
    return table


# label, numerator range, denominator range, key of the Python result in BookInputs.expected
BACKTEST_CHECKS = [
    ("Backtest pooled precision, cadence rule", "BtCadenceHits", "BtListed", "backtest_precision_cadence"),
    ("Backtest pooled precision, flat rule", "BtFlatHits", "BtListed", "backtest_precision_flat"),
    ("Backtest pooled recall, cadence rule", "BtCadenceHits", "BtNoOrder", "backtest_recall_cadence"),
    ("Backtest pooled recall, flat rule", "BtFlatHits", "BtNoOrder", "backtest_recall_flat"),
    ("Backtest pooled revenue captured, cadence rule", "BtCadenceRevenue", "BtNoOrderRevenue",
     "backtest_revenue_cadence"),
    ("Backtest pooled revenue captured, flat rule", "BtFlatRevenue", "BtNoOrderRevenue",
     "backtest_revenue_flat"),
]


def _backtest_checks(inputs: BookInputs) -> list[tuple[str, str, float, str]]:
    """Pooled rates recomputed with SUMPRODUCT over the full-window rows, against Python.

    The Backtest sheet's own pooled row uses SUMIFS; these use SUMPRODUCT, a second
    route to the same sums. A rate Python could not compute (no full window, or an
    empty denominator) gets no check row.
    """
    if not inputs.backtest:
        return []
    full = '--(BtFull="yes")'
    return [
        (label, f"=SUMPRODUCT({full},{num})/SUMPRODUCT({full},{den})", inputs.expected[key], "0.0000%")
        for label, num, den, key in BACKTEST_CHECKS
        if inputs.expected.get(key) is not None
    ]


def _checks_sheet(wb: Workbook, inputs: BookInputs, call_last: int) -> None:
    ws = wb.create_sheet("Checks")
    ws["A1"] = "Checks: workbook totals against the SQL pipeline"
    ws["A1"].font = TITLE_FONT
    _header(ws, 3, ["Check", "Workbook", "Expected (SQL)", "Difference", "Result"], [44, 16, 16, 12, 10])
    e = inputs.expected
    checks = [
        ("Data sheet revenue total (GBP)", "=SUM(DataRevenue)", e["revenue_total"], MONEY_FMT),
        ("Data sheet account-month rows", "=COUNTA(DataCustomer)", e["account_months"], "0"),
        ("Data sheet order days", "=SUM(DataOrderDays)", e["order_days"], "0"),
        ("Summary sheet grand total revenue (GBP)", "=SummaryRevenueTotal",
         e["summary_revenue_total"], MONEY_FMT),
        ("Pivot table grand total revenue (GBP)",
         f'=GETPIVOTDATA("{PIVOT_VALUE_CAPTION}",Pivot!$A${PIVOT_ANCHOR_ROW})',
         e["summary_revenue_total"], MONEY_FMT),
        ("Accounts on call list", "=COUNTA(CallCustomer)", e["scorable_accounts"], "0"),
        ("Call list revenue last 12 months (GBP)", "=SUM(CallRevenue12m)", e["scorable_revenue_12m"], MONEY_FMT),
        ("Error values on call list", f"=SUMPRODUCT(--ISERROR('Call List'!A{CALL_FIRST_ROW}:{CALL_LAST_COL}{call_last}))", 0, "0"),
    ]
    checks = [(*c, False) for c in checks] + [(*c, True) for c in _backtest_checks(inputs)]
    first = 4
    for r, (label, formula, expected, fmt, is_rate) in enumerate(checks, start=first):
        ws.cell(row=r, column=1, value=label)
        ws.cell(row=r, column=2, value=formula).number_format = fmt
        ws.cell(row=r, column=3, value=expected).number_format = fmt
        if is_rate:
            # A rate must agree with Python to 6 decimal places (0.0001 percentage points).
            ws.cell(row=r, column=4, value=f"=B{r}-C{r}").number_format = "0.000000"
            ws.cell(row=r, column=5, value=f'=IF(ABS(D{r})<0.0000005,"PASS","FAIL")')
        else:
            ws.cell(row=r, column=4, value=f"=ROUND(B{r}-C{r},2)").number_format = fmt
            ws.cell(row=r, column=5, value=f'=IF(ABS(D{r})<0.005,"PASS","FAIL")')
    last = first + len(checks) - 1
    ws.cell(row=last + 2, column=1, value="All checks").font = Font(bold=True)
    ws.cell(row=last + 2, column=5,
            value=f'=IF(COUNTIF(E{first}:E{last},"PASS")={len(checks)},"PASS","FAIL")').font = Font(bold=True)
    _name(wb, "ChecksAll", ws.title, f"$E${last + 2}")
    # Any FAIL, on a check row or the "All checks" cell, shows in red.
    ws.conditional_formatting.add(
        f"E{first}:E{last + 2}",
        CellIsRule(operator="equal", formula=['"FAIL"'], fill=FLAG_FILL, font=FAIL_FONT))


def _time_pivot_parts(table, timings: dict[str, float]) -> None:
    """Add the time openpyxl spends writing the pivot table, its cache definition and
    its cache records into the zip (TableDefinition._write does all three) to
    timings["pivot"]. Only this one table object is wrapped."""
    write = table._write

    def timed(archive, manifest):
        t = time.perf_counter()
        write(archive, manifest)
        timings["pivot"] = timings.get("pivot", 0.0) + time.perf_counter() - t

    table._write = timed


def write_book(inputs: BookInputs, path: Path, timings: dict[str, float] | None = None) -> Path:
    """Write the workbook. If `timings` is a dict, the seconds spent on the pivot
    (building its sheet and cache in memory, then writing its parts) go into
    timings["pivot"] and the whole call into timings["total"]."""
    started = time.perf_counter()
    wb = Workbook()
    _notes_sheet(wb, inputs)
    _assumptions_sheet(wb, inputs)
    call_last = _call_list_sheet(wb, inputs)
    _lookup_sheet(wb, inputs, call_last)
    layout = _summary_sheet(wb, inputs)
    t = time.perf_counter()
    table = _pivot_sheet(wb, inputs)
    if timings is not None:
        timings["pivot"] = timings.get("pivot", 0.0) + time.perf_counter() - t
        _time_pivot_parts(table, timings)
    add_charts_sheet(wb, layout)
    if inputs.backtest is not None and inputs.backtest_settings is not None:
        add_backtest_sheet(wb, inputs.backtest, inputs.backtest_settings)
    if inputs.sensitivity is not None:
        add_sensitivity_sheet(wb, inputs.sensitivity)
    _data_sheet(wb, inputs)
    _checks_sheet(wb, inputs, call_last)
    # Open on the call list.
    wb.active = wb.sheetnames.index("Call List")
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    if timings is not None:
        timings["total"] = time.perf_counter() - started
    return path
