"""Write the call book .xlsx: live formulas, named ranges and check cells.

Python only writes inputs (the Data rows, each account's last order date and
usual gap, the row and column labels of the Summary) and formulas. Everything a reader acts on (days since last order,
overdue ratio, flag, trailing revenue, lookups, checks) is an Excel formula, so
changing the threshold or the as-of date in Excel changes the answer.

This module writes the Notes, Assumptions and Data sheets and puts the book
together in tab order; each other sheet has its own module (call_list_sheet,
lookup_sheet, summary_sheet, charts, backtest_sheet, sensitivity_sheet,
checks_sheet).
"""

from __future__ import annotations

import datetime as dt
import time
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment
from openpyxl.worksheet.datavalidation import DataValidation

from . import __version__
from .backtest_sheet import add_backtest_sheet
from .bookinputs import DATA_HEADERS, Account, AccountMonth, BookInputs
from .call_list_sheet import add_call_list_sheet
from .cadence import DEFAULT_THRESHOLD
from .charts import add_charts_sheet
from .checks_sheet import add_checks_sheet
from .lookup_sheet import add_lookup_sheet
from .owners import OWNER_LABEL, OWNERS
from .sensitivity_sheet import add_sensitivity_sheet
from .sheetstyle import BOLD, DATE_FMT, INPUT_FILL, MONEY_FMT, define_name, header_row, title
from .summary_sheet import add_pivot_sheet, add_summary_sheet

# Callers build BookInputs from Account and AccountMonth and start from
# DEFAULT_THRESHOLD, so all three can still be imported from here.
__all__ = ["DEFAULT_THRESHOLD", "Account", "AccountMonth", "BookInputs", "as_of_bounds", "write_book"]

# Guard rails on the yellow input cells.
THRESHOLD_MIN, THRESHOLD_MAX = 1.0, 10.0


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


def _notes_sheet(wb: Workbook, inputs: BookInputs) -> None:
    ws = wb.active
    ws.title = "Notes"
    title(ws, "Reorder call book")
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
        ws.cell(row=i, column=1, value=k).font = BOLD
        ws.cell(row=i, column=2, value=v).alignment = Alignment(wrap_text=True)


def _assumptions_sheet(wb: Workbook, inputs: BookInputs) -> None:
    ws = wb.create_sheet("Assumptions")
    title(ws, "Assumptions (yellow cells can be changed)")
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
        define_name(wb, name, ws.title, f"$B${r}")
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


def _data_sheet(wb: Workbook, inputs: BookInputs) -> int:
    ws = wb.create_sheet("Data")
    header_row(ws, 1, DATA_HEADERS, [13, 12, 11, 15, 20])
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
        define_name(wb, name, ws.title, f"${col}$2:${col}${last}")
    return last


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
    call_last = add_call_list_sheet(wb, inputs)
    add_lookup_sheet(wb, inputs, call_last)
    layout = add_summary_sheet(wb, inputs)
    t = time.perf_counter()
    table = add_pivot_sheet(wb, inputs)
    if timings is not None:
        timings["pivot"] = timings.get("pivot", 0.0) + time.perf_counter() - t
        _time_pivot_parts(table, timings)
    add_charts_sheet(wb, layout)
    if inputs.backtest is not None and inputs.backtest_settings is not None:
        add_backtest_sheet(wb, inputs.backtest, inputs.backtest_settings)
    if inputs.sensitivity is not None:
        add_sensitivity_sheet(wb, inputs.sensitivity)
    _data_sheet(wb, inputs)
    add_checks_sheet(wb, inputs, call_last)
    # Open on the call list.
    wb.active = wb.sheetnames.index("Call List")
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    if timings is not None:
        timings["total"] = time.perf_counter() - started
    return path
