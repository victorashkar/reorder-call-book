"""The Checks sheet: workbook totals against the SQL pipeline and Python, PASS or FAIL.

Each row puts a workbook formula beside the number SQL or Python computed for
the same thing. Totals must agree to the penny; backtest rates to six decimal
places. "All checks" is PASS only when every row is.
"""

from __future__ import annotations

from openpyxl.formatting.rule import CellIsRule

from .bookinputs import BookInputs
from .call_list_sheet import CALL_FIRST_ROW, CALL_LAST_COL
from .sheetstyle import BOLD, FAIL_FONT, FLAG_FILL, MONEY_FMT, define_name, header_row, title
from .summary_sheet import PIVOT_ANCHOR_ROW, PIVOT_VALUE_CAPTION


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


def add_checks_sheet(wb: Workbook, inputs: BookInputs, call_last: int) -> None:
    ws = wb.create_sheet("Checks")
    title(ws, "Checks: workbook totals against the SQL pipeline")
    header_row(ws, 3, ["Check", "Workbook", "Expected (SQL)", "Difference", "Result"], [44, 16, 16, 12, 10])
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
    ws.cell(row=last + 2, column=1, value="All checks").font = BOLD
    ws.cell(row=last + 2, column=5,
            value=f'=IF(COUNTIF(E{first}:E{last},"PASS")={len(checks)},"PASS","FAIL")').font = BOLD
    define_name(wb, "ChecksAll", ws.title, f"$E${last + 2}")
    # Any FAIL, on a check row or the "All checks" cell, shows in red.
    ws.conditional_formatting.add(
        f"E{first}:E{last + 2}",
        CellIsRule(operator="equal", formula=['"FAIL"'], fill=FLAG_FILL, font=FAIL_FONT))
