"""The Summary and Pivot sheets: revenue by country and month, two ways.

Summary is SUMIFS and COUNTIFS formulas under labels Python writes. Pivot is a
native pivot table (built in pivot.py) over the same Data rows; the Checks
sheet compares the two grand totals with SQL.
"""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass

from openpyxl.utils import get_column_letter

from .bookinputs import DATA_HEADERS, AccountMonth, BookInputs
from .pivot import PivotSpec, add_pivot
from .sheetstyle import BOLD, MONEY_FMT, MONTH_FMT, define_name, header_cell, header_row, title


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


def add_summary_sheet(wb: Workbook, inputs: BookInputs) -> SummaryLayout:
    """Totals by market. Python writes only the labels; every number is SUMIFS/COUNTIFS."""
    ws = wb.create_sheet("Summary")
    title(ws, "Summary: revenue by country")
    ws["A2"] = ("Every number is a SUMIFS or COUNTIFS over the Data and Call List named ranges. "
                "The Checks sheet compares the grand total with SQL.")
    countries = summary_countries(inputs.months)
    months = summary_months(inputs.months)
    n = len(countries)

    # Part 1: revenue by country (rows) and month (columns), from the Data sheet.
    top = SUMMARY_HEADER_ROW
    ws.cell(row=top - 1, column=1, value="Revenue by country and month (GBP), "
                                         "country as on the invoice lines").font = BOLD
    header_row(ws, top, ["Country", "Total"], [24, 16])
    month_col0 = 3
    for j, month in enumerate(months):
        col = month_col0 + j
        header_cell(ws, top, col, month, wrap=False).number_format = MONTH_FMT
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
    ws.cell(row=total_row, column=1, value="All countries").font = BOLD
    for col in range(2, month_col0 + len(months)):
        letter = get_column_letter(col)
        cell = ws.cell(row=total_row, column=col, value=f"=SUM({letter}{first_row}:{letter}{last_row})")
        cell.number_format = MONEY_FMT
        cell.font = BOLD
    define_name(wb, "SummaryRevenueTotal", ws.title, f"$B${total_row}")

    # Part 2: the call list by each account's main country. Moves with the threshold.
    head = total_row + 3
    ws.cell(row=head - 1, column=1, value="Call list by country, account's main country "
                                          "(changes with the overdue threshold)").font = BOLD
    labels = ["Country", "Accounts on call list", "Overdue accounts",
              "Revenue last 12 months (GBP)", "Revenue at risk (GBP)"]
    header_row(ws, head, labels)
    ws.row_dimensions[head].height = 45
    for i, country in enumerate(countries):
        r = head + 1 + i
        ws.cell(row=r, column=1, value=country)
        ws.cell(row=r, column=2, value=f"=COUNTIFS(CallCountry,$A{r})")
        ws.cell(row=r, column=3, value=f'=COUNTIFS(CallCountry,$A{r},CallFlag,"OVERDUE")')
        ws.cell(row=r, column=4, value=f"=SUMIFS(CallRevenue12m,CallCountry,$A{r})").number_format = MONEY_FMT
        ws.cell(row=r, column=5, value=f"=SUMIFS(CallAtRisk,CallCountry,$A{r})").number_format = MONEY_FMT
    call_total = head + n + 1
    ws.cell(row=call_total, column=1, value="All countries").font = BOLD
    for col in range(2, 6):
        letter = get_column_letter(col)
        cell = ws.cell(row=call_total, column=col, value=f"=SUM({letter}{head + 1}:{letter}{head + n})")
        cell.font = BOLD
        if col >= 4:
            cell.number_format = MONEY_FMT
    define_name(wb, "SummaryAtRiskTotal", ws.title, f"$E${call_total}")
    ws.freeze_panes = f"B{first_row}"
    return SummaryLayout(month_header_row=top, first_month_col=month_col0,
                         last_month_col=month_col0 + len(months) - 1, revenue_total_row=total_row,
                         call_first_row=head + 1, call_last_row=head + n)


PIVOT_ANCHOR_ROW = 5  # top-left cell of the pivot table on the Pivot sheet
PIVOT_VALUE_CAPTION = "Sum of Revenue (GBP)"


def add_pivot_sheet(wb: Workbook, inputs: BookInputs):
    """A native pivot table over the whole Data range: country down, month across, sum of revenue."""
    ws = wb.create_sheet("Pivot")
    title(ws, "Pivot: revenue by country and month")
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
    table = add_pivot(ws, spec, "Data", PIVOT_ANCHOR_ROW, MONEY_FMT, MONTH_FMT)
    ws.column_dimensions["A"].width = 24
    for col in range(2, len(spec.col_order) + 3):
        ws.column_dimensions[get_column_letter(col)].width = 13
    return table
