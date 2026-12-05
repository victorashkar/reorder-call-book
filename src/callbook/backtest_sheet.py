"""The Backtest sheet: the cadence rule against the flat rule, one row per cutoff,
and a native line chart of each rule's precision by cutoff.

Python writes only the counts the backtest produced at each cutoff (list length,
accounts with no order in the window, their trailing revenue). Every rate on
the sheet is a formula over those counts, and the pooled row adds up the
cutoffs whose window is fully observed with SUMIFS before dividing, the same
way `backtest.pool` does. The Checks sheet recomputes the pooled rates a second
way, with SUMPRODUCT, and compares them with the Python results.
"""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass

from openpyxl.chart import LineChart, Reference, Series
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

BACKTEST_SHEET = "Backtest"
HEADER_ROW = 5
FIRST_ROW = HEADER_ROW + 1
CHART_TITLE = "Precision by cutoff: share of each list with no order in the window"
CADENCE_COLOR = "305496"  # the header blue used across the workbook
FLAT_COLOR = "C55A11"
BASE_COLOR = "7F7F7F"

HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="305496")
MONEY_FMT = "#,##0.00"
PCT_FMT = "0.0%"
DATE_FMT = "yyyy-mm-dd"


@dataclass(frozen=True)
class BacktestRow:
    """The counts behind one cutoff's comparison (see backtest.CutoffComparison)."""
    cutoff: dt.date
    window_end: dt.date
    window_complete: bool
    scorable: int
    non_returning: int             # scorable accounts with no order in the window
    revenue_non_returning: float   # their trailing 12-month revenue
    listed: int                    # N, the length of both lists
    shared: int                    # accounts on both lists
    cadence_hits: int              # cadence list accounts with no order in the window
    flat_hits: int
    cadence_revenue: float         # trailing revenue of those cadence hits
    flat_revenue: float


@dataclass(frozen=True)
class BacktestSettings:
    window_days: int
    threshold: float
    min_orders: int
    flat_days: int
    data_end: dt.date
    min_gap: float = 0.0


# header, width, named range, number format. Columns A:L are inputs written by Python.
INPUT_COLUMNS = [
    ("Cutoff (month-end)", 12, "BtCutoff", DATE_FMT),
    ("Window ends", 12, None, DATE_FMT),
    ("Full window", 8, "BtFull", "@"),
    ("Scorable accounts", 11, "BtScorable", "#,##0"),
    ("No order in window (scorable)", 12, "BtNoOrder", "#,##0"),
    ("Revenue of those with no order (GBP)", 15, "BtNoOrderRevenue", MONEY_FMT),
    ("List length N (both rules)", 10, "BtListed", "#,##0"),
    ("On both lists", 9, None, "#,##0"),
    ("No order: cadence list", 10, "BtCadenceHits", "#,##0"),
    ("No order: flat list", 10, "BtFlatHits", "#,##0"),
    ("Revenue captured: cadence list (GBP)", 15, "BtCadenceRevenue", MONEY_FMT),
    ("Revenue captured: flat list (GBP)", 15, "BtFlatRevenue", MONEY_FMT),
]
# header, numerator column, denominator column, name of the pooled cell. Columns M:S are formulas.
RATE_COLUMNS = [
    ("Base rate (random list)", "E", "D", "BtPooledBaseRate"),
    ("Precision, cadence", "I", "G", "BtPooledPrecisionCadence"),
    ("Precision, flat", "J", "G", "BtPooledPrecisionFlat"),
    ("Recall, cadence", "I", "E", "BtPooledRecallCadence"),
    ("Recall, flat", "J", "E", "BtPooledRecallFlat"),
    ("Revenue captured, cadence", "K", "F", "BtPooledRevenueCadence"),
    ("Revenue captured, flat", "L", "F", "BtPooledRevenueFlat"),
]
BASE_COL, CADENCE_PRECISION_COL, FLAT_PRECISION_COL = 13, 14, 15  # M, N, O


@dataclass(frozen=True)
class BacktestLayout:
    first_row: int
    last_row: int
    pooled_row: int


def _name(wb, name: str, ref: str) -> None:
    wb.defined_names[name] = DefinedName(name, attr_text=f"'{BACKTEST_SHEET}'!{ref}")


def _rate(num: str, den: str, r: int) -> str:
    return f'=IF({den}{r}>0,{num}{r}/{den}{r},"")'


def precision_chart(ws, layout: BacktestLayout, flat_days: int) -> LineChart:
    first, last = layout.first_row, layout.last_row
    cutoffs = Reference(ws, min_col=1, max_col=1, min_row=first, max_row=last)
    chart = LineChart()
    chart.title = CHART_TITLE
    chart.height, chart.width = 10, 26  # cm
    for col, title, colour, dashed in [
        (CADENCE_PRECISION_COL, "Cadence rule (top N by overdue ratio)", CADENCE_COLOR, False),
        (FLAT_PRECISION_COL, f"Flat rule (no order in {flat_days}+ days)", FLAT_COLOR, False),
        (BASE_COL, "Base rate (a random list)", BASE_COLOR, True),
    ]:
        values = Reference(ws, min_col=col, max_col=col, min_row=first, max_row=last)
        series = Series(values, title=title)
        series.smooth = False
        series.graphicalProperties.line.solidFill = colour
        series.graphicalProperties.line.width = 22000  # EMU, about 1.75 pt
        if dashed:
            series.graphicalProperties.line.dashStyle = "dash"
            series.marker.symbol = "none"
        else:
            series.marker.symbol = "circle"
            series.marker.size = 5
            series.marker.graphicalProperties.solidFill = colour
            series.marker.graphicalProperties.line.solidFill = colour
        chart.series.append(series)
    chart.set_categories(cutoffs)
    chart.legend.position = "b"
    chart.x_axis.title = "Cutoff (month-end)"
    chart.x_axis.number_format = "mmm yyyy"
    chart.y_axis.title = "Precision"
    chart.y_axis.number_format = "0%"
    chart.y_axis.scaling.min = 0
    chart.y_axis.scaling.max = 1
    # openpyxl 3.1 leaves axes marked as deleted unless told otherwise.
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    return chart


def add_backtest_sheet(wb, rows: list[BacktestRow], settings: BacktestSettings) -> BacktestLayout:
    ws = wb.create_sheet(BACKTEST_SHEET)
    ws["A1"] = "Backtest: the cadence rule against the flat rule at past month-ends"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = (f"At each cutoff only orders up to that day were used. Flat rule: every scorable account "
                f"with {settings.flat_days} or more days since its last order (N accounts). Cadence rule: "
                f"the N scorable accounts with the highest overdue ratio. Both lists have the same length.")
    ws["A3"] = (f"Window {settings.window_days} days after the cutoff; at least {settings.min_orders} "
                f"order days to be scorable; usual gap floor {settings.min_gap:g} days; data ends {settings.data_end.isoformat()}. Precision: share of "
                "the list with no order in the window. Recall: share of all scorable accounts with no order "
                "that the list holds. No order in a window is not proof that a customer was lost.")

    labels = [c[0] for c in INPUT_COLUMNS] + [c[0] for c in RATE_COLUMNS]
    widths = [c[1] for c in INPUT_COLUMNS] + [11] * len(RATE_COLUMNS)
    for col, (label, width) in enumerate(zip(labels, widths), start=1):
        cell = ws.cell(row=HEADER_ROW, column=col, value=label)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[HEADER_ROW].height = 60

    for i, b in enumerate(rows):
        r = FIRST_ROW + i
        values = [b.cutoff, b.window_end, "yes" if b.window_complete else "no", b.scorable,
                  b.non_returning, b.revenue_non_returning, b.listed, b.shared, b.cadence_hits,
                  b.flat_hits, b.cadence_revenue, b.flat_revenue]
        for col, (value, (_, _, _, fmt)) in enumerate(zip(values, INPUT_COLUMNS), start=1):
            ws.cell(row=r, column=col, value=value).number_format = fmt
        for col, (_, num, den, _) in enumerate(RATE_COLUMNS, start=len(INPUT_COLUMNS) + 1):
            ws.cell(row=r, column=col, value=_rate(num, den, r)).number_format = PCT_FMT
    last = FIRST_ROW + len(rows) - 1
    for col, (_, _, name, _) in enumerate(INPUT_COLUMNS, start=1):
        if name:
            letter = get_column_letter(col)
            _name(wb, name, f"${letter}${FIRST_ROW}:${letter}${last}")

    # Pooled: add the counts of the full-window cutoffs, then divide (as backtest.pool does).
    pooled = last + 1
    ws.cell(row=pooled, column=1, value="Pooled, full windows").font = Font(bold=True)
    ws.cell(row=pooled, column=3, value='=COUNTIF(BtFull,"yes")').font = Font(bold=True)
    for col in range(4, len(INPUT_COLUMNS) + 1):
        letter = get_column_letter(col)
        cell = ws.cell(row=pooled, column=col,
                       value=f'=SUMIFS({letter}{FIRST_ROW}:{letter}{last},BtFull,"yes")')
        cell.number_format = INPUT_COLUMNS[col - 1][3]
        cell.font = Font(bold=True)
    for col, (_, num, den, _) in enumerate(RATE_COLUMNS, start=len(INPUT_COLUMNS) + 1):
        cell = ws.cell(row=pooled, column=col, value=_rate(num, den, pooled))
        cell.number_format = PCT_FMT
        cell.font = Font(bold=True)
    for col, (_, _, _, name) in enumerate(RATE_COLUMNS, start=len(INPUT_COLUMNS) + 1):
        _name(wb, name, f"${get_column_letter(col)}${pooled}")
    ws.cell(row=pooled + 1, column=1,
            value='Rows marked "no" have a window that runs past the end of the data, so their "no order" '
                  "counts are upper bounds; the pooled row leaves them out.")
    ws.freeze_panes = f"B{FIRST_ROW}"

    layout = BacktestLayout(FIRST_ROW, last, pooled)
    if rows:
        ws.add_chart(precision_chart(ws, layout, settings.flat_days), f"A{pooled + 3}")
    # One landscape page when printed (and when LibreOffice exports the sheet to PNG).
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return layout
