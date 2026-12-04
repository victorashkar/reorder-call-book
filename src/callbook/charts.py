"""The Charts sheet: two native Excel charts drawn from Summary formula cells.

The charts hold no numbers of their own. Each series is a reference to a block
of SUMIFS cells on the Summary sheet, so when the threshold, the as-of date or
the Data rows change, Excel recalculates the Summary and the charts follow.

- Line chart: total revenue by month (the "All countries" row of the Summary).
- Bar chart: revenue at risk by each account's main country (the call-list
  block of the Summary, which moves with the overdue threshold).
"""

from __future__ import annotations

from typing import TYPE_CHECKING

from openpyxl.chart import BarChart, LineChart, Reference, Series
from openpyxl.styles import Font

if TYPE_CHECKING:
    from openpyxl import Workbook

    from .workbook import SummaryLayout

CHARTS_SHEET = "Charts"
SUMMARY_SHEET = "Summary"
LINE_ANCHOR = "A5"
BAR_ANCHOR = "A28"
LINE_TITLE = "Revenue by month, all countries (GBP)"
BAR_TITLE = "Revenue at risk by account's main country (GBP)"
SERIES_COLOR = "305496"  # the header blue used across the workbook


def _single_colour(series: Series) -> None:
    series.graphicalProperties.line.solidFill = SERIES_COLOR
    series.graphicalProperties.solidFill = SERIES_COLOR


def monthly_revenue_chart(wb: Workbook, layout: SummaryLayout) -> LineChart:
    summary = wb[SUMMARY_SHEET]
    values = Reference(summary, min_col=layout.first_month_col, max_col=layout.last_month_col,
                       min_row=layout.revenue_total_row, max_row=layout.revenue_total_row)
    months = Reference(summary, min_col=layout.first_month_col, max_col=layout.last_month_col,
                       min_row=layout.month_header_row, max_row=layout.month_header_row)
    chart = LineChart()
    chart.title = LINE_TITLE
    chart.legend = None
    chart.height, chart.width = 10, 26  # cm
    series = Series(values, title="Revenue (GBP)")
    series.smooth = False
    series.marker.symbol = "circle"
    series.marker.size = 5
    _single_colour(series)
    series.marker.graphicalProperties.solidFill = SERIES_COLOR
    series.marker.graphicalProperties.line.solidFill = SERIES_COLOR
    chart.series.append(series)
    chart.set_categories(months)
    chart.x_axis.title = "Month"
    chart.x_axis.number_format = "mmm yyyy"
    chart.y_axis.title = "GBP"
    chart.y_axis.number_format = "#,##0"
    chart.y_axis.scaling.min = 0
    # openpyxl 3.1 leaves axes marked as deleted unless told otherwise.
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    return chart


def at_risk_by_country_chart(wb: Workbook, layout: SummaryLayout) -> BarChart:
    summary = wb[SUMMARY_SHEET]
    values = Reference(summary, min_col=5, max_col=5,
                       min_row=layout.call_first_row, max_row=layout.call_last_row)
    countries = Reference(summary, min_col=1, max_col=1,
                          min_row=layout.call_first_row, max_row=layout.call_last_row)
    chart = BarChart()
    chart.type = "bar"  # horizontal: 41 country names read better down the side
    chart.title = BAR_TITLE
    chart.legend = None
    chart.gapWidth = 40
    n = layout.call_last_row - layout.call_first_row + 1
    chart.height, chart.width = max(8, 0.45 * n + 3), 26  # cm
    series = Series(values, title="Revenue at risk (GBP)")
    _single_colour(series)
    chart.series.append(series)
    chart.set_categories(countries)
    # Same order as the Summary (largest revenue first) from the top down.
    chart.x_axis.scaling.orientation = "maxMin"
    chart.x_axis.tickLblSkip = 1
    chart.y_axis.title = "GBP"
    chart.y_axis.number_format = "#,##0"
    chart.y_axis.scaling.min = 0
    chart.y_axis.crosses = "max"  # keep the value axis at the bottom when categories run top-down
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    return chart


def add_charts_sheet(wb: Workbook, layout: SummaryLayout) -> None:
    ws = wb.create_sheet(CHARTS_SHEET)
    ws["A1"] = "Charts: monthly revenue and revenue at risk by country"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = ("Both charts read the Summary sheet's formula cells. Change the overdue threshold "
                "on Assumptions and the bar chart changes with it.")
    ws["A3"] = ("The last month runs only to the as-of date, so it is a part month. Revenue is by "
                "invoice country; revenue at risk uses each account's main country.")
    ws.add_chart(monthly_revenue_chart(wb, layout), LINE_ANCHOR)
    ws.add_chart(at_risk_by_country_chart(wb, layout), BAR_ANCHOR)
    # One portrait page when printed (and when LibreOffice exports the sheet to PNG).
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
