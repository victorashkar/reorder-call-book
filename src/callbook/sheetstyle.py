"""The look shared by every sheet: title, header row, input and flag colours, number formats.

Each sheet writer used to keep its own copy of the header blue and of a small
helper that adds a named range. They live here once, so a sheet looks like the
others and a named range is written the same way everywhere.
"""

from __future__ import annotations

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

HEADER_BLUE = "305496"
HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor=HEADER_BLUE)
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")  # yellow: a cell the reader may change
TITLE_FONT = Font(bold=True, size=14)
BOLD = Font(bold=True)
# Excel's built-in "light red fill with dark red text", used for OVERDUE rows and FAIL checks.
FLAG_FILL = PatternFill("solid", fgColor="FFC7CE", bgColor="FFC7CE")
FLAG_FONT = Font(color="9C0006")
FAIL_FONT = Font(color="9C0006", bold=True)

DATE_FMT = "yyyy-mm-dd"
MONTH_FMT = "mmm yyyy"
MONEY_FMT = "#,##0.00"
PCT_FMT = "0.0%"


def title(ws, text: str) -> None:
    """The sheet's title in A1."""
    ws["A1"] = text
    ws["A1"].font = TITLE_FONT


def define_name(wb, name: str, sheet: str, ref: str) -> None:
    """A workbook-scoped named range, e.g. define_name(wb, "AsOfDate", "Assumptions", "$B$3")."""
    wb.defined_names[name] = DefinedName(name, attr_text=f"'{sheet}'!{ref}")


def header_cell(ws, row: int, col: int, value, wrap: bool = True):
    """One white-on-blue header cell; `wrap` also wraps the text and centres it vertically."""
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    if wrap:
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    return cell


def header_row(ws, row: int, labels: list[str], widths: list[int] | None = None) -> None:
    """A header row from column A, setting each column's width when `widths` is given."""
    for col, label in enumerate(labels, start=1):
        header_cell(ws, row, col, label)
        if widths is not None:
            ws.column_dimensions[get_column_letter(col)].width = widths[col - 1]
