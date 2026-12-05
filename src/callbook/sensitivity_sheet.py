"""The Sensitivity sheet: the backtest at every threshold and window length.

Python writes only the pooled counts of each (threshold, window) cell (see
sensitivity.run_sensitivity). Every rate is a formula over those counts. Below
the table, three small grids (threshold down, window across) read the table
back with two-condition SUMIFS, so a reader can see at a glance whether a
result holds across the settings or only at one of them.
"""

from __future__ import annotations

from typing import TYPE_CHECKING

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

if TYPE_CHECKING:
    from .sensitivity import SensitivityResult

SENSITIVITY_SHEET = "Sensitivity"
HEADER_ROW = 5
FIRST_ROW = HEADER_ROW + 1

HEADER_FONT = Font(bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="305496")
MONEY_FMT = "#,##0.00"
PCT_FMT = "0.0%"
PP_FMT = '+0.0%;-0.0%;0.0%'

# header, width, named range, number format. Columns A:K are inputs written by Python.
INPUT_COLUMNS = [
    ("Threshold (overdue ratio)", 13, "SensThreshold", "0.0"),
    ("Window (days)", 10, "SensWindow", "0"),
    ("Cutoffs pooled", 8, None, "0"),
    ("Scorable accounts (summed over cutoffs)", 12, "SensScorable", "#,##0"),
    ("No order in window", 11, "SensNoOrder", "#,##0"),
    ("Revenue of those with no order (GBP)", 15, "SensNoOrderRevenue", MONEY_FMT),
    ("Flagged (list length, summed)", 11, "SensFlagged", "#,##0"),
    ("No order: flagged list", 11, "SensFlaggedHits", "#,##0"),
    ("Revenue captured: flagged list (GBP)", 15, "SensFlaggedRevenue", MONEY_FMT),
    ("No order: longest-silent list of the same length", 13, "SensSilenceHits", "#,##0"),
    ("Revenue captured: longest-silent list (GBP)", 15, "SensSilenceRevenue", MONEY_FMT),
]
# header, formula template ({r} is the row), number format. Columns L:S are formulas.
RATE_COLUMNS = [
    ("Flagged per cutoff", '=IF(C{r}>0,G{r}/C{r},"")', "0.0"),
    ("Base rate (random list)", '=IF(D{r}>0,E{r}/D{r},"")', PCT_FMT),
    ("Precision, flagged", '=IF(G{r}>0,H{r}/G{r},"")', PCT_FMT),
    ("Precision, longest-silent", '=IF(G{r}>0,J{r}/G{r},"")', PCT_FMT),
    ("Recall, flagged", '=IF(E{r}>0,H{r}/E{r},"")', PCT_FMT),
    ("Revenue captured, flagged", '=IF(F{r}>0,I{r}/F{r},"")', PCT_FMT),
    ("Revenue captured, longest-silent", '=IF(F{r}>0,K{r}/F{r},"")', PCT_FMT),
    ("Precision gap (flagged minus longest-silent)", '=IF(G{r}>0,(H{r}-J{r})/G{r},"")', PP_FMT),
]

# Grids under the table: title, numerator names, denominator name, number format.
GRIDS = [
    ("Precision of the flagged list", ["SensFlaggedHits"], "SensFlagged", PCT_FMT),
    ("Precision, flagged minus the longest-silent list of the same length (percentage points)",
     ["SensFlaggedHits", "-SensSilenceHits"], "SensFlagged", PP_FMT),
    ("Revenue captured, flagged minus the longest-silent list (percentage points)",
     ["SensFlaggedRevenue", "-SensSilenceRevenue"], "SensNoOrderRevenue", PP_FMT),
]


def _name(wb, name: str, ref: str) -> None:
    wb.defined_names[name] = DefinedName(name, attr_text=f"'{SENSITIVITY_SHEET}'!{ref}")


def _header_cell(ws, row: int, col: int, value) -> None:
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(wrap_text=True, vertical="center")


def _sumifs(name: str, t_cell: str, w_cell: str) -> str:
    return f"SUMIFS({name},SensThreshold,{t_cell},SensWindow,{w_cell})"


def grid_formula(numerators: list[str], denominator: str, t_cell: str, w_cell: str) -> str:
    num = "".join(("-" if n.startswith("-") else ("+" if i else "")) + _sumifs(n.lstrip("-"), t_cell, w_cell)
                  for i, n in enumerate(numerators))
    den = _sumifs(denominator, t_cell, w_cell)
    return f'=IF({den}>0,({num})/{den},"")'


def add_sensitivity_sheet(wb, result: SensitivityResult) -> int:
    """Write the sheet; return the row of the first grid's header."""
    ws = wb.create_sheet(SENSITIVITY_SHEET)
    ws["A1"] = "Sensitivity: the backtest at each overdue threshold and window length"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = ("Flagged list: scorable accounts whose overdue ratio is at or above the threshold. "
                "Longest-silent list: the same number of scorable accounts, chosen by days since "
                "the last order alone (the flat rule's idea at an equal list length).")
    ws["A3"] = (f"Each row adds up the {len(result.cutoffs)} month-end cutoffs from "
                f"{result.cutoffs[0].isoformat()} to {result.cutoffs[-1].isoformat()}, the ones whose "
                f"longest window ({result.windows[-1]} days) ends before the data does "
                f"({result.data_end.isoformat()}), so every row uses the same cutoffs. At least "
                f"{result.min_orders} order days to be scorable; usual gap floor {result.min_gap:g} days. "
                "No order in a window is not proof "
                "that a customer was lost.")

    labels = [c[0] for c in INPUT_COLUMNS] + [c[0] for c in RATE_COLUMNS]
    widths = [c[1] for c in INPUT_COLUMNS] + [11] * len(RATE_COLUMNS)
    for col, (label, width) in enumerate(zip(labels, widths), start=1):
        _header_cell(ws, HEADER_ROW, col, label)
        ws.column_dimensions[get_column_letter(col)].width = width
    ws.row_dimensions[HEADER_ROW].height = 90

    for i, c in enumerate(result.cells):
        r = FIRST_ROW + i
        values = [c.threshold, c.window_days, c.cutoffs, c.scorable, c.non_returning,
                  float(c.revenue_non_returning), c.flagged.listed, c.flagged.hits,
                  float(c.flagged.revenue_hit), c.silence.hits, float(c.silence.revenue_hit)]
        for col, (value, (_, _, _, fmt)) in enumerate(zip(values, INPUT_COLUMNS), start=1):
            ws.cell(row=r, column=col, value=value).number_format = fmt
        for col, (_, template, fmt) in enumerate(RATE_COLUMNS, start=len(INPUT_COLUMNS) + 1):
            ws.cell(row=r, column=col, value=template.format(r=r)).number_format = fmt
    last = FIRST_ROW + len(result.cells) - 1
    for col, (_, _, name, _) in enumerate(INPUT_COLUMNS, start=1):
        if name:
            letter = get_column_letter(col)
            _name(wb, name, f"${letter}${FIRST_ROW}:${letter}${last}")

    # Grids: threshold down column A, window across from column B.
    top = last + 3
    row = top
    for title, numerators, denominator, fmt in GRIDS:
        ws.cell(row=row, column=1, value=title).font = Font(bold=True)
        head = row + 1
        _header_cell(ws, head, 1, "Threshold \\ window (days)")
        ws.row_dimensions[head].height = 45
        for j, w in enumerate(result.windows, start=2):
            _header_cell(ws, head, j, w)
        for i, t in enumerate(result.thresholds, start=1):
            r = head + i
            ws.cell(row=r, column=1, value=t).number_format = "0.0"
            for j in range(2, len(result.windows) + 2):
                w_cell = f"{get_column_letter(j)}${head}"
                ws.cell(row=r, column=j,
                        value=grid_formula(numerators, denominator, f"$A{r}", w_cell)).number_format = fmt
        row = head + len(result.thresholds) + 2
    ws.freeze_panes = f"C{FIRST_ROW}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return top + 1
