"""A native Excel pivot table over the Data sheet: revenue by country (rows) and month (columns).

A real pivot table is three parts inside the .xlsx zip, not cells:

- pivot cache definition (xl/pivotCache/pivotCacheDefinition1.xml): where the
  source data is (sheet and range) and one cache field per source column, named
  after the column header, with the distinct values of the fields the pivot
  groups by;
- pivot cache records (xl/pivotCache/pivotCacheRecords1.xml): a copy of every
  source row, the grouped fields stored as indexes into those distinct values;
- pivot table definition (xl/pivotTables/pivotTable1.xml): which field goes on
  rows, which on columns, which is summed, and where the table sits on its sheet.

openpyxl has classes for all three and writes the relationships between them.
This module fills them in. It also writes the table's cells the way Excel would
have left them after a refresh, so a reader that does not rebuild pivots still
sees the numbers. The cache is marked refreshOnLoad, so a spreadsheet program
that does rebuild pivots recomputes it from the Data sheet when the file opens.
"""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass
from typing import Sequence

from openpyxl.pivot.cache import CacheDefinition, CacheField, CacheSource, SharedItems, WorksheetSource
from openpyxl.pivot.fields import DateTimeField, Index, Number, Text
from openpyxl.pivot.record import Record, RecordList
from openpyxl.pivot.table import (
    DataField,
    FieldItem,
    Location,
    PivotField,
    PivotTableStyle,
    RowColField,
    RowColItem,
    TableDefinition,
)
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

PIVOT_NAME = "RevenueByCountryMonth"
PIVOT_STYLE = "PivotStyleLight16"
# Excel 2010 and later write version 6 and can refresh caches from version 3 up.
EXCEL_VERSION = 6
MIN_REFRESHABLE_VERSION = 3
NUMFMT_MONEY = 4  # built-in "#,##0.00"
NUMFMT_DATE = 14  # built-in short date


@dataclass(frozen=True)
class PivotSpec:
    """Which Data columns go where. Columns are 0-based positions in `headers`."""

    headers: Sequence[str]
    rows: Sequence[Sequence]  # the Data rows, in the same column order as headers
    row_field: int
    col_field: int
    value_field: int
    row_order: Sequence  # distinct values of the row field, in display order
    col_order: Sequence  # distinct values of the column field, in display order
    value_caption: str


def _shared_items(values: Sequence) -> SharedItems:
    """Distinct values of a field the pivot groups by, with the type flags Excel expects."""
    if values and all(isinstance(v, dt.date) for v in values):
        stamps = [dt.datetime(v.year, v.month, v.day) for v in values]
        return SharedItems(
            _fields=[DateTimeField(v=s) for s in stamps],
            containsSemiMixedTypes=False, containsNonDate=False, containsDate=True,
            containsString=False, minDate=min(stamps), maxDate=max(stamps),
        )
    return SharedItems(_fields=[Text(v=str(v)) for v in values])


def _number_summary(values: Sequence[float]) -> SharedItems:
    """A numeric field that is only summed or not used: no item list, just its range."""
    is_int = all(float(v).is_integer() for v in values)
    return SharedItems(
        containsSemiMixedTypes=False, containsString=False, containsNumber=True,
        containsInteger=is_int or None,
        minValue=min(values) if values else None, maxValue=max(values) if values else None,
    )


def _date_key(v):
    return dt.date(v.year, v.month, v.day) if isinstance(v, dt.date) else v


def build_cache(spec: PivotSpec, sheet: str) -> CacheDefinition:
    """Pivot cache definition and records for the whole Data range, header row included."""
    n_cols = len(spec.headers)
    last_row = len(spec.rows) + 1
    ref = f"A1:{get_column_letter(n_cols)}{last_row}"
    grouped = {spec.row_field: list(spec.row_order), spec.col_field: list(spec.col_order)}
    index = {f: {_date_key(v): i for i, v in enumerate(vals)} for f, vals in grouped.items()}

    fields = []
    for c, name in enumerate(spec.headers):
        if c in grouped:
            items = _shared_items(grouped[c])
        else:
            items = _number_summary([r[c] for r in spec.rows])
        fields.append(CacheField(name=name, numFmtId=NUMFMT_DATE if items.containsDate else 0,
                                 sharedItems=items,
                                 sqlType=None, hierarchy=None, level=None, uniqueList=None,
                                 databaseField=None))

    records = []
    for row in spec.rows:
        values = []
        for c in range(n_cols):
            if c in grouped:
                values.append(Index(v=index[c][_date_key(row[c])]))
            else:
                values.append(Number(v=row[c]))
        records.append(Record(_fields=values))

    cache = CacheDefinition(
        refreshOnLoad=True,
        refreshedBy="callbook",
        createdVersion=EXCEL_VERSION,
        refreshedVersion=EXCEL_VERSION,
        minRefreshableVersion=MIN_REFRESHABLE_VERSION,
        recordCount=len(records),
        cacheSource=CacheSource(type="worksheet", worksheetSource=WorksheetSource(ref=ref, sheet=sheet)),
        cacheFields=fields,
    )
    cache.records = RecordList(r=records)
    return cache


def pivot_values(spec: PivotSpec) -> dict[tuple, float]:
    """Sum of the value field for each (row item, column item): what the pivot shows."""
    out: dict[tuple, float] = {}
    for row in spec.rows:
        key = (_date_key(row[spec.row_field]), _date_key(row[spec.col_field]))
        out[key] = out.get(key, 0.0) + row[spec.value_field]
    return out


def _axis_items(n: int) -> list[RowColItem]:
    """One <i> per item on a row or column axis, then the grand total."""
    return [RowColItem(t="data", r=0, i=0, x=[Index(v=k)]) for k in range(n)] + \
        [RowColItem(t="grand", r=0, i=0, x=[Index(v=0)])]


def build_table(spec: PivotSpec, cache: CacheDefinition, anchor_row: int, cache_id: int) -> TableDefinition:
    """Table definition: row field down the side, column field across, sum of value field."""
    n_rows, n_cols = len(spec.row_order), len(spec.col_order)
    # Compact layout: caption row, column-label row, one row per item, grand total row.
    top = anchor_row
    bottom = top + 1 + n_rows + 1
    right = get_column_letter(1 + n_cols + 1)
    location = Location(ref=f"A{top}:{right}{bottom}", firstHeaderRow=1, firstDataRow=2, firstDataCol=1)

    pivot_fields = []
    for c, _ in enumerate(spec.headers):
        if c in (spec.row_field, spec.col_field):
            n = n_rows if c == spec.row_field else n_cols
            items = [FieldItem(x=k) for k in range(n)] + [FieldItem(t="default")]
            axis = "axisRow" if c == spec.row_field else "axisCol"
            pivot_fields.append(PivotField(axis=axis, items=items, showAll=False))
        elif c == spec.value_field:
            pivot_fields.append(PivotField(dataField=True, showAll=False, numFmtId=NUMFMT_MONEY))
        else:
            pivot_fields.append(PivotField(showAll=False))

    table = TableDefinition(
        name=PIVOT_NAME,
        cacheId=cache_id,
        dataCaption="Values",
        applyNumberFormats=False, applyBorderFormats=False, applyFontFormats=False,
        applyPatternFormats=False, applyAlignmentFormats=False, applyWidthHeightFormats=True,
        updatedVersion=EXCEL_VERSION, minRefreshableVersion=MIN_REFRESHABLE_VERSION,
        createdVersion=EXCEL_VERSION,
        useAutoFormatting=True, itemPrintTitles=True, indent=0,
        outline=True, outlineData=True, multipleFieldFilters=False,
        rowHeaderCaption=spec.headers[spec.row_field],
        colHeaderCaption=spec.headers[spec.col_field],
        location=location,
        pivotFields=pivot_fields,
        rowFields=[RowColField(x=spec.row_field)],
        rowItems=_axis_items(n_rows),
        colFields=[RowColField(x=spec.col_field)],
        colItems=_axis_items(n_cols),
        dataFields=[DataField(name=spec.value_caption, fld=spec.value_field, subtotal="sum",
                              baseField=0, baseItem=0, numFmtId=NUMFMT_MONEY)],
        pivotTableStyleInfo=PivotTableStyle(name=PIVOT_STYLE, showRowHeaders=True, showColHeaders=True,
                                            showRowStripes=False, showColStripes=False,
                                            showLastColumn=True),
    )
    table.cache = cache
    return table


def write_rendered_cells(ws, spec: PivotSpec, anchor_row: int, money_fmt: str, month_fmt: str) -> int:
    """Write the cells a refreshed pivot shows (unrounded sums, as Excel stores them).

    Returns the row of the grand total.
    """
    values = pivot_values(spec)
    top = anchor_row
    n_cols = len(spec.col_order)
    ws.cell(row=top, column=1, value=spec.value_caption)
    ws.cell(row=top, column=2, value=spec.headers[spec.col_field])
    ws.cell(row=top + 1, column=1, value=spec.headers[spec.row_field])
    for j, col_item in enumerate(spec.col_order):
        ws.cell(row=top + 1, column=2 + j, value=col_item).number_format = month_fmt
    ws.cell(row=top + 1, column=2 + n_cols, value="Grand Total")
    col_totals = [0.0] * n_cols
    grand = 0.0
    r = top + 2
    for row_item in spec.row_order:
        ws.cell(row=r, column=1, value=row_item)
        row_total = 0.0
        for j, col_item in enumerate(spec.col_order):
            v = values.get((_date_key(row_item), _date_key(col_item)))
            if v is None:
                continue  # Excel leaves a pivot cell blank when no row falls in it
            ws.cell(row=r, column=2 + j, value=v).number_format = money_fmt
            row_total += v
            col_totals[j] += v
        ws.cell(row=r, column=2 + n_cols, value=row_total).number_format = money_fmt
        grand += row_total
        r += 1
    ws.cell(row=r, column=1, value="Grand Total").font = Font(bold=True)
    for j, t in enumerate(col_totals):
        ws.cell(row=r, column=2 + j, value=t).number_format = money_fmt
    cell = ws.cell(row=r, column=2 + n_cols, value=grand)
    cell.number_format = money_fmt
    cell.font = Font(bold=True)
    return r


def add_pivot(ws, spec: PivotSpec, data_sheet: str, anchor_row: int,
              money_fmt: str = "#,##0.00", month_fmt: str = "mmm yyyy") -> TableDefinition:
    """Attach the pivot table to worksheet `ws` with its top-left cell in column A of `anchor_row`."""
    cache = build_cache(spec, data_sheet)
    table = build_table(spec, cache, anchor_row, cache_id=1)
    ws.add_pivot(table)
    write_rendered_cells(ws, spec, anchor_row, money_fmt, month_fmt)
    return table
