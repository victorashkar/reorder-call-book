"""The native pivot table: its parts inside the .xlsx zip, and what LibreOffice makes of them.

The structural tests unzip the workbook and follow the package relationships
from workbook.xml to the Pivot sheet, its pivot table, the pivot cache
definition and the cache records, the same path Excel takes when it opens the file.
"""

import datetime as dt
import posixpath
import zipfile
import xml.etree.ElementTree as ET

import pytest
from openpyxl import load_workbook

from callbook.cadence import score
from callbook.clean import clean
from callbook.pipeline import build, gather_inputs
from callbook.pivot import pivot_values
from callbook.recalc import recalculate
from callbook.sqlrun import connect, load_raw_csv
from callbook.bookinputs import DATA_HEADERS
from callbook.summary_sheet import PIVOT_ANCHOR_ROW
from callbook.workbook import write_book
from conftest import EXTRACT_CSV, line

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "pr": "http://schemas.openxmlformats.org/package/2006/relationships"}
R_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"


class Package:
    """Read parts of an .xlsx and follow its relationships."""

    def __init__(self, path):
        self.zip = zipfile.ZipFile(path)
        self.names = set(self.zip.namelist())

    def xml(self, part):
        return ET.fromstring(self.zip.read(part))

    def rels(self, part):
        """{rId: (type, target part)} for a part, targets resolved to zip paths."""
        folder, name = posixpath.split(part)
        rels_part = posixpath.join(folder, "_rels", name + ".rels")
        out = {}
        for rel in self.xml(rels_part).findall("pr:Relationship", NS):
            target = rel.get("Target")
            target = target[1:] if target.startswith("/") else posixpath.normpath(
                posixpath.join(folder, target))
            out[rel.get("Id")] = (rel.get("Type"), target)
        return out

    def one(self, part, rel_type):
        found = [t for typ, t in self.rels(part).values() if typ == REL + rel_type]
        assert len(found) == 1, (part, rel_type, found)
        assert found[0] in self.names, found[0]
        return found[0]

    def content_type(self, part):
        for o in self.xml("[Content_Types].xml"):
            if o.get("PartName") == "/" + part:
                return o.get("ContentType")
        return None


def pivot_parts(path):
    """Follow workbook -> Pivot sheet -> pivot table -> cache definition -> records."""
    pkg = Package(path)
    wb = pkg.xml("xl/workbook.xml")
    wb_rels = pkg.rels("xl/workbook.xml")
    sheet_rid = next(s.get(R_ID) for s in wb.find("m:sheets", NS) if s.get("name") == "Pivot")
    sheet = wb_rels[sheet_rid][1]
    table = pkg.one(sheet, "pivotTable")
    cache = pkg.one(table, "pivotCacheDefinition")
    records = pkg.one(cache, "pivotCacheRecords")
    # The workbook must list the cache with the id the table uses, pointing at the same part.
    caches = wb.find("m:pivotCaches", NS)
    assert caches is not None
    listed = {c.get("cacheId"): wb_rels[c.get(R_ID)] for c in caches}
    return pkg, wb, listed, sheet, table, cache, records


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("pivot") / "book.xlsx"
    result = build(EXTRACT_CSV, path)
    return result, path


def test_pivot_parts_and_relationships_exist(built):
    _, path = built
    pkg, _, listed, sheet, table, cache, records = pivot_parts(path)
    assert (table, cache, records) == ("xl/pivotTables/pivotTable1.xml",
                                       "xl/pivotCache/pivotCacheDefinition1.xml",
                                       "xl/pivotCache/pivotCacheRecords1.xml")
    t = pkg.xml(table)
    assert listed == {t.get("cacheId"): (REL + "pivotCacheDefinition", cache)}
    ct = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    assert pkg.content_type(table) == ct + "pivotTable+xml"
    assert pkg.content_type(cache) == ct + "pivotCacheDefinition+xml"
    assert pkg.content_type(records) == ct + "pivotCacheRecords+xml"
    # The cache definition names its records through the r:id of its root element.
    assert pkg.rels(cache)[pkg.xml(cache).get(R_ID)][1] == records


def test_cache_source_is_the_whole_data_range_and_refreshes_on_load(built):
    result, path = built
    pkg, *_, cache, _ = pivot_parts(path)
    root = pkg.xml(cache)
    assert root.get("refreshOnLoad") == "1"
    src = root.find("m:cacheSource/m:worksheetSource", NS)
    n = len(result.inputs.months)
    assert n == 606
    assert (src.get("sheet"), src.get("ref")) == ("Data", f"A1:E{n + 1}")
    # Same rows as the named ranges every formula uses, and nothing below them.
    wb = load_workbook(path)
    (_, ref), = wb.defined_names["DataRevenue"].destinations
    assert ref == f"$D$2:$D${n + 1}"
    assert wb["Data"].max_row == n + 1 and wb["Data"].max_column == 5


def test_cache_field_names_match_the_data_headers(built):
    _, path = built
    pkg, *_, cache, _ = pivot_parts(path)
    names = [f.get("name") for f in pkg.xml(cache).find("m:cacheFields", NS)]
    headers = [c.value for c in load_workbook(path)["Data"][1]]
    assert names == headers == DATA_HEADERS


def _records(pkg, cache, records):
    """Decode the cache records back into rows of Python values."""
    fields = pkg.xml(cache).find("m:cacheFields", NS)
    shared = [[x.get("v") for x in f.find("m:sharedItems", NS)] for f in fields]
    rows = []
    for r in pkg.xml(records):
        row = []
        for i, v in enumerate(r):
            tag = v.tag.split("}")[1]
            row.append(shared[i][int(v.get("v"))] if tag == "x" else float(v.get("v")))
        rows.append(row)
    return rows


def test_cached_records_reconcile_with_the_source(built):
    result, path = built
    pkg, *_, cache, records = pivot_parts(path)
    rows = _records(pkg, cache, records)
    root = pkg.xml(cache)
    assert int(root.get("recordCount")) == int(pkg.xml(records).get("count")) == len(rows) == 606
    expected = result.inputs.expected
    revenue = DATA_HEADERS.index("Revenue (GBP)")
    assert round(sum(r[revenue] for r in rows), 2) == expected["revenue_total"] == 302163.44
    # Row by row, the records are the Data sheet.
    data = list(load_workbook(path)["Data"].iter_rows(min_row=2, values_only=True))
    for rec, src in zip(rows, data):
        assert rec[0] == src[0] and rec[2] == src[2] and rec[3] == pytest.approx(src[3])
        assert rec[1] == src[1].isoformat() and rec[4] == src[4]


def test_table_puts_country_on_rows_month_on_columns_and_sums_revenue(built):
    result, path = built
    pkg, *_, table, _, _ = pivot_parts(path)
    t = pkg.xml(table)
    assert [f.get("x") for f in t.find("m:rowFields", NS)] == [str(DATA_HEADERS.index("Country"))]
    assert [f.get("x") for f in t.find("m:colFields", NS)] == [str(DATA_HEADERS.index("Month"))]
    (df,) = t.find("m:dataFields", NS)
    assert (df.get("fld"), df.get("subtotal")) == (str(DATA_HEADERS.index("Revenue (GBP)")), "sum")
    # 8 countries and 25 months in the extract: caption row, label row, 8 rows, grand total.
    assert t.find("m:location", NS).get("ref") == f"A{PIVOT_ANCHOR_ROW}:AA{PIVOT_ANCHOR_ROW + 10}"
    assert len(t.find("m:rowItems", NS)) == 8 + 1 and len(t.find("m:colItems", NS)) == 25 + 1


def test_rendered_grand_total_matches_sql(built):
    result, path = built
    ws = load_workbook(path)["Pivot"]
    last = PIVOT_ANCHOR_ROW + 10
    assert ws.cell(row=last, column=1).value == "Grand Total"
    assert round(ws.cell(row=last, column=27).value, 2) == result.inputs.expected["revenue_total"]


def _hand_orders(raw_con):
    """Same synthetic orders as test_summary_by_hand_on_synthetic_orders in test_recalc.py.

        Country   Jan 2011  Mar 2011  Total      (no row at all falls in February)
        France       30.00     30.00  60.00
        Germany      10.00            10.00
        Belgium                 5.00   5.00
        Total        40.00     35.00  75.00
    """
    con = raw_con([
        line("6001", "22423", 2, "2011-01-10 09:00:00", 10.0, "31", country="France"),
        line("6002", "22423", 1, "2011-01-25 09:00:00", 10.0, "31", country="France"),
        line("6003", "22423", 3, "2011-03-05 09:00:00", 10.0, "31", country="France"),
        line("6004", "22424", 4, "2011-01-15 09:00:00", 2.5, "32", country="Germany"),
        line("6005", "22424", 1, "2011-03-20 09:00:00", 2.5, "32", country="Belgium"),
        line("6006", "22424", 1, "2011-03-28 09:00:00", 2.5, "32", country="Belgium"),
    ])
    report = clean(con)
    return gather_inputs(con, score(con, as_of=dt.date(2011, 4, 30)), report)


HAND_TABLE = [
    ["Country", dt.datetime(2011, 1, 1), dt.datetime(2011, 3, 1)],
    ["France", 30.0, 30.0, 60.0],
    ["Germany", 10.0, None, 10.0],
    ["Belgium", None, 5.0, 5.0],
]


def _table(ws, rows=5, cols=4):
    top = PIVOT_ANCHOR_ROW + 1
    return [[ws.cell(row=r, column=c).value for c in range(1, cols + 1)]
            for r in range(top, top + rows)]


def test_pivot_by_hand_on_synthetic_orders(raw_con, tmp_path):
    from callbook.pivot import PivotSpec

    inputs = _hand_orders(raw_con)
    ws = load_workbook(write_book(inputs, tmp_path / "hand.xlsx"))["Pivot"]
    got = _table(ws)
    assert got[:4] == [HAND_TABLE[0] + ["Grand Total"], *HAND_TABLE[1:]]
    assert got[4] == ["Grand Total", 40.0, 35.0, 75.0]
    spec = PivotSpec(DATA_HEADERS, [(1, dt.date(2011, 1, 1), 1, 2.5, "X"),
                                    (2, dt.date(2011, 1, 1), 1, 4.0, "X")],
                     4, 1, 3, ["X"], [dt.date(2011, 1, 1)], "Sum")
    assert pivot_values(spec) == {("X", dt.date(2011, 1, 1)): 6.5}


def _blank_rendered_cells(path, out):
    """A copy whose pivot area is empty, so any numbers there afterwards came from a pivot engine."""
    wb = load_workbook(path)
    for row in wb["Pivot"].iter_rows(min_row=PIVOT_ANCHOR_ROW):
        for c in row:
            c.value = None
    wb.save(out)
    return out


@pytest.mark.libreoffice
def test_libreoffice_rebuilds_the_pivot_by_hand(raw_con, tmp_path, soffice):
    inputs = _hand_orders(raw_con)
    blank = _blank_rendered_cells(write_book(inputs, tmp_path / "hand.xlsx"), tmp_path / "blank.xlsx")
    out = recalculate(blank, tmp_path / "out", soffice)
    # LibreOffice kept the pivot as a pivot when it saved the file again.
    assert pivot_parts(out)[4] == "xl/pivotTables/pivotTable1.xml"
    wb = load_workbook(out, data_only=True)
    got = _table(wb["Pivot"])
    assert [r[:3] for r in got[:4]] == [r[:3] for r in HAND_TABLE]
    assert [r[3] for r in got[1:4]] == [60.0, 10.0, 5.0]
    # LibreOffice writes its own caption for the total row.
    assert got[4][1:] == [40.0, 35.0, 75.0]
    checks = wb["Checks"]
    assert checks["A8"].value == "Pivot table grand total revenue (GBP)"
    assert (checks["B8"].value, checks["E8"].value) == (75.0, "PASS")


@pytest.mark.libreoffice
def test_libreoffice_rebuilt_pivot_matches_sql_on_the_extract(built, tmp_path, soffice):
    result, path = built
    out = recalculate(_blank_rendered_cells(path, tmp_path / "blank.xlsx"), tmp_path / "out", soffice)
    ws = load_workbook(out, data_only=True)["Pivot"]
    # Independent totals: DuckDB GROUP BY straight from the clean order lines.
    con = connect()
    load_raw_csv(con, EXTRACT_CSV)
    clean(con)
    as_of = score(con)
    expected = {(c, m): round(float(v), 2) for c, m, v in con.execute(
        "SELECT country, CAST(date_trunc('month', order_date) AS DATE), sum(revenue) "
        "FROM clean_lines WHERE order_date <= ? GROUP BY 1, 2", [as_of]).fetchall()}
    top = PIVOT_ANCHOR_ROW + 1
    months = [ws.cell(row=top, column=c).value.date() for c in range(2, 27)]
    got = {}
    for r in range(top + 1, top + 9):
        country = ws.cell(row=r, column=1).value
        for j, m in enumerate(months):
            v = ws.cell(row=r, column=2 + j).value
            if v is not None:
                got[(country, m)] = round(v, 2)
    assert got == expected
    assert round(ws.cell(row=top + 9, column=27).value, 2) == result.inputs.expected["revenue_total"]
    checks = load_workbook(out, data_only=True)["Checks"]
    assert checks["E8"].value == "PASS"

