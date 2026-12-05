"""Excel compatibility of the package XML: the rules desktop Excel enforces and LibreOffice does not.

The committed workbook and a fresh build of the extract must pass every check.
Each check is then shown to catch the fault it is written for: the test copies the
extract book, breaks one thing in its XML the way a writer bug would, and expects
that exact complaint. A checker that passes everything would fail these tests.
"""

import re
import zipfile
from pathlib import Path

import pytest

from callbook.cli import main
from callbook.pipeline import build
from callbook.xlsxcheck import (
    Package,
    _name_rule_problems,
    check_function_prefixes,
    check_references,
    col_number,
    formulas,
    names_used,
    package_problems,
    package_report,
    package_summary,
)
from conftest import EXTRACT_CSV, REPO

ARTIFACT = REPO / "artifacts" / "reorder-call-book.xlsx"


@pytest.fixture(scope="module")
def book(tmp_path_factory):
    path = tmp_path_factory.mktemp("pkg") / "book.xlsx"
    build(EXTRACT_CSV, path)
    return path


def broken(src: Path, dst: Path, edits: dict) -> Path:
    """Copy an .xlsx, applying {part: function(text) -> text or None to delete}."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename in edits:
                new = edits[info.filename](data.decode("utf-8"))
                if new is None:
                    continue
                data = new.encode("utf-8")
            zout.writestr(info, data)
        for part, fn in edits.items():
            if part not in zin.namelist():
                zout.writestr(part, fn(None))
    return dst


def once(old, new):
    """Edit that replaces the first occurrence of old, and fails loudly if it is not there."""
    def edit(text):
        assert old in text, old
        return text.replace(old, new, 1)
    return edit


# ------------------------------------------------------------------ the real files pass


def test_committed_workbook_passes_every_check():
    report = package_report(ARTIFACT)
    assert list(report) == ["content types", "relationships", "sheets", "defined names",
                            "formulas", "validation messages", "pivot caches"]
    assert report == {group: [] for group in report}


def test_committed_workbook_counts():
    # The numbers the docs quote; each also checked against the zip below.
    assert package_summary(ARTIFACT) == {
        "parts": 33, "relationships": 25, "defined names": 57, "formulas": 17466,
        "xlfn functions": 10, "pivot caches": 1}
    with zipfile.ZipFile(ARTIFACT) as z:
        assert len(z.namelist()) == 34  # 33 parts plus [Content_Types].xml
        wb = z.read("xl/workbook.xml").decode()
        assert wb.count("<definedName ") == 57
        # The ten Account Lookup fields are the only newer functions, all prefixed.
        lookup = z.read("xl/worksheets/sheet4.xml").decode()
        assert lookup.count("_xlfn.XLOOKUP(") == 10
        assert len(re.findall(r"(?<![.\w])XLOOKUP\(", lookup)) == 0


def test_fresh_build_passes_every_check(book):
    assert package_problems(book) == []


def test_cli_excel_check(book, capsys):
    assert main(["excel-check", str(book)]) == 0
    out = capsys.readouterr().out
    assert "PASS  pivot caches" in out and "FAIL" not in out
    bad = broken(book, book.with_name("cli-bad.xlsx"),
                 {"xl/worksheets/sheet4.xml": lambda t: t.replace("_xlfn.XLOOKUP(", "XLOOKUP(")})
    assert main(["excel-check", str(bad)]) == 1
    out = capsys.readouterr().out
    assert "FAIL  formulas" in out and "PASS  pivot caches" in out


# ------------------------------------------------------------------ rules worked by hand


def test_column_letters_to_numbers():
    # A=1, Z=26, AA=27; XFD = 24*26*26 + 6*26 + 4 = 16384, Excel's last column.
    assert [col_number(c) for c in ("A", "Z", "AA", "AZ", "XFD")] == [1, 26, 27, 52, 16384]


@pytest.mark.parametrize("name, ok", [
    ("OverdueThreshold", True), ("Data.Revenue", True), ("_private", True), ("Rate", True),
    ("ABC1", False),         # column ABC (731) row 1 is a cell
    ("XFD1048576", False),   # the last cell of the grid
    ("XFE1", True),          # column 16385 is past XFD, so not a cell
    ("ZZZ1", True),          # column 18278, also past XFD
    ("R1C1", False), ("RC", False), ("C", False), ("R", False),
    ("1stQuarter", False), ("Revenue Total", False), ("TRUE", False),
    ("_xlnm._FilterDatabase", True), ("_xlnm.Made_Up", False),
])
def test_defined_name_rules(name, ok):
    assert (_name_rule_problems(name) == []) is ok


@pytest.mark.parametrize("formula, problems", [
    ('_xlfn.XLOOKUP(A1,B:B,C:C,"")', 0),
    ('XLOOKUP(A1,B:B,C:C,"")', 1),
    ("_xlfn._xlws.FILTER(A1:A9,B1:B9>0)", 0),
    ("_xlfn.FILTER(A1:A9,B1:B9>0)", 1),         # FILTER also needs _xlws.
    ("IFS(A1>1,1,TRUE,0)+MAXIFS(B:B,C:C,1)", 2),
    ("_xlfn.SUMIFS(A:A,B:B,1)", 1),              # an Excel 2007 function must not be prefixed
    ('IF(A1="XLOOKUP(",1,0)', 0),                # text inside quotes is not a call
    ("'Call List'!A1+SUM(A1:A2)", 0),
    ("MADEUPFN(1)", 1),                          # unknown functions are not let through
])
def test_function_prefixes(formula, problems):
    assert len(check_function_prefixes(formula, "cell")) == problems


def test_names_used_skips_cells_strings_and_functions():
    f = ('IF(H5>=OverdueThreshold,"OVERDUE in Data",SUMIFS(DataRevenue,DataCustomer,$B5,'
         "DataMonth,'Call List'!$A$5:$A$9))+CallRevenue12m+TRUE")
    assert names_used(f) == {"OverdueThreshold", "DataRevenue", "DataCustomer", "DataMonth",
                             "CallRevenue12m"}


def test_sheet_references():
    names = {"Call List", "Data", "O'Brien"}
    assert check_references("'Call List'!$B$5:$B$84", "x", names) == []
    assert check_references("'O''Brien'!A1", "x", names) == []
    assert check_references("Data!$A$2:$A$607", "x", names) == []
    assert check_references("'Data'!$A$1048577", "x", names) == ["x: $A$1048577 is outside Excel's grid"]
    assert check_references("'Data'!$B$9:$A$1", "x", names) == ["x: range $B$9:$A$1 runs backwards"]
    assert check_references("'Nope'!A1", "x", names) == ["x: refers to sheet 'Nope', which does not exist"]
    assert check_references("'Data'!#REF!", "x", names) == ["x: contains #REF!"]


def test_formulas_cover_cells_validations_conditional_formats_names_and_charts(book):
    kinds = {}
    for _, kind, _ in formulas(Package(book)):
        k = kind.split("-")[0]
        kinds[k] = kinds.get(k, 0) + 1
    assert set(kinds) == {"cell", "validation", "cf", "name", "chart"}
    assert kinds["name"] == 57
    # Threshold (two bounds), as-of date (two bounds), owner list, lookup ID list.
    assert kinds["validation"] == 6
    assert kinds["cf"] == 2


# ------------------------------------------------------------------ each check catches its fault

CT = "[Content_Types].xml"
WB = "xl/workbook.xml"
WB_RELS = "xl/_rels/workbook.xml.rels"
TABLE = "xl/pivotTables/pivotTable1.xml"
CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
RECORDS = "xl/pivotCache/pivotCacheRecords1.xml"
SML = "application/vnd.openxmlformats-officedocument.spreadsheetml."


def _drop_override(part):
    return lambda t: re.sub(rf'<Override PartName="/{re.escape(part)}"[^>]*/>', "", t, count=1)


FAULTS = {
    "pivot table without a content type": (
        {CT: _drop_override(TABLE)},
        # It falls back to the Default for .xml, which is not what a pivot table needs.
        "content types: xl/pivotTables/pivotTable1.xml is application/xml, but a pivotTable "
        "relationship needs application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"),
    "part with no content type at all": (
        {CT: lambda t: re.sub(r'<Default Extension="rels"[^>]*/>', "", t, count=1)},
        "content types: _rels/.rels has no content type"),
    "override for a part that is not there": (
        {CT: once("</Types>", f'<Override PartName="/xl/sharedStrings.xml" '
                              f'ContentType="{SML}sharedStrings+xml"/></Types>')},
        "content types: Override names /xl/sharedStrings.xml, which is not in the zip"),
    "chart typed as a drawing": (
        {CT: once('PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-'
                  'officedocument.drawingml.chart+xml"',
                  'PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-'
                  'officedocument.drawing+xml"')},
        "content types: xl/charts/chart1.xml is application/vnd.openxmlformats-officedocument."
        "drawing+xml, but a chart relationship needs application/vnd.openxmlformats-"
        "officedocument.drawingml.chart+xml"),
    "worksheet relationship to a missing part": (
        {WB_RELS: once("/xl/worksheets/sheet3.xml", "/xl/worksheets/sheet99.xml")},
        "xl/_rels/workbook.xml.rels: rId3 points at xl/worksheets/sheet99.xml, which is not in the zip"),
    "two relationships with one id": (
        {"xl/drawings/_rels/drawing1.xml.rels": once('Id="rId2"', 'Id="rId1"')},
        "xl/drawings/_rels/drawing1.xml.rels: relationship id rId1 used twice"),
    "r:id the part does not declare": (
        {"xl/worksheets/sheet7.xml": once('r:id="rId1"', 'r:id="rId5"')},
        "xl/worksheets/sheet7.xml uses r:id rId5, which its .rels file does not declare"),
    "part nothing points at": (
        {"xl/extra.xml": lambda _: "<extra/>"},
        "xl/extra.xml is not reachable through any relationship"),
    "two sheets whose names differ only in case": (
        {WB: once('name="Charts"', 'name="call list"')},
        "sheet name 'call list' used twice (Excel ignores case)"),
    "XLOOKUP without _xlfn.": (
        {"xl/worksheets/sheet4.xml": once("_xlfn.XLOOKUP(", "XLOOKUP(")},
        "Account Lookup!B5: XLOOKUP must be written _xlfn.XLOOKUP or desktop Excel shows #NAME?"),
    "SUMIFS with _xlfn.": (
        {"xl/worksheets/sheet5.xml": once("SUMIFS(", "_xlfn.SUMIFS(")},
        "Summary!C6: _xlfn.SUMIFS has a prefix, but SUMIFS is an Excel 2007 function"),
    "defined name that is a cell address": (
        {WB: once('name="MinOrders"', 'name="ABC1"')},
        "defined name ABC1: looks like a cell reference"),
    "formula using a name that is not defined": (
        {WB: once('name="MinGap"', 'name="MinimumGap"')},
        "Call List!H5: uses the name MinGap, which is not defined"),
    "two names that differ only in case": (
        {WB: once('name="MinOrders"', 'name="mingap"')},
        "defined name mingap: defined twice in the same scope (Excel ignores case)"),
    "name pointing at a sheet that is not there": (
        {WB: once(">'Assumptions'!$B$6<", ">'Assumption'!$B$6<")},
        "defined name MinOrders: refers to sheet 'Assumption', which does not exist"),
    "filter name out of step with the autoFilter": (
        {WB: lambda t: re.sub(r"('Call List'!\$A\$4:\$L\$)\d+(</definedName>)", r"\g<1>9\2", t)},
        "defined name _xlnm._FilterDatabase: 'Call List'!$A$4:$L$9 differs from the autoFilter A4:L84"),
    "owner list longer than 255 characters": (
        {"xl/worksheets/sheet3.xml": once('"All,', '"All,' + "X" * 200 + ",")},
        "Call List validation C3 formula1: typed-in list is 266 characters, Excel allows 255"),
    "validation error message too long for Excel's dialog": (
        {"xl/worksheets/sheet2.xml": once('error="Enter a number from 1 to 10.',
                                          'error="' + "Y" * 150 + 'Enter a number from 1 to 10.')},
        # The threshold message is 91 characters; 150 more makes 241, over Excel's 225.
        "Assumptions validation B4: error is 241 characters, Excel allows 225"),
    "pivot table on a cache id the workbook does not list": (
        {TABLE: once('cacheId="1"', 'cacheId="2"')},
        "xl/pivotTables/pivotTable1.xml: cacheId 2 is not in the workbook's <pivotCaches>"),
    "wrong recordCount": (
        {CACHE: once('recordCount="606"', 'recordCount="605"')},
        "xl/pivotCache/pivotCacheDefinition1.xml: recordCount=605 but the records hold 606"),
    "record pointing past the shared items": (
        {RECORDS: once('<x v="1" /></r>', '<x v="99" /></r>')},
        "xl/pivotCache/pivotCacheRecords1.xml: record 1 field 4 points at shared item 99 of 8"),
    "cache field renamed away from the Data header": (
        {CACHE: once('cacheField name="Country"', 'cacheField name="Nation"')},
        "xl/pivotCache/pivotCacheDefinition1.xml: field names ['Customer ID', 'Month', "
        "'Order days', 'Revenue (GBP)', 'Nation'] differ from the source header "
        "['Customer ID', 'Month', 'Order days', 'Revenue (GBP)', 'Country']"),
    "items count out of step": (
        {TABLE: once('<items count="26">', '<items count="25">')},
        "xl/pivotTables/pivotTable1.xml: <items> says count=25 but has 26 children"),
}


def test_number_of_faults_matches_the_checklist():
    assert len(FAULTS) == 23  # docs/EXCEL_CHECKLIST.md quotes this number


@pytest.mark.parametrize("fault", list(FAULTS))
def test_check_catches(book, tmp_path, fault):
    edits, expected = FAULTS[fault]
    bad = broken(book, tmp_path / "bad.xlsx", edits)
    problems = package_problems(bad)
    assert expected in problems, problems
