"""The native charts on the Charts sheet: their parts inside the .xlsx, the Summary
ranges their series point at, and the values LibreOffice draws from those ranges.

The structural tests follow the package relationships from workbook.xml to the
Charts sheet, its drawing and the chart parts, the same path Excel takes.
"""

import datetime as dt
import shutil
import struct
import zipfile

import pytest
from openpyxl import load_workbook

from callbook.cadence import score
from callbook.clean import clean
from callbook.pipeline import build, gather_inputs
from callbook.recalc import _only_sheet_visible, export_sheet_png, recalculate
from callbook.workbook import write_book
from conftest import EXTRACT_CSV, line
from test_pivot import NS, R_ID, REL, Package

C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"


def chart_parts(path, sheet_name="Charts"):
    """Follow workbook -> sheet -> drawing -> chart parts, in drawing order."""
    pkg = Package(path)
    wb = pkg.xml("xl/workbook.xml")
    wb_rels = pkg.rels("xl/workbook.xml")
    sheet_rid = next(s.get(R_ID) for s in wb.find("m:sheets", NS) if s.get("name") == sheet_name)
    sheet = wb_rels[sheet_rid][1]
    drawing = pkg.one(sheet, "drawing")
    # Charts in the order the drawing anchors them (line chart first, bar chart below it).
    rels = pkg.rels(drawing)
    ids = [el.get(R_ID) for el in pkg.xml(drawing).iter() if el.get(R_ID)]
    charts = [rels[i][1] for i in ids if rels[i][0] == REL + "chart"]
    assert all(c in pkg.names for c in charts)
    return pkg, sheet, drawing, charts


def series(pkg, chart):
    """(plot type, bar direction, category ref, value ref, cached values) of the chart's one series."""
    root = pkg.xml(chart)
    plot = root.find(f"{C}chart/{C}plotArea")
    kinds = [el for el in plot if el.tag in (f"{C}lineChart", f"{C}barChart")]
    assert len(kinds) == 1
    kind = kinds[0]
    bar_dir = kind.find(f"{C}barDir")
    (ser,) = kind.findall(f"{C}ser")
    cat = ser.find(f"{C}cat")
    cat_ref = cat.find(f".//{C}f").text
    val = ser.find(f"{C}val/{C}numRef")
    cache = val.find(f"{C}numCache")
    cached = None
    if cache is not None:
        pts = {int(p.get("idx")): float(p.find(f"{C}v").text) for p in cache.findall(f"{C}pt")}
        cached = [pts.get(i) for i in range(int(cache.find(f"{C}ptCount").get("val")))]
    return (kind.tag[len(C):], None if bar_dir is None else bar_dir.get("val"),
            cat_ref.replace("'", ""), val.find(f"{C}f").text.replace("'", ""), cached)


def _hand_inputs(raw_con):
    """Same synthetic orders as test_summary_by_hand_on_synthetic_orders in test_recalc.py.

        Country   Jan 2011  Feb 2011  Mar 2011  Total
        France       30.00      0.00     30.00  60.00
        Germany      10.00      0.00      0.00  10.00
        Belgium       0.00      0.00      5.00   5.00
        All          40.00      0.00     35.00  75.00

    As of 2011-04-30: customer 31 (France) has overdue ratio 56 / 27 = 2.07 and
    GBP 60.00 in the last 12 months; customer 32 (main country Belgium) has
    ratio 33 / 36 = 0.92 and GBP 15.00.

    Summary layout, by hand: month labels on row 5 in C:E (three months, February
    included), countries on rows 6-8, "All countries" on row 9; the call-list
    block's header is three rows lower (row 12), its countries on rows 13-15
    with revenue at risk in column E.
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


HAND_LINE = ("lineChart", None, "Summary!$C$5:$E$5", "Summary!$C$9:$E$9")
HAND_BAR = ("barChart", "bar", "Summary!$A$13:$A$15", "Summary!$E$13:$E$15")


@pytest.fixture(scope="module")
def built(tmp_path_factory):
    path = tmp_path_factory.mktemp("charts") / "book.xlsx"
    result = build(EXTRACT_CSV, path)
    return result, path


def test_charts_sheet_sits_after_pivot_and_holds_two_charts(built):
    _, path = built
    pkg, sheet, drawing, charts = chart_parts(path)
    assert load_workbook(path).sheetnames.index("Charts") == 6  # right after Pivot
    assert charts == ["xl/charts/chart1.xml", "xl/charts/chart2.xml"]
    ct = "application/vnd.openxmlformats-officedocument."
    assert pkg.content_type(drawing) == ct + "drawing+xml"
    assert all(pkg.content_type(c) == ct + "drawingml.chart+xml" for c in charts)


def test_series_point_at_the_summary_formula_ranges_on_the_extract(built):
    """8 countries and 25 months (Dec 2009 to Dec 2011) in the extract: Summary rows
    6-13 hold the countries, row 14 the totals, the call-list header is row 17 and
    its countries are rows 18-25."""
    _, path = built
    pkg, _, _, (line_chart, bar_chart) = chart_parts(path)
    assert series(pkg, line_chart)[:4] == ("lineChart", None, "Summary!$C$5:$AA$5", "Summary!$C$14:$AA$14")
    assert series(pkg, bar_chart)[:4] == ("barChart", "bar", "Summary!$A$18:$A$25", "Summary!$E$18:$E$25")
    # openpyxl writes no cached values: whatever opens the file draws from the cells.
    assert series(pkg, line_chart)[4] is None and series(pkg, bar_chart)[4] is None

    ws = load_workbook(path)["Summary"]
    assert ws["A14"].value == "All countries"
    assert [ws.cell(row=5, column=c).value.date() for c in (3, 27)] == [dt.date(2009, 12, 1),
                                                                        dt.date(2011, 12, 1)]
    assert all(ws.cell(row=14, column=c).value == f"=SUM({ws.cell(row=14, column=c).column_letter}6:"
               f"{ws.cell(row=14, column=c).column_letter}13)" for c in range(3, 28))
    assert ws["E17"].value == "Revenue at risk (GBP)"
    assert ws["A18"].value == "United Kingdom" and ws["A26"].value == "All countries"
    assert all(ws[f"E{r}"].value == f"=SUMIFS(CallAtRisk,CallCountry,$A{r})" for r in range(18, 26))


def test_series_ranges_by_hand_on_synthetic_orders(raw_con, tmp_path):
    path = write_book(_hand_inputs(raw_con), tmp_path / "hand.xlsx")
    pkg, _, _, (line_chart, bar_chart) = chart_parts(path)
    assert series(pkg, line_chart)[:4] == HAND_LINE
    assert series(pkg, bar_chart)[:4] == HAND_BAR
    ws = load_workbook(path)["Summary"]
    assert [ws.cell(row=13 + i, column=1).value for i in range(3)] == ["France", "Germany", "Belgium"]


def test_png_copy_hides_every_sheet_but_charts(built, tmp_path):
    _, path = built
    copy = tmp_path / "only.xlsx"
    _only_sheet_visible(path, "Charts", copy)
    wb = load_workbook(copy)
    assert [ws.title for ws in wb.worksheets if ws.sheet_state == "visible"] == ["Charts"]
    assert wb.active.title == "Charts"
    # Nothing else changed: same parts, and every part but workbook.xml and the sheets is identical.
    a, b = zipfile.ZipFile(path), zipfile.ZipFile(copy)
    assert a.namelist() == b.namelist()
    for name in a.namelist():
        if name != "xl/workbook.xml" and not name.startswith("xl/worksheets/sheet"):
            assert a.read(name) == b.read(name), name
    with pytest.raises(ValueError):
        _only_sheet_visible(path, "No Such Sheet", tmp_path / "x.xlsx")


@pytest.mark.libreoffice
def test_libreoffice_draws_the_hand_totals_and_follows_the_threshold(raw_con, tmp_path, soffice):
    """LibreOffice recalculates the Summary and stores what each chart shows.

    At threshold 2.0 only France (ratio 2.07) is at risk: 60, 0, 0.
    At 2.1 nobody is: 0, 0, 0. At 0.9 Belgium (0.92) joins: 60, 0, 15.
    The line chart is the monthly total, 40, 0, 35, whatever the threshold.
    """
    path = write_book(_hand_inputs(raw_con), tmp_path / "hand.xlsx")
    expected_bar = {2.0: [60.0, 0.0, 0.0], 2.1: [0.0, 0.0, 0.0], 0.9: [60.0, 0.0, 15.0]}
    for threshold, bar in expected_bar.items():
        copy = tmp_path / f"t{threshold}.xlsx"
        shutil.copy(path, copy)
        wb = load_workbook(copy)
        wb["Assumptions"]["B4"] = threshold
        wb.save(copy)
        out = recalculate(copy, tmp_path / f"out{threshold}", soffice)
        pkg, _, _, (line_chart, bar_chart) = chart_parts(out)
        assert series(pkg, line_chart) == (*HAND_LINE, [40.0, 0.0, 35.0])
        assert series(pkg, bar_chart) == (*HAND_BAR, bar), threshold


@pytest.mark.libreoffice
def test_libreoffice_chart_values_match_the_summary_on_the_extract(built, tmp_path, soffice):
    result, path = built
    out = recalculate(path, tmp_path / "out", soffice)
    pkg, _, _, (line_chart, bar_chart) = chart_parts(out)
    ws = load_workbook(out, data_only=True)["Summary"]
    monthly = series(pkg, line_chart)[4]
    assert monthly == pytest.approx([ws.cell(row=14, column=c).value for c in range(3, 28)], abs=0.005)
    assert round(sum(monthly), 2) == result.inputs.expected["revenue_total"] == 302163.44
    at_risk = series(pkg, bar_chart)[4]
    assert at_risk == pytest.approx([ws[f"E{r}"].value for r in range(18, 26)], abs=0.005)
    assert sum(at_risk) == pytest.approx(load_workbook(out, data_only=True)["Call List"]["F2"].value,
                                         abs=0.005)


@pytest.mark.libreoffice
def test_charts_sheet_exports_to_png(built, tmp_path, soffice):
    _, path = built
    png = export_sheet_png(path, "Charts", tmp_path / "charts.png", soffice)
    data = png.read_bytes()
    assert data[:8] == b"\x89PNG\r\n\x1a\n"
    width, height = struct.unpack(">II", data[16:24])
    assert height > width > 500  # one portrait page
