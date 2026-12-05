"""The Backtest sheet: one row per cutoff, a pooled row, the precision chart, and
the Checks rows that recompute the pooled rates with SUMPRODUCT.

The hand case uses made-up counts small enough to divide in your head; the
extract case compares the recalculated sheet with the Python backtest.
"""

import datetime as dt
import shutil
from decimal import Decimal

import pytest
from openpyxl import load_workbook

from callbook.backtest import (CutoffComparison, RuleScore, compare_rules, month_ends, pool,
                               run_backtest)
from callbook.backtest_sheet import BacktestRow, BacktestSettings
from callbook.cadence import score
from callbook.clean import clean
from callbook.pipeline import add_backtest, build, gather_inputs
from callbook.recalc import recalculate
from callbook.sqlrun import connect, load_raw_csv
from callbook.workbook import write_book
from conftest import EXTRACT_CSV
from test_charts import C, _hand_inputs, chart_parts

# Made-up counts, four cutoffs. The last window runs past the data, so pooling skips it.
#  cutoff      full  scorable  no order  revenue   N  both  hits cad/flat  revenue cad/flat
HAND_ROWS = [
    BacktestRow(dt.date(2011, 1, 31), dt.date(2011, 5, 1), True, 10, 4, 100.0, 2, 1, 1, 2, 60.0, 30.0),
    BacktestRow(dt.date(2011, 2, 28), dt.date(2011, 5, 29), True, 20, 6, 300.0, 5, 3, 3, 1, 90.0, 200.0),
    # Nobody 90+ days quiet and nobody lost: N = 0, every rate is blank, not an error.
    BacktestRow(dt.date(2011, 3, 31), dt.date(2011, 6, 29), True, 5, 0, 0.0, 0, 0, 0, 0, 0.0, 0.0),
    BacktestRow(dt.date(2011, 4, 30), dt.date(2011, 7, 29), False, 99, 99, 999.0, 9, 9, 9, 9, 999.0, 999.0),
]
HAND_SETTINGS = BacktestSettings(window_days=90, threshold=2.0, min_orders=3, flat_days=90,
                                 data_end=dt.date(2011, 7, 15))

# Rates by hand, columns M:S = base rate, precision cad/flat, recall cad/flat, revenue cad/flat.
HAND_RATES = {
    6: [4 / 10, 1 / 2, 2 / 2, 1 / 4, 2 / 4, 60 / 100, 30 / 100],
    7: [6 / 20, 3 / 5, 1 / 5, 3 / 6, 1 / 6, 90 / 300, 200 / 300],
    8: [0.0, None, None, None, None, None, None],
    9: [1.0, 1.0, 1.0, 9 / 99, 9 / 99, 999 / 999, 999 / 999],
}
# Pooled over rows 6-8 (3 full windows): scorable 35, no order 10, revenue 400, N 7,
# on both lists 4, hits 4 and 3, revenue 150 and 230. Cadence precision is
# 4 / 7 = 57.1%, not the mean of 1/2 and 3/5.
HAND_POOLED_INPUTS = [3, 35, 10, 400.0, 7, 4, 4, 3, 150.0, 230.0]  # columns C:L
HAND_POOLED_RATES = [10 / 35, 4 / 7, 3 / 7, 4 / 10, 3 / 10, 150 / 400, 230 / 400]


def _as_comparison(b):
    """The same counts as backtest.compare_rules would return them."""
    return CutoffComparison(b.cutoff, b.window_complete, b.scorable, b.non_returning,
                            Decimal(str(b.revenue_non_returning)),
                            RuleScore(b.listed, b.cadence_hits, Decimal(str(b.cadence_revenue))),
                            RuleScore(b.listed, b.flat_hits, Decimal(str(b.flat_revenue))),
                            RuleScore(b.shared, 0, Decimal(0)))


def hand_book(raw_con, path):
    inputs = _hand_inputs(raw_con)
    inputs.backtest, inputs.backtest_settings = HAND_ROWS, HAND_SETTINGS
    pooled = pool([_as_comparison(b) for b in HAND_ROWS])
    # Python's pooled rates are the hand ones.
    assert [pooled.cadence.precision(), pooled.flat.precision(), pooled.recall(pooled.cadence),
            pooled.recall(pooled.flat), pooled.revenue_share(pooled.cadence),
            pooled.revenue_share(pooled.flat)] == pytest.approx(HAND_POOLED_RATES[1:])
    inputs.expected.update({
        "backtest_precision_cadence": pooled.cadence.precision(),
        "backtest_precision_flat": pooled.flat.precision(),
        "backtest_recall_cadence": pooled.recall(pooled.cadence),
        "backtest_recall_flat": pooled.recall(pooled.flat),
        "backtest_revenue_cadence": pooled.revenue_share(pooled.cadence),
        "backtest_revenue_flat": pooled.revenue_share(pooled.flat),
    })
    return write_book(inputs, path)


def line_series(pkg, chart):
    """[(title cell, category ref, value ref, cached values)] for each series of a line chart."""
    plot = pkg.xml(chart).find(f"{C}chart/{C}plotArea")
    (kind,) = [el for el in plot if el.tag.startswith(C) and el.tag.endswith("Chart")]
    assert kind.tag == f"{C}lineChart"
    out = []
    for ser in kind.findall(f"{C}ser"):
        title = ser.find(f"{C}tx//{C}v")
        val = ser.find(f"{C}val/{C}numRef")
        cache = val.find(f"{C}numCache")
        cached = None
        if cache is not None:
            pts = {int(p.get("idx")): float(p.find(f"{C}v").text) for p in cache.findall(f"{C}pt")}
            cached = [pts.get(i) for i in range(int(cache.find(f"{C}ptCount").get("val")))]
        out.append((None if title is None else title.text,
                    ser.find(f"{C}cat//{C}f").text.replace("'", ""),
                    val.find(f"{C}f").text.replace("'", ""), cached))
    return out


def test_hand_sheet_holds_inputs_and_rate_formulas(raw_con, tmp_path):
    path = hand_book(raw_con, tmp_path / "hand.xlsx")
    wb = load_workbook(path)
    assert wb.sheetnames.index("Backtest") == wb.sheetnames.index("Charts") + 1
    ws = wb["Backtest"]
    assert ws["A5"].value == "Cutoff (month-end)" and ws["N5"].value == "Precision, cadence"
    assert [ws.cell(row=6, column=c).value for c in range(3, 13)] == ["yes", 10, 4, 100.0, 2, 1, 1, 2, 60.0, 30.0]
    assert ws["C9"].value == "no"
    assert ws["N6"].value == '=IF(G6>0,I6/G6,"")'
    assert ws["S7"].value == '=IF(F7>0,L7/F7,"")'
    assert ws["A10"].value == "Pooled, full windows"
    assert ws["I10"].value == '=SUMIFS(I6:I9,BtFull,"yes")'
    assert ws["N10"].value == '=IF(G10>0,I10/G10,"")'
    names = {n: wb.defined_names[n].attr_text for n in ("BtFull", "BtListed", "BtPooledPrecisionCadence")}
    assert names == {"BtFull": "'Backtest'!$C$6:$C$9", "BtListed": "'Backtest'!$G$6:$G$9",
                     "BtPooledPrecisionCadence": "'Backtest'!$N$10"}

    checks = wb["Checks"]
    assert checks["A12"].value == "Backtest pooled precision, cadence rule"
    assert checks["B12"].value == '=SUMPRODUCT(--(BtFull="yes"),BtCadenceHits)/SUMPRODUCT(--(BtFull="yes"),BtListed)'
    assert checks["C12"].value == pytest.approx(4 / 7)
    assert checks["B17"].value == ('=SUMPRODUCT(--(BtFull="yes"),BtFlatRevenue)/'
                                   'SUMPRODUCT(--(BtFull="yes"),BtNoOrderRevenue)')
    assert checks["A19"].value == "All checks"


def test_hand_chart_plots_both_precision_columns_by_cutoff(raw_con, tmp_path):
    path = hand_book(raw_con, tmp_path / "hand.xlsx")
    pkg, _, _, charts = chart_parts(path, "Backtest")
    (chart,) = charts
    got = line_series(pkg, chart)
    assert [s[1:3] for s in got] == [
        ("Backtest!$A$6:$A$9", "Backtest!$N$6:$N$9"),  # cadence precision
        ("Backtest!$A$6:$A$9", "Backtest!$O$6:$O$9"),  # flat precision
        ("Backtest!$A$6:$A$9", "Backtest!$M$6:$M$9"),  # base rate
    ]
    assert [s[0] for s in got] == ["Cadence rule (top N by overdue ratio)",
                                   "Flat rule (no order in 90+ days)", "Base rate (a random list)"]
    # The Charts sheet keeps its own two charts.
    assert len(chart_parts(path)[3]) == 2


def test_build_without_backtest_has_no_backtest_sheet_or_checks(tmp_path):
    result = build(EXTRACT_CSV, tmp_path / "book.xlsx", backtest=False)
    wb = load_workbook(result.path)
    assert "Backtest" not in wb.sheetnames
    assert wb["Checks"]["A13"].value == "All checks"  # the 8 workbook checks only
    assert not any(k.startswith("backtest_") for k in result.inputs.expected)


def test_default_cutoffs_stop_at_the_as_of_date():
    con = connect()
    load_raw_csv(con, EXTRACT_CSV)
    report = clean(con)
    inputs = gather_inputs(con, score(con, as_of=dt.date(2010, 12, 31)), report)
    add_backtest(con, inputs)
    assert [b.cutoff for b in inputs.backtest] == month_ends(dt.date(2010, 6, 30), dt.date(2010, 12, 31))


@pytest.mark.libreoffice
def test_libreoffice_hand_rates_pooled_row_and_checks(raw_con, tmp_path, soffice):
    path = hand_book(raw_con, tmp_path / "hand.xlsx")
    out = recalculate(path, tmp_path / "out", soffice)
    wb = load_workbook(out, data_only=True)
    ws = wb["Backtest"]
    for r, rates in HAND_RATES.items():
        got = [ws.cell(row=r, column=c).value for c in range(13, 20)]
        got = [None if v == "" else v for v in got]
        assert got == pytest.approx(rates), r
    assert [ws.cell(row=10, column=c).value for c in range(3, 13)] == pytest.approx(HAND_POOLED_INPUTS)
    assert [ws.cell(row=10, column=c).value for c in range(13, 20)] == pytest.approx(HAND_POOLED_RATES)

    checks = wb["Checks"]
    assert [checks.cell(row=r, column=2).value for r in range(12, 18)] == pytest.approx(HAND_POOLED_RATES[1:])
    assert [checks.cell(row=r, column=5).value for r in range(4, 18)] == ["PASS"] * 14
    assert checks["E19"].value == "PASS"

    # The chart draws the recalculated precision cells.
    pkg, _, _, (chart,) = chart_parts(out, "Backtest")
    cadence, flat, base = (s[3] for s in line_series(pkg, chart))
    assert cadence[:2] == pytest.approx([0.5, 0.6]) and cadence[3] == pytest.approx(1.0)
    assert flat[:2] == pytest.approx([1.0, 0.2])
    assert base == pytest.approx([0.4, 0.3, 0.0, 1.0])


@pytest.mark.libreoffice
def test_libreoffice_check_fails_when_python_disagrees(raw_con, tmp_path, soffice):
    """Move the expected pooled cadence precision by 0.0001 percentage points (1e-6):
    the check must fail, so it is not just comparing a formula with itself."""
    path = hand_book(raw_con, tmp_path / "hand.xlsx")
    copy = tmp_path / "off.xlsx"
    shutil.copy(path, copy)
    wb = load_workbook(copy)
    wb["Checks"]["C12"] = 4 / 7 + 1e-6
    wb.save(copy)
    checks = load_workbook(recalculate(copy, tmp_path / "out", soffice), data_only=True)["Checks"]
    assert checks["E12"].value == "FAIL"
    assert checks["E13"].value == "PASS"
    assert checks["E19"].value == "FAIL"


@pytest.fixture(scope="module")
def extract_book(tmp_path_factory, soffice):
    tmp = tmp_path_factory.mktemp("btsheet")
    result = build(EXTRACT_CSV, tmp / "book.xlsx")
    values = load_workbook(recalculate(result.path, tmp / "out", soffice), data_only=True)
    # The Python backtest, run on its own.
    con = connect()
    load_raw_csv(con, EXTRACT_CSV)
    comparisons = compare_rules(con, run_backtest(con))
    return result, values, comparisons


def _rates(c):
    return [c.non_returning / c.scorable, c.cadence.precision(), c.flat.precision(),
            c.recall(c.cadence), c.recall(c.flat), c.revenue_share(c.cadence), c.revenue_share(c.flat)]


@pytest.mark.libreoffice
def test_libreoffice_extract_rows_and_pooled_cells_equal_the_python_backtest(extract_book):
    result, wb, comparisons = extract_book
    ws = wb["Backtest"]
    assert len(comparisons) == 16
    for i, c in enumerate(comparisons):
        r = 6 + i
        assert ws.cell(row=r, column=1).value.date() == c.cutoff
        assert ws.cell(row=r, column=3).value == ("yes" if c.window_complete else "no")
        assert [ws.cell(row=r, column=col).value for col in (4, 5, 7, 8, 9, 10)] == [
            c.scorable, c.non_returning, c.flat.listed, c.shared.listed, c.cadence.hits, c.flat.hits]
        got = [None if v == "" else v for v in (ws.cell(row=r, column=col).value for col in range(13, 20))]
        assert got == pytest.approx(_rates(c), abs=1e-12), c.cutoff
    pooled = pool(comparisons)
    assert ws["A22"].value == "Pooled, full windows" and ws["C22"].value == 15
    assert [ws.cell(row=22, column=col).value for col in range(13, 20)] == pytest.approx(_rates(pooled), abs=1e-12)
    # The Checks rows (SUMPRODUCT) match the same Python numbers, and pass.
    checks = wb["Checks"]
    assert [checks.cell(row=r, column=2).value for r in range(12, 18)] == pytest.approx(_rates(pooled)[1:], abs=1e-12)
    assert [checks.cell(row=r, column=5).value for r in range(12, 18)] == ["PASS"] * 6
    assert result.inputs.expected["backtest_precision_cadence"] == pooled.cadence.precision()


def test_extract_chart_references_all_16_cutoffs(tmp_path):
    result = build(EXTRACT_CSV, tmp_path / "book.xlsx")
    pkg, _, _, (chart,) = chart_parts(result.path, "Backtest")
    assert [s[1:3] for s in line_series(pkg, chart)] == [
        ("Backtest!$A$6:$A$21", "Backtest!$N$6:$N$21"),
        ("Backtest!$A$6:$A$21", "Backtest!$O$6:$O$21"),
        ("Backtest!$A$6:$A$21", "Backtest!$M$6:$M$21"),
    ]
