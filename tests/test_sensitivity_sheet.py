"""The Sensitivity sheet: pooled counts per (threshold, window) as inputs, rates and
grids as formulas.

The hand case reuses the made-up customers of test_sensitivity.py, whose counts are
worked out there; the extract case compares the recalculated sheet with Python.
"""

import pytest
from openpyxl import load_workbook

from callbook.pipeline import build
from callbook.recalc import recalculate
from callbook.sensitivity import THRESHOLDS, WINDOWS, run_sensitivity
from callbook.sqlrun import connect, load_raw_csv
from callbook.workbook import write_book
from conftest import EXTRACT_CSV
from test_charts import _hand_inputs
from test_sensitivity import CUTOFF, HAND, HAND_NON_RETURNING, NO_FLOOR, SYNTHETIC

# Rows 6-17 hold the 12 cells, threshold-major: row 6 = (1.5, 60), row 10 = (2.0, 90).
ROW_2_90 = 6 + 1 * 3 + 1
# Grids start three rows under the table (row 17): title 20, header 21, rows 22-25;
# then title 27, header 28, rows 29-32; then title 34, header 35, rows 36-39.
GRID_ROWS = (22, 29, 36)


def hand_book(raw_con, tmp_path):
    con = raw_con([list(r) for r in SYNTHETIC])
    result = run_sensitivity(con, [CUTOFF], min_gap=NO_FLOOR)
    inputs = _hand_inputs(raw_con)
    inputs.sensitivity = result
    return write_book(inputs, tmp_path / "hand.xlsx"), result


def _rates(c):
    """Columns L:S as Python computes them."""
    def div(a, b):
        return a / b if b else None
    return [div(c.flagged.listed, c.cutoffs), c.base_rate(), c.flagged.precision(),
            c.silence.precision(), c.recall(c.flagged), c.revenue_share(c.flagged),
            c.revenue_share(c.silence),
            div(c.flagged.hits - c.silence.hits, c.flagged.listed)]


def test_hand_sheet_holds_counts_formulas_and_names(raw_con, tmp_path):
    path, _ = hand_book(raw_con, tmp_path)
    wb = load_workbook(path)
    ws = wb["Sensitivity"]
    assert ws["A5"].value == "Threshold (overdue ratio)" and ws["N5"].value == "Precision, flagged"
    assert [(ws.cell(row=r, column=1).value, ws.cell(row=r, column=2).value) for r in range(6, 18)] == [
        (t, w) for t in THRESHOLDS for w in WINDOWS]
    # Threshold 2, 90 days: 1 cutoff, 7 scorable, 4 no order (540), 3 flagged, 2 hits (450),
    # longest-silent list 3 hits (240).
    assert [ws.cell(row=ROW_2_90, column=c).value for c in range(3, 12)] == [
        1, 7, 4, 540.0, 3, 2, 450.0, 3, 240.0]
    assert ws[f"N{ROW_2_90}"].value == f'=IF(G{ROW_2_90}>0,H{ROW_2_90}/G{ROW_2_90},"")'
    assert ws[f"S{ROW_2_90}"].value == f'=IF(G{ROW_2_90}>0,(H{ROW_2_90}-J{ROW_2_90})/G{ROW_2_90},"")'
    assert wb.defined_names["SensFlagged"].attr_text == "'Sensitivity'!$G$6:$G$17"
    assert wb.defined_names["SensThreshold"].attr_text == "'Sensitivity'!$A$6:$A$17"
    assert ws["A20"].value == "Precision of the flagged list"
    assert [ws.cell(row=21, column=c).value for c in range(2, 5)] == [60, 90, 120]
    assert ws["A22"].value == 1.5 and ws["A25"].value == 3.0
    assert ws["C23"].value == ('=IF(SUMIFS(SensFlagged,SensThreshold,$A23,SensWindow,C$21)>0,'
                               '(SUMIFS(SensFlaggedHits,SensThreshold,$A23,SensWindow,C$21))/'
                               'SUMIFS(SensFlagged,SensThreshold,$A23,SensWindow,C$21),"")')
    assert ws["B29"].value.startswith('=IF(SUMIFS(SensFlagged,SensThreshold,$A29,SensWindow,B$28)>0,'
                                      '(SUMIFS(SensFlaggedHits,SensThreshold,$A29,SensWindow,B$28)'
                                      '-SUMIFS(SensSilenceHits,')


@pytest.mark.libreoffice
def test_libreoffice_hand_rates_and_grids(raw_con, tmp_path, soffice):
    path, result = hand_book(raw_con, tmp_path)
    ws = load_workbook(recalculate(path, tmp_path / "out", soffice), data_only=True)["Sensitivity"]
    for i, c in enumerate(result.cells):
        got = [None if v == "" else v for v in (ws.cell(row=6 + i, column=col).value for col in range(12, 20))]
        assert got == pytest.approx(_rates(c), abs=1e-12), (c.threshold, c.window_days)
    # The precision grid, by hand from test_sensitivity.HAND: hits / listed.
    for i, t in enumerate(THRESHOLDS):
        listed, hits, silence = HAND[t]
        assert [ws.cell(row=22 + i, column=2 + j).value for j in range(3)] == pytest.approx(
            [h / listed for h in hits]), t
        assert [ws.cell(row=29 + i, column=2 + j).value for j in range(3)] == pytest.approx(
            [(h - s) / listed for h, s in zip(hits, silence)]), t
    # Revenue gap at threshold 2, 90 days: (450 - 240) / 540.
    assert ws["C37"].value == pytest.approx(210 / 540)
    assert ws["M10"].value == pytest.approx(HAND_NON_RETURNING[90] / 7)


@pytest.mark.libreoffice
def test_libreoffice_extract_sheet_equals_python_grid(tmp_path, soffice):
    result = build(EXTRACT_CSV, tmp_path / "book.xlsx")
    wb = load_workbook(recalculate(result.path, tmp_path / "out", soffice), data_only=True)
    assert wb.sheetnames.index("Sensitivity") == wb.sheetnames.index("Backtest") + 1
    ws = wb["Sensitivity"]
    con = connect()
    load_raw_csv(con, EXTRACT_CSV)
    grid = run_sensitivity(con)
    assert grid == result.inputs.sensitivity
    for i, c in enumerate(grid.cells):
        r = 6 + i
        assert [ws.cell(row=r, column=col).value for col in (1, 2, 3, 7, 8, 10)] == [
            c.threshold, c.window_days, 14, c.flagged.listed, c.flagged.hits, c.silence.hits]
        got = [None if v == "" else v for v in (ws.cell(row=r, column=col).value for col in range(12, 20))]
        assert got == pytest.approx(_rates(c), abs=1e-12), r
    for i, t in enumerate(THRESHOLDS):
        assert [ws.cell(row=22 + i, column=2 + j).value for j in range(3)] == pytest.approx(
            [grid.cell(t, w).flagged.precision() for w in WINDOWS], abs=1e-12)


def test_build_options_leave_the_sheet_out(tmp_path):
    no_sens = build(EXTRACT_CSV, tmp_path / "a.xlsx", sensitivity=False)
    names = load_workbook(no_sens.path).sheetnames
    assert "Backtest" in names and "Sensitivity" not in names
    no_bt = build(EXTRACT_CSV, tmp_path / "b.xlsx", backtest=False)
    assert "Sensitivity" not in load_workbook(no_bt.path).sheetnames
    assert no_bt.inputs.sensitivity is None
