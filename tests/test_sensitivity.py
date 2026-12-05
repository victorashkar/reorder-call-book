"""Sensitivity grid: a synthetic case worked by hand, the grid's shape, and the
list getting shorter as the threshold rises.

Every customer in the synthetic case is made up.
"""

import csv
import datetime as dt
from decimal import Decimal

import pytest

from callbook.backtest import RuleScore, month_ends, run_backtest
from callbook.cli import main
from callbook.sensitivity import (CSV_COLUMNS, THRESHOLDS, WINDOWS, csv_rows, run_sensitivity,
                                  write_csv)
from conftest import EXTRACT_CSV, line

# The hand working (here and in docs/HOW_IT_WORKS.md) predates the usual gap floor and
# uses gaps of 10 days, so these synthetic cases are scored with no floor.
NO_FLOOR = 0
CUTOFF = dt.date(2011, 3, 31)
# Windows after 2011-03-31: 60 days -> 05-30, 90 days -> 06-29, 120 days -> 07-29.


def order(cust, day: dt.date, price=10.0):
    return line(f"{cust}{day:%Y%m%d}", "22423", 1, f"{day} 10:00:00", price, cust)


def rhythm(cust, last: dt.date, gap: int, price=10.0):
    """Three order days `gap` days apart, the last one on `last`."""
    return [order(cust, last - dt.timedelta(days=gap * k), price) for k in (2, 1, 0)]


D = dt.date
# Worked by hand as of 2011-03-31. Ratio = days since last order / usual gap.
#  customer  usual gap  days since  ratio  next order        12-month revenue
#  4001      10         30          3.00   none              300
#  4002      20         40          2.00   05-15 (in 60)      30
#  4003      40         60          1.50   06-15 (in 90)      30
#  4004      30         80          2.67   07-20 (in 120)    150
#  4005      60         90          1.50   none               60
#  4006      100        120         1.20   none               30
#  4007      5          5           1.00   04-02 (in 60)      30
#  4099: two order days (01-01, 09-01), not scorable; its 09-01 order puts the end of
#        the data past every window of the 03-31 cutoff.
SYNTHETIC = (
    rhythm("4001", D(2011, 3, 1), 10, 100.0)
    + rhythm("4002", D(2011, 2, 19), 20) + [order("4002", D(2011, 5, 15))]
    + rhythm("4003", D(2011, 1, 30), 40) + [order("4003", D(2011, 6, 15))]
    + rhythm("4004", D(2011, 1, 10), 30, 50.0) + [order("4004", D(2011, 7, 20))]
    + rhythm("4005", D(2010, 12, 31), 60, 20.0)
    + rhythm("4006", D(2010, 12, 1), 100)
    + rhythm("4007", D(2011, 3, 26), 5) + [order("4007", D(2011, 4, 2))]
    + [order("4099", D(2011, 1, 1)), order("4099", D(2011, 9, 1))]
)

# Flagged (ratio >= threshold): 1.5 -> 4001-4005 (5); 2 -> 4001, 4002, 4004 (3);
# 2.5 -> 4001, 4004 (2); 3 -> 4001 (1).
# Same-length list by days since last order: 4006 (120), 4005 (90), 4004 (80),
# 4003 (60), 4002 (40), 4001 (30), 4007 (5).
# No order in the window: 60 days -> 4001, 4003, 4004, 4005, 4006 (5 of 7);
# 90 -> 4001, 4004, 4005, 4006 (4); 120 -> 4001, 4005, 4006 (3).
#                     listed  hits in 60/90/120     silence hits in 60/90/120
HAND = {
    1.5: (5, (4, 3, 2), (4, 3, 2)),  # silence top 5: 4006 4005 4004 4003 4002
    2.0: (3, (2, 2, 1), (3, 3, 2)),  # silence top 3: 4006 4005 4004
    2.5: (2, (2, 2, 1), (2, 2, 2)),  # silence top 2: 4006 4005
    3.0: (1, (1, 1, 1), (1, 1, 1)),  # silence top 1: 4006
}
HAND_NON_RETURNING = {60: 5, 90: 4, 120: 3}


@pytest.fixture
def synthetic(raw_con):
    con = raw_con([list(r) for r in SYNTHETIC])
    return con, run_sensitivity(con, [CUTOFF, D(2011, 6, 30)], min_gap=NO_FLOOR)


def test_synthetic_ratios_are_the_hand_ones(synthetic):
    con, _ = synthetic
    run_backtest(con, [CUTOFF], min_gap=NO_FLOOR)
    got = dict(con.execute("SELECT customer_id, round(overdue_ratio, 4) FROM backtest_accounts "
                           "WHERE scorable").fetchall())
    assert got == {"4001": 3.0, "4002": 2.0, "4003": 1.5, "4004": round(80 / 30, 4),
                   "4005": 1.5, "4006": 1.2, "4007": 1.0}


def test_grid_shape_and_order(synthetic):
    _, result = synthetic
    assert result.thresholds == THRESHOLDS == (1.5, 2.0, 2.5, 3.0)
    assert result.windows == WINDOWS == (60, 90, 120)
    assert len(result.cells) == 12
    assert [(c.threshold, c.window_days) for c in result.cells] == [
        (t, w) for t in THRESHOLDS for w in WINDOWS]
    rows = csv_rows(result)
    assert len(rows) == 12 and all(len(r) == len(CSV_COLUMNS) for r in rows)


def test_cutoff_whose_longest_window_runs_past_the_data_is_left_out(synthetic):
    # Data ends 2011-09-01. 06-30 + 120 days = 10-28, past it; 03-31 + 120 = 07-29 is not.
    _, result = synthetic
    assert result.data_end == D(2011, 9, 1)
    assert result.cutoffs == [CUTOFF] and result.skipped == [D(2011, 6, 30)]
    assert {c.cutoffs for c in result.cells} == {1}


def test_synthetic_cells_match_the_hand_working(synthetic):
    _, result = synthetic
    for t, (listed, hits, silence_hits) in HAND.items():
        for w, h, s in zip(WINDOWS, hits, silence_hits):
            c = result.cell(t, w)
            assert (c.scorable, c.non_returning) == (7, HAND_NON_RETURNING[w]), (t, w)
            assert (c.flagged.listed, c.flagged.hits) == (listed, h), (t, w)
            assert (c.silence.listed, c.silence.hits) == (listed, s), (t, w)


def test_synthetic_revenue_at_threshold_2_and_90_days(synthetic):
    """No order in 90 days: 4001 (300), 4004 (150), 4005 (60), 4006 (30) = 540.
    Flagged hits 4001 + 4004 = 450; silence list 4006, 4005, 4004 = 240."""
    _, result = synthetic
    c = result.cell(2.0, 90)
    assert c.revenue_non_returning == Decimal("540.00")
    assert c.flagged == RuleScore(3, 2, Decimal("450.00"))
    assert c.silence == RuleScore(3, 3, Decimal("240.00"))
    assert c.flagged.precision() == pytest.approx(2 / 3)
    assert c.silence.precision() == 1.0
    assert c.recall(c.flagged) == 0.5
    assert c.revenue_share(c.flagged) == pytest.approx(450 / 540)
    assert c.revenue_share(c.silence) == pytest.approx(240 / 540)
    assert c.base_rate() == pytest.approx(4 / 7)


def test_list_gets_no_longer_as_the_threshold_rises(synthetic):
    _, result = synthetic
    for w in WINDOWS:
        lengths = [result.cell(t, w).flagged.listed for t in THRESHOLDS]
        assert lengths == [5, 3, 2, 1]
        assert all(a >= b for a, b in zip(lengths, lengths[1:]))


def test_list_length_does_not_depend_on_the_window(synthetic):
    _, result = synthetic
    for t in THRESHOLDS:
        assert len({result.cell(t, w).flagged.listed for w in WINDOWS}) == 1


def test_flagged_counts_equal_the_backtest_run_at_each_threshold(synthetic):
    con, result = synthetic
    for t in THRESHOLDS:
        (r,) = run_backtest(con, [CUTOFF], threshold=t, min_gap=NO_FLOOR).cutoffs
        assert r.flagged == result.cell(t, 90).flagged.listed, t


def test_no_cutoff_with_a_full_window_is_an_error(raw_con):
    con = raw_con([list(r) for r in SYNTHETIC])
    with pytest.raises(ValueError, match="no cutoff has a full 120-day window"):
        run_sensitivity(con, [D(2011, 6, 30)])


def test_extract_grid_is_monotonic_and_matches_the_backtest(extract_con):
    """Real extract: per window, the pooled list never gets longer as the threshold
    rises, and the flagged count equals what run_backtest reports at that threshold."""
    result = run_sensitivity(extract_con)
    assert len(result.cells) == 12
    # Data ends 2011-12-08; 2011-07-31 + 120 = 11-28 fits, 2011-08-31 + 120 = 12-29 does not.
    assert result.cutoffs == month_ends(D(2010, 6, 30), D(2011, 7, 31))
    assert result.skipped == [D(2011, 8, 31), D(2011, 9, 30)]
    for w in WINDOWS:
        lengths = [result.cell(t, w).flagged.listed for t in THRESHOLDS]
        assert lengths == sorted(lengths, reverse=True) and lengths[0] > lengths[-1]
    for t in THRESHOLDS:
        flagged = sum(r.flagged for r in run_backtest(extract_con, result.cutoffs, threshold=t).cutoffs)
        assert flagged == result.cell(t, 90).flagged.listed, t
    # A longer window can only turn "no order" into "ordered", never back.
    for t in THRESHOLDS:
        lost = [result.cell(t, w).non_returning for w in WINDOWS]
        assert lost == sorted(lost, reverse=True)


def test_cli_writes_the_grid_csv(tmp_path, capsys):
    out = tmp_path / "sens.csv"
    assert main(["backtest", "--sensitivity", "--source", str(EXTRACT_CSV),
                 "--sensitivity-out", str(out)]) == 0
    text = capsys.readouterr().out
    assert "pooled over 14 cutoffs 2010-06-30 .. 2011-07-31" in text
    with open(out, newline="") as fh:
        rows = list(csv.DictReader(fh))
    assert list(rows[0]) == CSV_COLUMNS
    assert [(r["threshold"], r["window_days"]) for r in rows] == [
        (f"{t:g}", str(w)) for t in THRESHOLDS for w in WINDOWS]


def test_cli_custom_grid_and_empty_window(tmp_path, capsys):
    out = tmp_path / "sens.csv"
    assert main(["backtest", "--sensitivity", "--source", str(EXTRACT_CSV), "--thresholds", "2,4",
                 "--windows", "30", "--sensitivity-out", str(out)]) == 0
    assert len(out.read_text().splitlines()) == 3
    # No cutoff between 2011-09-30 and 2011-09-30 has a 400-day window inside the data.
    assert main(["backtest", "--sensitivity", "--source", str(EXTRACT_CSV), "--first", "2011-09-01",
                 "--windows", "400", "--sensitivity-out", str(out)]) == 2
    assert "no cutoff has a full 400-day window" in capsys.readouterr().err


def test_write_csv_round_trip(synthetic, tmp_path):
    _, result = synthetic
    path = write_csv(result, tmp_path / "a" / "grid.csv")
    with open(path, newline="") as fh:
        rows = list(csv.DictReader(fh))
    row = next(r for r in rows if r["threshold"] == "2" and r["window_days"] == "90")
    assert (row["flagged"], row["flagged_no_order"], row["no_order"]) == ("3", "2", "4")
    assert row["precision_flagged"] == "0.666667" and row["precision_silence"] == "1.000000"
    assert row["revenue_no_order"] == "540.00" and row["flagged_revenue_no_order"] == "450.00"
