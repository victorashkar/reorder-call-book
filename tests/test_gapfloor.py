"""Gap-floor sweep: the backtest scored at several floors on the usual gap."""

import csv
import datetime as dt
from decimal import Decimal

import pytest

from callbook.backtest import RuleScore, compare_rules, month_ends, run_backtest
from callbook.cli import main
from callbook.gapfloor import CSV_COLUMNS, FLOORS, format_sweep, run_floor_sweep, write_csv
from conftest import EXTRACT_CSV
from test_backtest import COMPARE, CUTOFF


def test_sweep_matches_the_hand_working(raw_con):
    """COMPARE from test_backtest, as of 2011-03-31, threshold 2.0, 90-day window.

    | Account | Median gap | Days since | Floor 0 | Floor 14     | Floor 21     | No order |
    |---------|-----------:|-----------:|--------:|-------------:|-------------:|----------|
    | 2001    | 120        |  90        | 0.75    | 0.75         | 0.75         |          |
    | 2002    | 150        | 150        | 1.00    | 1.00         | 1.00         | yes      |
    | 2003    |  10        |  40        | 4.00 F  | 40/14 2.86 F | 40/21 1.90   | yes      |
    | 2004    |  20        |  60        | 3.00 F  | 3.00 F       | 60/21 2.86 F |          |
    | 2005    |  30        |  10        | 0.33    | 0.33         | 0.33         |          |
    | 2006    |  40        | 110        | 2.75 F  | 2.75 F       | 2.75 F       | yes      |
    | 2008    |  10        |  20        | 2.00 F  | 20/14 1.43   | 20/21 0.95   | yes      |

    Flat list (90+ days): 2001, 2002, 2006, so N = 3 at every floor. The top 3 by
    ratio are 2003, 2004 and 2006 at every floor (only their order changes), so the
    equal-length comparison does not move. The flagged list does:
    floor 0: 2003, 2004, 2006, 2008 -> 4 listed, 3 with no order (1,500 + 150 + 60);
    floor 14: 2003, 2004, 2006 -> 3 listed, 2 with no order (1,650);
    floor 21: 2004, 2006 -> 2 listed, 1 with no order (150).
    Median gaps below the floor: none at 0; 2003 and 2008 at 14; also 2004 at 21.
    """
    con = raw_con([list(r) for r in COMPARE])
    sweep = run_floor_sweep(con, [CUTOFF], floors=(21, 0, 14))
    assert [r.min_gap for r in sweep.rows] == [0, 14, 21]
    assert sweep.cutoffs == [CUTOFF]
    for r in sweep.rows:
        assert r.pooled.flat == RuleScore(3, 2, Decimal("350.00"))
        assert r.pooled.cadence == RuleScore(3, 2, Decimal("1650.00"))
        assert r.pooled.non_returning == 4
    got = {r.min_gap: (r.below_floor, r.flagged) for r in sweep.rows}
    assert got == {
        0: (0, RuleScore(4, 3, Decimal("1710.00"))),
        14: (2, RuleScore(3, 2, Decimal("1650.00"))),
        21: (3, RuleScore(2, 1, Decimal("150.00"))),
    }
    text = format_sweep(sweep)
    assert "pooled over 1 cutoffs 2011-03-31 .. 2011-03-31" in text
    row14 = next(l for l in text.splitlines() if l.split()[:1] == ["14"])
    assert row14.split() == ["14", "2", "3", "66.7%", "66.7%", "86.4%", "18.3%", "3", "66.7%"]


def test_recomputed_ratio_equals_a_backtest_run_at_that_floor(extract_con):
    """Scoring one floor-0 backtest at floor f must equal running the backtest at f."""
    cutoffs = month_ends(dt.date(2011, 3, 1), dt.date(2011, 6, 30))
    base = run_backtest(extract_con, cutoffs, min_gap=0)
    recomputed = {f: compare_rules(extract_con, base, min_gap=f) for f in (7, 14, 28)}
    for f, comparisons in recomputed.items():
        direct = compare_rules(extract_con, run_backtest(extract_con, cutoffs, min_gap=f))
        assert comparisons == direct, f


def test_flagged_count_equals_run_backtest_at_each_floor(extract_con):
    cutoffs = month_ends(dt.date(2011, 3, 1), dt.date(2011, 6, 30))
    sweep = run_floor_sweep(extract_con, cutoffs, floors=(0, 14))
    for r in sweep.rows:
        direct = run_backtest(extract_con, cutoffs, min_gap=r.min_gap)
        assert r.flagged.listed == sum(c.flagged for c in direct.cutoffs if c.window_complete)
        assert r.flagged.hits == sum(c.flagged_non_returning for c in direct.cutoffs if c.window_complete)
    # A higher floor can only lower ratios, so the flagged list can only get shorter.
    assert sweep.row(14).flagged.listed <= sweep.row(0).flagged.listed
    assert sweep.row(14).below_floor >= sweep.row(0).below_floor == 0


def test_bad_floors_are_rejected(raw_con):
    con = raw_con([list(r) for r in COMPARE])
    with pytest.raises(ValueError, match="0 or more"):
        run_floor_sweep(con, [CUTOFF], floors=(-1, 14))
    with pytest.raises(ValueError, match="no cutoff has a full 90-day window"):
        run_floor_sweep(con, [dt.date(2011, 6, 30)])


def test_csv_and_cli(tmp_path, capsys):
    out = tmp_path / "floor.csv"
    assert main(["backtest", "--source", str(EXTRACT_CSV), "--first", "2011-05-01",
                 "--last", "2011-07-31", "--floors", "0,14", "--floor-out", str(out)]) == 0
    text = capsys.readouterr().out
    assert "usual gap floor sweep: window 90 days, threshold 2" in text
    assert f"wrote {out}" in text
    with open(out) as fh:
        rows = list(csv.reader(fh))
    assert rows[0] == CSV_COLUMNS
    assert [r[0] for r in rows[1:]] == ["0", "14"]
    assert {r[4] for r in rows[1:]} == {"3"}  # 2011-05-31, 06-30, 07-31 all have full windows


def test_default_floor_list_and_write_csv(raw_con, tmp_path):
    assert FLOORS == (0, 3, 7, 10, 14, 21, 28)
    con = raw_con([list(r) for r in COMPARE])
    path = write_csv(run_floor_sweep(con, [CUTOFF]), tmp_path / "f.csv")
    with open(path) as fh:
        rows = list(csv.DictReader(fh))
    assert [r["min_gap_days"] for r in rows] == ["0", "3", "7", "10", "14", "21", "28"]
    assert rows[0]["flagged"] == "4" and rows[4]["flagged"] == "3"
