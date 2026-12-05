"""Sensitivity of the backtest to the overdue threshold and the window length.

A result that holds only at one setting is not a finding. This runs the backtest
once per window length and, from the same per-account scores, builds the flagged
list at each threshold. For every (threshold, window) pair it reports, pooled
over the cutoffs:

- the flagged list (scorable accounts with an overdue ratio at or above the
  threshold): its length, how many of its accounts placed no order in the
  window (hits), and their trailing 12-month revenue;
- a list of the same length chosen by days since the last order alone (the
  longest-silent accounts), the flat rule's idea at a matching list length.

Comparing the two at equal length is what makes the precision comparison fair:
a longer list catches more lost accounts just by being longer.

The threshold only decides who is flagged; it does not change the scores or the
outcomes. So one backtest per window gives every threshold, and the flagged
count at a threshold equals what `run_backtest(threshold=...)` reports.

Pooling uses only the cutoffs whose longest window in the grid fits inside the
data, so every cell of the grid is measured on the same cutoffs. That is one
fewer cutoff than the Backtest sheet's 90-day pooled row when the grid includes
a 120-day window.
"""

from __future__ import annotations

import csv
import datetime as dt
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path

import duckdb

from .backtest import FIRST_CUTOFF, LAST_CUTOFF, RuleScore, month_ends, run_backtest
from .cadence import DEFAULT_MIN_GAP, DEFAULT_MIN_ORDERS

THRESHOLDS = (1.5, 2.0, 2.5, 3.0)
WINDOWS = (60, 90, 120)


@dataclass(frozen=True)
class SensitivityCell:
    """One (threshold, window) pair, pooled over the common cutoffs."""
    threshold: float
    window_days: int
    cutoffs: int                   # cutoffs pooled
    scorable: int                  # scorable accounts, summed over cutoffs
    non_returning: int             # of those, accounts with no order in the window
    revenue_non_returning: Decimal  # their trailing 12-month revenue
    flagged: RuleScore             # ratio at or above the threshold
    silence: RuleScore             # same number of accounts, longest days since last order

    def base_rate(self) -> float | None:
        return self.non_returning / self.scorable if self.scorable else None

    def recall(self, rule: RuleScore) -> float | None:
        return rule.hits / self.non_returning if self.non_returning else None

    def revenue_share(self, rule: RuleScore) -> float | None:
        if not self.revenue_non_returning:
            return None
        return float(rule.revenue_hit / self.revenue_non_returning)

    def listed_per_cutoff(self) -> float | None:
        return self.flagged.listed / self.cutoffs if self.cutoffs else None


@dataclass(frozen=True)
class SensitivityResult:
    thresholds: tuple[float, ...]
    windows: tuple[int, ...]
    min_orders: int
    data_end: dt.date
    cutoffs: list[dt.date]         # the cutoffs pooled in every cell
    skipped: list[dt.date]         # cutoffs whose longest window runs past the data
    cells: list[SensitivityCell]   # threshold-major: (t1, w1), (t1, w2), ...
    min_gap: float = DEFAULT_MIN_GAP

    def cell(self, threshold: float, window_days: int) -> SensitivityCell:
        for c in self.cells:
            if c.threshold == threshold and c.window_days == window_days:
                return c
        raise KeyError((threshold, window_days))


def silence_order(row) -> tuple:
    """Sort key for the same-length comparison list: longest silence first; ties go
    to the higher overdue ratio, then the larger trailing revenue, then the lower ID."""
    customer_id, days, ratio, revenue, _ = row
    return (-days, -(ratio or 0.0), -revenue, customer_id)


def _score(rows) -> RuleScore:
    lost = [r for r in rows if not r[4]]
    return RuleScore(len(rows), len(lost), sum((r[3] for r in lost), start=Decimal(0)))


def _add(a: RuleScore, b: RuleScore) -> RuleScore:
    return RuleScore(a.listed + b.listed, a.hits + b.hits, a.revenue_hit + b.revenue_hit)


def run_sensitivity(
    con: duckdb.DuckDBPyConnection,
    cutoffs: list[dt.date] | None = None,
    thresholds: tuple[float, ...] = THRESHOLDS,
    windows: tuple[int, ...] = WINDOWS,
    min_orders: int = DEFAULT_MIN_ORDERS,
    min_gap: float = DEFAULT_MIN_GAP,
) -> SensitivityResult:
    """Run the backtest once per window over the raw_lines in `con` and pool each
    (threshold, window) cell over the cutoffs whose longest window is observed."""
    thresholds = tuple(sorted(set(float(t) for t in thresholds)))
    windows = tuple(sorted(set(int(w) for w in windows)))
    if not thresholds or not windows:
        raise ValueError("need at least one threshold and one window")
    cutoffs = sorted(cutoffs if cutoffs is not None else month_ends(FIRST_CUTOFF, LAST_CUTOFF))
    longest = windows[-1]

    # Longest window first: it fixes which cutoffs every cell can use.
    first = run_backtest(con, cutoffs, window_days=longest, min_orders=min_orders,
                         min_gap=min_gap)
    data_end = first.data_end
    common = [r.cutoff for r in first.cutoffs if r.window_complete]
    skipped = [r.cutoff for r in first.cutoffs if not r.window_complete]
    if not common:
        raise ValueError(f"no cutoff has a full {longest}-day window before the data ends on {data_end}")

    cells: dict[tuple[float, int], SensitivityCell] = {}
    for w in reversed(windows):
        if w != longest:
            run_backtest(con, common, window_days=w, min_orders=min_orders, min_gap=min_gap)
        scorable = non_returning = 0
        revenue_lost = Decimal(0)
        flagged = {t: RuleScore(0, 0, Decimal(0)) for t in thresholds}
        silence = {t: RuleScore(0, 0, Decimal(0)) for t in thresholds}
        for cutoff in common:
            rows = con.execute(
                "SELECT customer_id, days_since_last, overdue_ratio, revenue_12m, returned "
                "FROM backtest_accounts WHERE cutoff = ? AND scorable", [cutoff]).fetchall()
            scorable += len(rows)
            everyone = _score(rows)
            non_returning += everyone.hits
            revenue_lost += everyone.revenue_hit
            by_silence = sorted(rows, key=silence_order)
            for t in thresholds:
                listed = [r for r in rows if r[2] is not None and r[2] >= t]
                flagged[t] = _add(flagged[t], _score(listed))
                silence[t] = _add(silence[t], _score(by_silence[:len(listed)]))
        for t in thresholds:
            cells[(t, w)] = SensitivityCell(t, w, len(common), scorable, non_returning,
                                            revenue_lost, flagged[t], silence[t])
    ordered = [cells[(t, w)] for t in thresholds for w in windows]
    return SensitivityResult(thresholds, windows, min_orders, data_end, common, skipped, ordered,
                             min_gap)


CSV_COLUMNS = [
    "threshold", "window_days", "cutoffs_pooled", "first_cutoff", "last_cutoff",
    "scorable", "no_order", "revenue_no_order", "base_rate",
    "flagged", "flagged_per_cutoff", "flagged_no_order", "flagged_revenue_no_order",
    "precision_flagged", "recall_flagged", "revenue_captured_flagged", "lift_flagged",
    "silence_no_order", "silence_revenue_no_order",
    "precision_silence", "revenue_captured_silence",
]


def _r(x: float | None, places: int = 6) -> str:
    return "" if x is None else f"{x:.{places}f}"


def csv_rows(result: SensitivityResult) -> list[list[str]]:
    out = []
    for c in result.cells:
        base, prec = c.base_rate(), c.flagged.precision()
        out.append([
            f"{c.threshold:g}", str(c.window_days), str(c.cutoffs),
            result.cutoffs[0].isoformat(), result.cutoffs[-1].isoformat(),
            str(c.scorable), str(c.non_returning), f"{c.revenue_non_returning:.2f}", _r(base),
            str(c.flagged.listed), _r(c.listed_per_cutoff(), 1), str(c.flagged.hits),
            f"{c.flagged.revenue_hit:.2f}",
            _r(prec), _r(c.recall(c.flagged)), _r(c.revenue_share(c.flagged)),
            _r(prec / base if prec is not None and base else None, 4),
            str(c.silence.hits), f"{c.silence.revenue_hit:.2f}",
            _r(c.silence.precision()), _r(c.revenue_share(c.silence)),
        ])
    return out


def write_csv(result: SensitivityResult, path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(CSV_COLUMNS)
        w.writerows(csv_rows(result))
    return path


def _pct(x: float | None) -> str:
    return "-" if x is None else f"{x:.1%}"


def format_sensitivity(result: SensitivityResult) -> str:
    lines = [
        f"sensitivity: thresholds {', '.join(f'{t:g}' for t in result.thresholds)}; windows "
        f"{', '.join(str(w) for w in result.windows)} days; min orders {result.min_orders}; "
        f"usual gap floor {result.min_gap:g} days; "
        f"pooled over {len(result.cutoffs)} cutoffs {result.cutoffs[0]} .. {result.cutoffs[-1]} "
        f"(every window observed; data ends {result.data_end})",
        "flagged = scorable accounts at or above the threshold; silence = the same number of "
        "accounts with the longest time since their last order",
        f"{'thresh':>6}  {'window':>6}  {'flagged':>7}  {'per':>6}  {'base':>6}  "
        f"{'precision':>15}  {'recall':>15}  {'revenue captured':>17}",
        f"{'':>6}  {'':>6}  {'':>7}  {'cutoff':>6}  {'rate':>6}  "
        f"{'flagged':>7} {'silence':>7}  {'flagged':>7} {'silence':>7}  {'flagged':>8} {'silence':>8}",
    ]
    for c in result.cells:
        lines.append(
            f"{c.threshold:>6g}  {c.window_days:>6}  {c.flagged.listed:>7,}  "
            f"{c.listed_per_cutoff():>6.1f}  {_pct(c.base_rate()):>6}  "
            f"{_pct(c.flagged.precision()):>7} {_pct(c.silence.precision()):>7}  "
            f"{_pct(c.recall(c.flagged)):>7} {_pct(c.recall(c.silence)):>7}  "
            f"{_pct(c.revenue_share(c.flagged)):>8} {_pct(c.revenue_share(c.silence)):>8}")
    if result.skipped:
        lines.append(f"left out (longest window runs past the data): "
                     f"{', '.join(str(d) for d in result.skipped)}")
    return "\n".join(lines)
