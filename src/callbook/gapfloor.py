"""Gap-floor sweep: the backtest scored at several floors on the usual gap.

An account that orders every 3 days has a usual gap of 3, so 6 quiet days give
it a ratio of 2.0 and a flag. The floor makes the ratio
days since last order / MAX(usual gap, floor). This module measures what each
floor does, so the default is chosen from data rather than guessed.

The floor changes neither the cleaning, the days since the last order, the
median gap nor the outcome, only the ratio. So the backtest runs once and every
floor is scored from the same per-account rows (`backtest.account_rows`
recomputes the ratio with the floor, the same arithmetic as cadence.sql).

For each floor, pooled over the cutoffs whose window is fully observed:

- the comparison with the flat rule at equal list length (as in
  `backtest.compare_rules`): precision and revenue captured of the top N
  accounts by ratio, N being the flat rule's list length, which no floor
  changes;
- the flagged list at the threshold: how many accounts it holds and how many
  of them placed no order in the window;
- how many scorable account-cutoffs have a median gap below the floor (the
  accounts the floor touches).
"""

from __future__ import annotations

import csv
import datetime as dt
from dataclasses import dataclass
from decimal import Decimal
from pathlib import Path

import duckdb

from .backtest import (DEFAULT_WINDOW_DAYS, FLAT_RULE_DAYS, CutoffComparison, RuleScore,
                       account_rows, compare_rules, pool, run_backtest)
from .cadence import DEFAULT_MIN_ORDERS
from .workbook import DEFAULT_THRESHOLD

FLOORS = (0, 3, 7, 10, 14, 21, 28)


@dataclass(frozen=True)
class FloorRow:
    min_gap: float
    cutoffs: int                  # full-window cutoffs pooled
    below_floor: int              # scorable account-cutoffs whose median gap is below the floor
    pooled: CutoffComparison      # cadence (top N by ratio) and flat lists, pooled
    flagged: RuleScore            # accounts at or above the threshold, pooled


@dataclass(frozen=True)
class FloorSweep:
    window_days: int
    threshold: float
    min_orders: int
    flat_days: int
    data_end: dt.date
    cutoffs: list[dt.date]        # full-window cutoffs pooled in every row
    rows: list[FloorRow]

    def row(self, min_gap: float) -> FloorRow:
        for r in self.rows:
            if r.min_gap == min_gap:
                return r
        raise KeyError(min_gap)


def run_floor_sweep(
    con: duckdb.DuckDBPyConnection,
    cutoffs: list[dt.date] | None = None,
    floors: tuple[float, ...] = FLOORS,
    window_days: int = DEFAULT_WINDOW_DAYS,
    threshold: float = DEFAULT_THRESHOLD,
    flat_days: int = FLAT_RULE_DAYS,
    min_orders: int = DEFAULT_MIN_ORDERS,
) -> FloorSweep:
    """Run the backtest once over the raw_lines in `con` and score it at each floor."""
    floors = tuple(sorted(set(float(f) for f in floors)))
    if not floors:
        raise ValueError("need at least one floor")
    if floors[0] < 0:
        raise ValueError("floors must be 0 or more days")
    result = run_backtest(con, cutoffs, window_days=window_days, threshold=threshold,
                          min_orders=min_orders, min_gap=0)
    full = [r.cutoff for r in result.cutoffs if r.window_complete]
    if not full:
        raise ValueError(f"no cutoff has a full {window_days}-day window before the data ends "
                         f"on {result.data_end}")
    rows = []
    for floor in floors:
        pooled = pool(compare_rules(con, result, flat_days, min_gap=floor))
        flagged = RuleScore(0, 0, Decimal(0))
        for cutoff in full:
            listed = [r for r in account_rows(con, cutoff, floor) if r[2] is not None and r[2] >= threshold]
            lost = [r for r in listed if not r[4]]
            flagged = RuleScore(flagged.listed + len(listed), flagged.hits + len(lost),
                                flagged.revenue_hit + sum((r[3] for r in lost), start=Decimal(0)))
        (below,) = con.execute(
            "SELECT count(*) FROM backtest_accounts WHERE scorable AND median_gap_days < ? "
            f"AND cutoff IN ({', '.join('?' for _ in full)})", [floor, *full]).fetchone()
        rows.append(FloorRow(floor, len(full), below, pooled, flagged))
    return FloorSweep(window_days, threshold, min_orders, flat_days, result.data_end, full, rows)


CSV_COLUMNS = [
    "min_gap_days", "window_days", "threshold", "flat_days", "cutoffs_pooled",
    "first_cutoff", "last_cutoff", "scorable", "below_floor", "no_order", "revenue_no_order",
    "list_length", "cadence_no_order", "flat_no_order", "precision_cadence", "precision_flat",
    "cadence_revenue_no_order", "flat_revenue_no_order",
    "revenue_captured_cadence", "revenue_captured_flat",
    "flagged", "flagged_no_order", "precision_flagged",
]


def _r(x: float | None) -> str:
    return "" if x is None else f"{x:.6f}"


def csv_rows(sweep: FloorSweep) -> list[list[str]]:
    out = []
    for r in sweep.rows:
        p = r.pooled
        out.append([
            f"{r.min_gap:g}", str(sweep.window_days), f"{sweep.threshold:g}", str(sweep.flat_days),
            str(r.cutoffs), sweep.cutoffs[0].isoformat(), sweep.cutoffs[-1].isoformat(),
            str(p.scorable), str(r.below_floor), str(p.non_returning), f"{p.revenue_non_returning:.2f}",
            str(p.flat.listed), str(p.cadence.hits), str(p.flat.hits),
            _r(p.cadence.precision()), _r(p.flat.precision()),
            f"{p.cadence.revenue_hit:.2f}", f"{p.flat.revenue_hit:.2f}",
            _r(p.revenue_share(p.cadence)), _r(p.revenue_share(p.flat)),
            str(r.flagged.listed), str(r.flagged.hits), _r(r.flagged.precision()),
        ])
    return out


def write_csv(sweep: FloorSweep, path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(CSV_COLUMNS)
        w.writerows(csv_rows(sweep))
    return path


def _pct(x: float | None) -> str:
    return "-" if x is None else f"{x:.1%}"


def format_sweep(sweep: FloorSweep) -> str:
    lines = [
        f"usual gap floor sweep: window {sweep.window_days} days, threshold {sweep.threshold:g}, "
        f"flat rule {sweep.flat_days}+ days, min orders {sweep.min_orders}; pooled over "
        f"{len(sweep.cutoffs)} cutoffs {sweep.cutoffs[0]} .. {sweep.cutoffs[-1]} (data ends {sweep.data_end})",
        "cadence = top N by days since last / MAX(median gap, floor); N = flat list length, "
        "which no floor changes",
        f"{'floor':>5}  {'below':>6}  {'N':>6}  {'precision':>15}  {'revenue captured':>17}  "
        f"{'flagged at threshold':>20}",
        f"{'days':>5}  {'floor':>6}  {'':>6}  {'cadence':>7} {'flat':>7}  {'cadence':>8} {'flat':>8}  "
        f"{'count':>7} {'precision':>12}",
    ]
    for r in sweep.rows:
        p = r.pooled
        lines.append(
            f"{r.min_gap:>5g}  {r.below_floor:>6,}  {p.flat.listed:>6,}  "
            f"{_pct(p.cadence.precision()):>7} {_pct(p.flat.precision()):>7}  "
            f"{_pct(p.revenue_share(p.cadence)):>8} {_pct(p.revenue_share(p.flat)):>8}  "
            f"{r.flagged.listed:>7,} {_pct(r.flagged.precision()):>12}")
    return "\n".join(lines)
