"""Backtest: score accounts at past month-end cutoffs with no future data, then
look at who placed no order in the following window.

For each cutoff:

1. History. Only raw lines dated on or before the cutoff are kept, and the
   cleaning step (clean.sql) is run again on just those lines. Running it once
   on all the data would leak: a cancellation made after the cutoff would
   remove an order the analyst could see on the cutoff day, and change that
   account's last order date and usual gap.
2. Flags. The cadence step scores every account as of the cutoff. An account is
   flagged if it is scorable (at least `min_orders` order days) and its overdue
   ratio is at or above `threshold`. The ratio divides by the larger of the
   median gap and `min_gap` days.
3. Outcome. An account "returned" if it has an order day in the window from the
   day after the cutoff up to and including cutoff + `window_days`. Outcomes
   come from the data cleaned in full, so an order that was later cancelled in
   full does not count as a return.

A window that runs past the last order date in the data is marked incomplete:
some accounts counted as not returning may still order before the window ends.

Per-account rows are left in the table `backtest_accounts`.
"""

from __future__ import annotations

import calendar
import datetime as dt
from dataclasses import dataclass

import duckdb

from .cadence import DEFAULT_MIN_GAP, DEFAULT_MIN_ORDERS, score
from .clean import clean
from .workbook import DEFAULT_THRESHOLD

DEFAULT_WINDOW_DAYS = 90
FIRST_CUTOFF = dt.date(2010, 6, 30)
LAST_CUTOFF = dt.date(2011, 9, 30)


def month_ends(start: dt.date, end: dt.date) -> list[dt.date]:
    """Every month-end date from start's month to end's month, inclusive."""
    out = []
    year, month = start.year, start.month
    while (year, month) <= (end.year, end.month):
        last = dt.date(year, month, calendar.monthrange(year, month)[1])
        if start <= last <= end:
            out.append(last)
        year, month = (year + 1, 1) if month == 12 else (year, month + 1)
    return out


@dataclass(frozen=True)
class CutoffResult:
    cutoff: dt.date
    window_end: dt.date
    window_complete: bool
    accounts: int               # accounts with at least one order on or before the cutoff
    scorable: int               # of those, accounts with at least min_orders order days
    flagged: int                # scorable accounts at or above the threshold
    non_returning: int          # scorable accounts with no order in the window
    flagged_non_returning: int  # flagged accounts with no order in the window


@dataclass(frozen=True)
class BacktestResult:
    window_days: int
    threshold: float
    min_orders: int
    data_end: dt.date
    cutoffs: list[CutoffResult]
    min_gap: float = DEFAULT_MIN_GAP


def _date(d: dt.date) -> str:
    return f"DATE '{d.isoformat()}'"


def run_backtest(
    con: duckdb.DuckDBPyConnection,
    cutoffs: list[dt.date] | None = None,
    window_days: int = DEFAULT_WINDOW_DAYS,
    threshold: float = DEFAULT_THRESHOLD,
    min_orders: int = DEFAULT_MIN_ORDERS,
    min_gap: float = DEFAULT_MIN_GAP,
) -> BacktestResult:
    """Run the backtest on the raw_lines already loaded into `con`.

    raw_lines is put back as it was afterwards and clean_lines rebuilt from it;
    the cadence tables are left as of the last cutoff.
    """
    if window_days < 1:
        raise ValueError("window_days must be at least 1")
    cutoffs = sorted(cutoffs if cutoffs is not None else month_ends(FIRST_CUTOFF, LAST_CUTOFF))

    con.execute("CREATE OR REPLACE TABLE backtest_raw AS SELECT * FROM raw_lines")
    report = clean(con)
    if not report.reconciles:
        raise RuntimeError(f"cleaning does not reconcile: {report}")
    con.execute("CREATE OR REPLACE TABLE outcome_days AS "
                "SELECT DISTINCT customer_id, order_date FROM clean_lines")
    data_end = con.execute("SELECT max(order_date) FROM outcome_days").fetchone()[0]

    con.execute("""
        CREATE OR REPLACE TABLE backtest_accounts (
            cutoff DATE, customer_id VARCHAR, orders BIGINT, last_order DATE,
            median_gap_days DOUBLE, days_since_last BIGINT, overdue_ratio DOUBLE,
            revenue_12m DECIMAL(18, 2), scorable BOOLEAN, flagged BOOLEAN, returned BOOLEAN)
    """)
    results = []
    try:
        for cutoff in cutoffs:
            window_end = cutoff + dt.timedelta(days=window_days)
            # History: raw lines up to the end of the cutoff day, cleaned on their own.
            con.execute(
                "CREATE OR REPLACE TABLE raw_lines AS SELECT * FROM backtest_raw "
                f"WHERE TRY_CAST(invoice_date AS TIMESTAMP) < {_date(cutoff)} + INTERVAL 1 DAY")
            report = clean(con)
            if not report.reconciles:
                raise RuntimeError(f"cleaning as of {cutoff} does not reconcile: {report}")
            score(con, as_of=cutoff, min_orders=min_orders, min_gap=min_gap)
            con.execute(
                f"""
                INSERT INTO backtest_accounts
                SELECT {_date(cutoff)}, a.customer_id, a.orders, a.last_order,
                       a.median_gap_days, a.days_since_last, a.overdue_ratio, a.revenue_12m,
                       a.scorable,
                       a.scorable AND coalesce(a.overdue_ratio >= ?, false),
                       EXISTS (SELECT 1 FROM outcome_days o
                               WHERE o.customer_id = a.customer_id
                                 AND o.order_date > {_date(cutoff)}
                                 AND o.order_date <= {_date(window_end)})
                FROM account_cadence a
                """,
                [threshold],
            )
            counts = con.execute(
                """
                SELECT count(*),
                       count(*) FILTER (WHERE scorable),
                       count(*) FILTER (WHERE flagged),
                       count(*) FILTER (WHERE scorable AND NOT returned),
                       count(*) FILTER (WHERE flagged AND NOT returned)
                FROM backtest_accounts WHERE cutoff = ?
                """,
                [cutoff],
            ).fetchone()
            results.append(CutoffResult(cutoff, window_end, window_end <= data_end, *counts))
    finally:
        con.execute("CREATE OR REPLACE TABLE raw_lines AS SELECT * FROM backtest_raw")
        con.execute("DROP TABLE backtest_raw")
    clean(con)
    return BacktestResult(window_days, threshold, min_orders, data_end, results, min_gap)


def account_sets(con: duckdb.DuckDBPyConnection, cutoff: dt.date) -> dict[str, set[str]]:
    """Customer IDs at one cutoff of the last run: all, scorable, flagged, non_returning
    (scorable, no order in the window) and non_returning_all (any account)."""
    rows = con.execute(
        "SELECT customer_id, scorable, flagged, returned FROM backtest_accounts WHERE cutoff = ?",
        [cutoff],
    ).fetchall()
    return {
        "accounts": {c for c, *_ in rows},
        "scorable": {c for c, s, _, _ in rows if s},
        "flagged": {c for c, _, f, _ in rows if f},
        "non_returning": {c for c, s, _, r in rows if s and not r},
        "non_returning_all": {c for c, _, _, r in rows if not r},
    }


def format_result(result: BacktestResult) -> str:
    lines = [
        f"window {result.window_days} days, threshold {result.threshold}, "
        f"min orders {result.min_orders}, usual gap floor {result.min_gap:g} days, "
        f"data ends {result.data_end}",
        f"{'cutoff':<10}  {'window end':<10}  {'accounts':>8}  {'scorable':>8}  "
        f"{'flagged':>7}  {'no order':>8}  {'flagged, no order':>17}",
    ]
    for r in result.cutoffs:
        note = "" if r.window_complete else "  window runs past the data"
        lines.append(
            f"{r.cutoff}  {r.window_end}  {r.accounts:>8,}  {r.scorable:>8,}  "
            f"{r.flagged:>7,}  {r.non_returning:>8,}  {r.flagged_non_returning:>17,}{note}")
    return "\n".join(lines)


# --- Comparing the cadence rule with the flat rule at equal list length -------------

FLAT_RULE_DAYS = 90


@dataclass(frozen=True)
class RuleScore:
    """One rule's list at one cutoff (or pooled over several)."""
    listed: int                    # accounts on the list (N)
    hits: int                      # listed accounts with no order in the window
    revenue_hit: object            # trailing 12-month revenue of those hits (Decimal)

    def precision(self) -> float | None:
        return self.hits / self.listed if self.listed else None


@dataclass(frozen=True)
class CutoffComparison:
    cutoff: dt.date
    window_complete: bool
    scorable: int
    non_returning: int             # scorable accounts with no order in the window
    revenue_non_returning: object  # their trailing 12-month revenue (Decimal)
    cadence: RuleScore             # top N scorable accounts by overdue ratio
    flat: RuleScore                # scorable accounts with days since last >= flat_days
    shared: RuleScore              # accounts on both lists

    def recall(self, rule: RuleScore) -> float | None:
        return rule.hits / self.non_returning if self.non_returning else None

    def revenue_share(self, rule: RuleScore) -> float | None:
        if not self.revenue_non_returning:
            return None
        return float(rule.revenue_hit / self.revenue_non_returning)


def account_rows(con: duckdb.DuckDBPyConnection, cutoff: dt.date, min_gap: float | None = None) -> list:
    """Scorable accounts at one cutoff of the last run: (customer_id, days_since_last,
    overdue_ratio, revenue_12m, returned). With `min_gap`, the ratio is
    days since last / MAX(median gap, min_gap), as cadence.sql computes it."""
    if min_gap is None:
        ratio = "overdue_ratio"
        params = [cutoff]
    else:
        if min_gap < 0:
            raise ValueError("min_gap must be 0 or more days")
        ratio = ("CASE WHEN greatest(median_gap_days, ?) > 0 "
                 "THEN days_since_last / greatest(median_gap_days, ?) END")
        params = [float(min_gap), float(min_gap), cutoff]
    return con.execute(
        f"SELECT customer_id, days_since_last, {ratio}, revenue_12m, returned "
        "FROM backtest_accounts WHERE cutoff = ? AND scorable", params).fetchall()


def cadence_order(row) -> tuple:
    """Sort key for the cadence list: highest overdue ratio first; ties go to the
    longer silence, then the larger trailing revenue, then the lower customer ID."""
    customer_id, days, ratio, revenue, _ = row
    return (-ratio, -days, -revenue, customer_id)


def compare_rules(
    con: duckdb.DuckDBPyConnection,
    result: BacktestResult,
    flat_days: int = FLAT_RULE_DAYS,
    min_gap: float | None = None,
) -> list[CutoffComparison]:
    """Score both rules on the backtest_accounts rows left by run_backtest.

    Only scorable accounts take part, so both rules choose from the same pool. The
    flat rule lists every scorable account with at least `flat_days` days since its
    last order; that count is N. The cadence rule lists the N scorable accounts
    with the highest overdue ratio, whatever the threshold.

    With `min_gap`, the ratio is recomputed from the stored median gap and days
    since the last order with that floor instead of the run's own, so one
    backtest can be scored at several floors (the floor changes neither the
    cleaning, the days since the last order nor the outcome).
    """
    out = []
    for r in result.cutoffs:
        rows = account_rows(con, r.cutoff, min_gap)
        flat = [row for row in rows if row[1] >= flat_days]
        cadence = sorted(rows, key=cadence_order)[:len(flat)]

        def rule(listed):
            lost = [row for row in listed if not row[4]]
            return RuleScore(len(listed), len(lost), sum((row[3] for row in lost), start=0))

        flat_ids = {row[0] for row in flat}
        lost = [row for row in rows if not row[4]]
        out.append(CutoffComparison(
            r.cutoff, r.window_complete, len(rows), len(lost),
            sum((row[3] for row in lost), start=0), rule(cadence), rule(flat),
            rule([row for row in cadence if row[0] in flat_ids])))
    return out


def pool(comparisons: list[CutoffComparison]) -> CutoffComparison | None:
    """Add up counts and revenue over the cutoffs whose window is fully observed.

    The same account can appear at several cutoffs; each cutoff counts it again, as
    a team calling every month would meet it again.
    """
    done = [c for c in comparisons if c.window_complete]
    if not done:
        return None

    def total(get):
        return sum((get(c) for c in done), start=0)

    def rule(get):
        return RuleScore(total(lambda c: get(c).listed), total(lambda c: get(c).hits),
                         total(lambda c: get(c).revenue_hit))

    return CutoffComparison(
        None, True, total(lambda c: c.scorable), total(lambda c: c.non_returning),
        total(lambda c: c.revenue_non_returning),
        rule(lambda c: c.cadence), rule(lambda c: c.flat), rule(lambda c: c.shared))


def _pct(x: float | None) -> str:
    return "-" if x is None else f"{x:.1%}"


def format_comparison(comparisons: list[CutoffComparison], flat_days: int = FLAT_RULE_DAYS) -> str:
    lines = [
        f"cadence rule (top N by overdue ratio) vs flat rule ({flat_days}+ days since last "
        f"order); N = length of the flat list; scorable accounts only",
        f"{'cutoff':<10}  {'N':>5}  {'on both':>7}  {'no order':>8}  {'base':>6}  "
        f"{'precision':>15}  {'recall':>15}  {'revenue captured':>17}",
        f"{'':<10}  {'':>5}  {'lists':>7}  {'':>8}  {'rate':>6}  "
        f"{'cadence':>7} {'flat':>7}  {'cadence':>7} {'flat':>7}  {'cadence':>8} {'flat':>8}",
    ]

    def row(label, c, note=""):
        base = c.non_returning / c.scorable if c.scorable else None
        return (f"{label:<10}  {c.flat.listed:>5,}  {c.shared.listed:>7,}  {c.non_returning:>8,}  {_pct(base):>6}  "
                f"{_pct(c.cadence.precision()):>7} {_pct(c.flat.precision()):>7}  "
                f"{_pct(c.recall(c.cadence)):>7} {_pct(c.recall(c.flat)):>7}  "
                f"{_pct(c.revenue_share(c.cadence)):>8} {_pct(c.revenue_share(c.flat)):>8}{note}")

    for c in comparisons:
        lines.append(row(str(c.cutoff), c, "" if c.window_complete else "  window runs past the data"))
    pooled = pool(comparisons)
    if pooled is not None:
        lines.append(row("pooled", pooled,
                         f"  ({sum(c.window_complete for c in comparisons)} cutoffs with a full window)"))
    return "\n".join(lines)
