"""The end-to-end path: raw CSV -> clean -> cadence -> workbook inputs -> .xlsx."""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass
from pathlib import Path

import duckdb

from .backtest import (DEFAULT_WINDOW_DAYS, FIRST_CUTOFF, FLAT_RULE_DAYS, LAST_CUTOFF,
                       compare_rules, month_ends, pool, run_backtest)
from .backtest_sheet import BacktestRow, BacktestSettings
from .bookinputs import Account, AccountMonth, BookInputs
from .cadence import DEFAULT_MIN_GAP, DEFAULT_MIN_ORDERS, DEFAULT_THRESHOLD, score
from .clean import CleanReport, clean
from .sensitivity import run_sensitivity
from .sqlrun import connect, load_raw_csv
from .workbook import write_book


@dataclass
class BuildResult:
    path: Path
    as_of: dt.date
    clean_report: CleanReport
    inputs: BookInputs


def gather_inputs(
    con: duckdb.DuckDBPyConnection,
    as_of: dt.date,
    report: CleanReport,
    threshold: float = DEFAULT_THRESHOLD,
    min_orders: int = DEFAULT_MIN_ORDERS,
    min_gap: float = DEFAULT_MIN_GAP,
) -> BookInputs:
    """Read the scored tables into workbook inputs. `min_gap` must be the floor the
    cadence tables were scored with: it ranks the call list and goes on Assumptions."""
    months = [
        AccountMonth(int(c), m, int(n), float(rev), country)
        for c, m, n, rev, country in con.execute(
            "SELECT customer_id, month_start, order_days, revenue, country FROM account_months "
            "ORDER BY CAST(customer_id AS BIGINT), month_start, country"
        ).fetchall()
    ]
    # Call order: accounts overdue at the starting threshold first, largest trailing
    # revenue first; then the rest, most overdue first. Excel recomputes the flags
    # if the threshold changes; the rank is the order on the day the book was built.
    accounts = [
        Account(int(c), country, int(orders), last, float(gap))
        for c, country, orders, last, gap in con.execute(
            """
            SELECT customer_id, country, orders, last_order, median_gap_days
            FROM account_cadence
            WHERE scorable
            ORDER BY overdue_ratio >= ? DESC,
                     CASE WHEN overdue_ratio >= ? THEN revenue_12m END DESC,
                     overdue_ratio DESC,
                     CAST(customer_id AS BIGINT)
            """,
            [threshold, threshold],
        ).fetchall()
    ]
    totals = con.execute(
        """
        SELECT
            (SELECT sum(revenue) FROM account_months),
            (SELECT count(*) FROM account_months),
            (SELECT count(*) FROM order_days),
            (SELECT count(*) FROM account_cadence WHERE scorable),
            (SELECT coalesce(sum(revenue_12m), 0) FROM account_cadence WHERE scorable),
            (SELECT count(*) FROM account_cadence WHERE NOT scorable),
            -- The Summary sheet's grand total, added up a second way: straight from
            -- the clean lines by country and month, not from account_months.
            (SELECT sum(revenue) FROM (
                SELECT country, date_trunc('month', order_date) AS m, sum(revenue) AS revenue
                FROM clean_lines WHERE order_date <= ? GROUP BY country, m))
        """,
        [as_of],
    ).fetchone()
    expected = {
        "revenue_total": float(totals[0]),
        "account_months": totals[1],
        "order_days": totals[2],
        "scorable_accounts": totals[3],
        "scorable_revenue_12m": float(totals[4]),
        "summary_revenue_total": float(totals[6]),
    }
    excluded = ", ".join(f"{k} {v:,}" for k, v in report.excluded.items() if v)
    notes = [
        ("Source lines", f"{report.raw_rows:,} raw lines; {report.kept_rows:,} kept; excluded: {excluded}."),
        ("Usual gap floor", f"The overdue ratio divides by the larger of the account's median gap "
                            f"and {min_gap:g} days (MinGap on Assumptions), so accounts that order "
                            "every few days are not flagged after a few quiet days."),
        ("Accounts not scored", f"{totals[5]:,} accounts with fewer than {min_orders} order days "
                                "are not on the call list (too few gaps to judge)."),
    ]
    return BookInputs(as_of=as_of, months=months, accounts=accounts, expected=expected,
                      notes=notes, threshold=threshold, min_orders=min_orders,
                      min_gap=min_gap)


def add_backtest(
    con: duckdb.DuckDBPyConnection,
    inputs: BookInputs,
    cutoffs: list[dt.date] | None = None,
    window_days: int = DEFAULT_WINDOW_DAYS,
    flat_days: int = FLAT_RULE_DAYS,
) -> None:
    """Run the backtest and the rule comparison and put both into `inputs`.

    By default the cutoffs are the month-ends from FIRST_CUTOFF to LAST_CUTOFF, none
    later than the book's as-of date. The pooled rates Python computes go into
    `inputs.expected`, where the Checks sheet compares them with its SUMPRODUCT rows.
    Leaves the cadence tables as of the last cutoff, so call it after gather_inputs.
    """
    if cutoffs is None:
        cutoffs = month_ends(FIRST_CUTOFF, min(LAST_CUTOFF, inputs.as_of))
    result = run_backtest(con, cutoffs, window_days=window_days, threshold=inputs.threshold,
                          min_orders=inputs.min_orders, min_gap=inputs.min_gap)
    comparisons = compare_rules(con, result, flat_days)
    inputs.backtest = [
        BacktestRow(c.cutoff, r.window_end, c.window_complete, c.scorable, c.non_returning,
                    float(c.revenue_non_returning), c.flat.listed, c.shared.listed,
                    c.cadence.hits, c.flat.hits, float(c.cadence.revenue_hit), float(c.flat.revenue_hit))
        for c, r in zip(comparisons, result.cutoffs)
    ]
    inputs.backtest_settings = BacktestSettings(window_days, inputs.threshold, inputs.min_orders,
                                                flat_days, result.data_end, inputs.min_gap)
    pooled = pool(comparisons)
    if pooled is not None:
        inputs.expected.update({
            "backtest_precision_cadence": pooled.cadence.precision(),
            "backtest_precision_flat": pooled.flat.precision(),
            "backtest_recall_cadence": pooled.recall(pooled.cadence),
            "backtest_recall_flat": pooled.recall(pooled.flat),
            "backtest_revenue_cadence": pooled.revenue_share(pooled.cadence),
            "backtest_revenue_flat": pooled.revenue_share(pooled.flat),
        })


def add_sensitivity(
    con: duckdb.DuckDBPyConnection,
    inputs: BookInputs,
    cutoffs: list[dt.date] | None = None,
) -> None:
    """Run the threshold x window grid and put it into `inputs` for the Sensitivity
    sheet. Same default cutoffs as add_backtest. If no cutoff has a full longest
    window (an early --as-of), the sheet is left out."""
    if cutoffs is None:
        cutoffs = month_ends(FIRST_CUTOFF, min(LAST_CUTOFF, inputs.as_of))
    if not cutoffs:
        return
    try:
        inputs.sensitivity = run_sensitivity(con, cutoffs, min_orders=inputs.min_orders,
                                             min_gap=inputs.min_gap)
    except ValueError:
        inputs.sensitivity = None


def build(
    raw_csv: Path,
    out_path: Path,
    as_of: dt.date | None = None,
    threshold: float = DEFAULT_THRESHOLD,
    min_orders: int = DEFAULT_MIN_ORDERS,
    min_gap: float = DEFAULT_MIN_GAP,
    backtest: bool = True,
    sensitivity: bool = True,
    window_days: int = DEFAULT_WINDOW_DAYS,
    flat_days: int = FLAT_RULE_DAYS,
) -> BuildResult:
    con = connect()
    load_raw_csv(con, raw_csv)
    report = clean(con)
    if not report.reconciles:
        raise RuntimeError(f"cleaning does not reconcile: {report}")
    if report.kept_rows == 0:
        # Nothing to score: say why instead of failing later on a missing as-of date.
        con.close()
        dropped = ", ".join(f"{k} {v:,}" for k, v in report.excluded.items() if v) or "none"
        raise ValueError(f"no kept order lines in {raw_csv}: {report.raw_rows:,} raw lines, "
                         f"excluded: {dropped}")
    used_as_of = score(con, as_of=as_of, min_orders=min_orders, min_gap=min_gap)
    inputs = gather_inputs(con, used_as_of, report, threshold, min_orders, min_gap)
    if backtest:
        add_backtest(con, inputs, window_days=window_days, flat_days=flat_days)
        if sensitivity:
            add_sensitivity(con, inputs)
    write_book(inputs, out_path)
    con.close()
    return BuildResult(out_path, used_as_of, report, inputs)
