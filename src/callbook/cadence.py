"""Cadence step: each account's usual gap between orders and how far past it they are.

overdue ratio = days since last order / MAX(median days between order days, floor).
A ratio of 2.0 means the account has gone twice its usual gap without ordering.
The floor (DEFAULT_MIN_GAP days) stops accounts that order every 2 or 3 days
from being flagged after a few quiet days; 14 was chosen from the gap-floor
backtest (see gapfloor.py and the README).
Accounts with fewer than `min_orders` order days have too few gaps to judge and
are marked not scorable rather than guessed.
"""

from __future__ import annotations

import datetime as dt

import duckdb

from .sqlrun import run_script

DEFAULT_MIN_ORDERS = 3
DEFAULT_MIN_GAP = 14
# An account is OVERDUE when its overdue ratio is at least this; the workbook's
# Assumptions sheet starts with it and the backtest scores the rule at it.
DEFAULT_THRESHOLD = 2.0


def latest_order_date(con: duckdb.DuckDBPyConnection) -> dt.date:
    return con.execute("SELECT max(order_date) FROM clean_lines").fetchone()[0]


def score(
    con: duckdb.DuckDBPyConnection,
    as_of: dt.date | None = None,
    min_orders: int = DEFAULT_MIN_ORDERS,
    min_gap: float = DEFAULT_MIN_GAP,
) -> dt.date:
    """Build order_days, account_months and account_cadence as of a date.

    Only orders on or before `as_of` are used. Defaults to the latest order date.
    The overdue ratio divides by the larger of the median gap and `min_gap` days.
    Returns the as-of date used.
    """
    if min_orders < 2:
        raise ValueError("min_orders must be at least 2 so there is one gap to measure")
    if min_gap < 0:
        raise ValueError("min_gap must be 0 or more days")
    as_of = as_of or latest_order_date(con)
    if as_of is None:
        raise ValueError("no kept order lines to score")
    run_script(con, "cadence.sql", {
        "as_of": f"DATE '{as_of.isoformat()}'",
        "min_orders": str(int(min_orders)),
        "min_gap": f"CAST({float(min_gap)!r} AS DOUBLE)",
    })
    return as_of


def mean_gap_comparison(
    con: duckdb.DuckDBPyConnection,
    threshold: float = 2.0,
    min_gap: float = DEFAULT_MIN_GAP,
) -> dict:
    """Compare the median gap the rule uses with the mean gap it does not use.

    Run after `score`. Over the scorable accounts it counts where the mean gap is
    above, below or equal to the median, and how many accounts each would flag at
    `threshold`, both with the same `min_gap` floor. Revenue is trailing 12-month.
    One long pause (a summer away, say) pulls the mean up and hides an account
    that has gone quiet against its normal rhythm; the median ignores it.
    """
    row = con.execute(
        """
        WITH gaps AS (
            SELECT customer_id,
                   date_diff('day',
                             lag(order_date) OVER (PARTITION BY customer_id ORDER BY order_date),
                             order_date) AS gap_days
            FROM order_days
        ),
        g AS (
            SELECT c.customer_id,
                   c.median_gap_days                     AS median_gap,
                   avg(gaps.gap_days)                    AS mean_gap,
                   c.days_since_last,
                   c.revenue_12m
            FROM account_cadence c JOIN gaps USING (customer_id)
            WHERE c.scorable AND gaps.gap_days IS NOT NULL
            GROUP BY ALL
        ),
        f AS (
            SELECT *,
                   days_since_last / greatest(median_gap, $min_gap) >= $threshold AS by_median,
                   days_since_last / greatest(mean_gap, $min_gap) >= $threshold   AS by_mean
            FROM g
        )
        SELECT count(*),
               count(*) FILTER (WHERE mean_gap > median_gap),
               count(*) FILTER (WHERE mean_gap < median_gap),
               count(*) FILTER (WHERE mean_gap = median_gap),
               median(mean_gap / median_gap),
               count(*) FILTER (WHERE by_median),
               count(*) FILTER (WHERE by_mean),
               count(*) FILTER (WHERE by_median AND by_mean),
               coalesce(sum(revenue_12m) FILTER (WHERE by_median), 0),
               coalesce(sum(revenue_12m) FILTER (WHERE by_mean), 0)
        FROM f
        """,
        {"min_gap": float(min_gap), "threshold": float(threshold)},
    ).fetchone()
    keys = ("scorable", "mean_above_median", "mean_below_median", "mean_equals_median",
            "median_of_mean_over_median", "flagged_by_median", "flagged_by_mean",
            "flagged_by_both", "revenue_12m_by_median", "revenue_12m_by_mean")
    return dict(zip(keys, row))
