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
    run_script(con, "cadence.sql", {
        "as_of": f"DATE '{as_of.isoformat()}'",
        "min_orders": str(int(min_orders)),
        "min_gap": f"CAST({float(min_gap)!r} AS DOUBLE)",
    })
    return as_of
