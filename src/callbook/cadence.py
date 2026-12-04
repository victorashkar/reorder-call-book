"""Cadence step: each account's usual gap between orders and how far past it they are.

overdue ratio = days since last order / median days between order days.
A ratio of 2.0 means the account has gone twice its usual gap without ordering.
Accounts with fewer than `min_orders` order days have too few gaps to judge and
are marked not scorable rather than guessed.
"""

from __future__ import annotations

import datetime as dt

import duckdb

from .sqlrun import run_script

DEFAULT_MIN_ORDERS = 3


def latest_order_date(con: duckdb.DuckDBPyConnection) -> dt.date:
    return con.execute("SELECT max(order_date) FROM clean_lines").fetchone()[0]


def score(
    con: duckdb.DuckDBPyConnection,
    as_of: dt.date | None = None,
    min_orders: int = DEFAULT_MIN_ORDERS,
) -> dt.date:
    """Build order_days, account_months and account_cadence as of a date.

    Only orders on or before `as_of` are used. Defaults to the latest order date.
    Returns the as-of date used.
    """
    if min_orders < 2:
        raise ValueError("min_orders must be at least 2 so there is one gap to measure")
    as_of = as_of or latest_order_date(con)
    run_script(con, "cadence.sql", {
        "as_of": f"DATE '{as_of.isoformat()}'",
        "min_orders": str(int(min_orders)),
    })
    return as_of
