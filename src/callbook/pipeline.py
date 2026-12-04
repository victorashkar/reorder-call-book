"""The end-to-end path: raw CSV -> clean -> cadence -> workbook inputs -> .xlsx."""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass
from pathlib import Path

import duckdb

from .cadence import DEFAULT_MIN_ORDERS, score
from .clean import CleanReport, clean
from .sqlrun import connect, load_raw_csv
from .workbook import DEFAULT_THRESHOLD, Account, AccountMonth, BookInputs, write_book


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
) -> BookInputs:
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
        ("Accounts not scored", f"{totals[5]:,} accounts with fewer than {min_orders} order days "
                                "are not on the call list (too few gaps to judge)."),
    ]
    return BookInputs(as_of=as_of, months=months, accounts=accounts, expected=expected,
                      notes=notes, threshold=threshold, min_orders=min_orders)


def build(
    raw_csv: Path,
    out_path: Path,
    as_of: dt.date | None = None,
    threshold: float = DEFAULT_THRESHOLD,
    min_orders: int = DEFAULT_MIN_ORDERS,
) -> BuildResult:
    con = connect()
    load_raw_csv(con, raw_csv)
    report = clean(con)
    if not report.reconciles:
        raise RuntimeError(f"cleaning does not reconcile: {report}")
    used_as_of = score(con, as_of=as_of, min_orders=min_orders)
    inputs = gather_inputs(con, used_as_of, report, threshold, min_orders)
    write_book(inputs, out_path)
    con.close()
    return BuildResult(out_path, used_as_of, report, inputs)
