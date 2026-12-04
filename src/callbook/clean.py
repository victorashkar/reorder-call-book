"""Cleaning step: run clean.sql and report how many lines each rule removed."""

from __future__ import annotations

from dataclasses import dataclass

import duckdb

from .sqlrun import run_script

# Order matches the CASE in clean.sql: a line is counted under the first rule it breaks.
REASONS = [
    "unparseable",
    "sheet_overlap",
    "missing_customer_id",
    "cancellation",
    "non_product_code",
    "non_positive_quantity",
    "non_positive_price",
    "duplicate_line",
]


@dataclass(frozen=True)
class CleanReport:
    raw_rows: int
    kept_rows: int
    excluded: dict[str, int]

    @property
    def reconciles(self) -> bool:
        return self.kept_rows + sum(self.excluded.values()) == self.raw_rows


def clean(con: duckdb.DuckDBPyConnection) -> CleanReport:
    """Build classified_lines and clean_lines from the raw_lines view."""
    run_script(con, "clean.sql")
    raw_rows = con.execute("SELECT count(*) FROM raw_lines").fetchone()[0]
    counts = dict(
        con.execute(
            "SELECT coalesce(exclusion_reason, 'kept'), count(*) "
            "FROM classified_lines GROUP BY 1"
        ).fetchall()
    )
    unknown = set(counts) - set(REASONS) - {"kept"}
    if unknown:
        raise ValueError(f"clean.sql produced reasons not listed in REASONS: {unknown}")
    return CleanReport(
        raw_rows=raw_rows,
        kept_rows=counts.get("kept", 0),
        excluded={r: counts.get(r, 0) for r in REASONS},
    )
