"""Cleaning step: run clean.sql and report how many lines each rule removed."""

from __future__ import annotations

from dataclasses import dataclass

import duckdb

from .sqlrun import run_script

# Order matches clean.sql: the per-line rules in the order of its CASE (a line is
# counted under the first rule it breaks), then the three outcomes of netting
# cancellations against the kept lines they reverse.
REASONS = [
    "unparseable",
    "sheet_overlap",
    "missing_customer_id",
    "non_product_code",
    "non_positive_quantity",
    "non_positive_price",
    "duplicate_line",
    "cancellation_matched",
    "cancellation_unmatched",
    "cancelled_in_full",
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
