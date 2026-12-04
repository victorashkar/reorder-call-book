"""Small helpers to open DuckDB and run the packaged .sql files."""

from __future__ import annotations

from importlib import resources
from pathlib import Path

import duckdb


def connect() -> duckdb.DuckDBPyConnection:
    return duckdb.connect(database=":memory:")


def read_sql(name: str) -> str:
    return resources.files("callbook").joinpath("sql", name).read_text(encoding="utf-8")


def run_script(con: duckdb.DuckDBPyConnection, name: str, params: dict | None = None) -> None:
    """Run a packaged SQL script. `params` replace {placeholders} with SQL literals."""
    sql = read_sql(name)
    for key, value in (params or {}).items():
        sql = sql.replace("{" + key + "}", value)
    con.execute(sql)


def load_raw_csv(con: duckdb.DuckDBPyConnection, csv_path: Path) -> None:
    """Load a fetched (or extract) CSV into the table raw_lines, every column as text."""
    from .fetch import CSV_HEADER

    path = str(csv_path).replace("'", "''")
    # Name every column as text explicitly: type sniffing must never reject a bad value,
    # because bad values are what the cleaning step is there to count. It is a table,
    # not a view, so DuckDB cannot push the TRY_CASTs in clean.sql into the CSV reader,
    # where they would fail instead of returning NULL.
    columns = ", ".join(f"'{c}': 'VARCHAR'" for c in CSV_HEADER)
    con.execute(
        f"CREATE OR REPLACE TABLE raw_lines AS "
        f"SELECT * FROM read_csv('{path}', header = true, columns = {{{columns}}})"
    )
