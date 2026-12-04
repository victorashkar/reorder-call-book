"""Cut a small, deterministic extract of the real data for offline tests and CI.

The extract keeps every line (orders, cancellations, returns, postage, both
sheets) for a sample of customers chosen by an MD5 hash of the customer ID, plus
a hash-chosen sample of invoices that have no customer ID. Choosing by hash, not
by size or revenue, keeps the sample unbiased and identical on every machine.
The extract is real data (CC BY 4.0) and is committed; the full file is not.
"""

from __future__ import annotations

from pathlib import Path

import duckdb

# Roughly 1 in 40 customers and 1 in 200 anonymous invoices.
CUSTOMER_MODULUS = 40
ANON_INVOICE_MODULUS = 200


def _bucket(expr: str, modulus: int) -> str:
    # First 8 hex digits of the MD5 as an integer, modulo the bucket count.
    return f"(('0x' || left(md5({expr}), 8))::BIGINT % {modulus})"


def extract_sql(source_csv: str) -> str:
    return f"""
        SELECT *
        FROM read_csv('{source_csv}', all_varchar = true, header = true)
        WHERE (customer_id IS NOT NULL AND {_bucket('customer_id', CUSTOMER_MODULUS)} = 0)
           OR (customer_id IS NULL AND {_bucket('invoice', ANON_INVOICE_MODULUS)} = 0)
        ORDER BY source_sheet, CAST(source_row AS INTEGER)
    """


def make_extract(source_csv: Path, out_csv: Path) -> dict:
    """Write the extract and return its row and customer counts."""
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    con = duckdb.connect()
    con.execute(
        f"COPY ({extract_sql(str(source_csv))}) TO '{out_csv}' (HEADER, DELIMITER ',')"
    )
    rows, customers = con.execute(
        f"SELECT count(*), count(DISTINCT customer_id) "
        f"FROM read_csv('{out_csv}', all_varchar = true, header = true)"
    ).fetchone()
    con.close()
    return {"rows": rows, "customers": customers}
