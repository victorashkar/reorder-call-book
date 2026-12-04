import csv
from pathlib import Path

import pytest

from callbook.fetch import CSV_HEADER
from callbook.sqlrun import connect, load_raw_csv

REPO = Path(__file__).resolve().parent.parent
EXTRACT_CSV = REPO / "data" / "extract" / "online_retail_ii_extract.csv"


def line(invoice, stock, qty, when, price, customer, country="United Kingdom",
         sheet="Year 2010-2011", row=0, desc="SYNTHETIC ITEM"):
    """One synthetic raw invoice line, in the column order `callbook fetch` writes."""
    return [invoice, stock, desc, str(qty), when, str(price), customer, country, sheet, str(row)]


@pytest.fixture
def raw_con(tmp_path):
    """Return a function that loads synthetic raw lines into a fresh DuckDB connection."""

    def load(rows):
        path = tmp_path / "raw.csv"
        with open(path, "w", newline="") as fh:
            w = csv.writer(fh)
            w.writerow(CSV_HEADER)
            for i, r in enumerate(rows, start=2):
                if r[9] == "0":
                    r = r[:9] + [str(i)]
                w.writerow(r)
        con = connect()
        load_raw_csv(con, path)
        return con

    return load


@pytest.fixture
def extract_con():
    """DuckDB connection over the committed real-data extract."""
    con = connect()
    load_raw_csv(con, EXTRACT_CSV)
    return con


@pytest.fixture(scope="session")
def soffice():
    """Path to LibreOffice. Skips if missing, unless REQUIRE_LIBREOFFICE=1 (as in CI)."""
    import os

    from callbook.recalc import find_soffice

    found = find_soffice()
    if not found:
        if os.environ.get("REQUIRE_LIBREOFFICE") == "1":
            pytest.fail("REQUIRE_LIBREOFFICE=1 but LibreOffice was not found")
        pytest.skip("LibreOffice not installed; set SOFFICE or install it to run recalculation tests")
    return found
