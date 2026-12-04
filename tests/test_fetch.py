"""Offline tests for the fetch step, using a tiny synthetic workbook (not real data)."""

import csv
import datetime as dt
import zipfile

from openpyxl import Workbook

from callbook.fetch import CSV_HEADER, SOURCE_HEADER, sha256_of, workbook_to_csv


def _synthetic_zip(tmp_path):
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "Year A"
    ws1.append(SOURCE_HEADER)
    ws1.append(["100", "85123A", "SYNTHETIC MUG", 6, dt.datetime(2010, 1, 4, 9, 30), 2.55, 12345.0, "United Kingdom"])
    ws1.append([None] * 8)  # blank row is skipped
    ws1.append(["C101", "85123A", "SYNTHETIC MUG", -1, dt.datetime(2010, 1, 5, 9, 0), 2.55, None, "France"])
    ws2 = wb.create_sheet("Year B")
    ws2.append(SOURCE_HEADER)
    ws2.append(["200", "POST", "POSTAGE", 1, dt.datetime(2011, 2, 1, 12, 0), 18.0, 67890.0, "Germany"])
    xlsx = tmp_path / "synthetic.xlsx"
    wb.save(xlsx)
    zpath = tmp_path / "synthetic.zip"
    with zipfile.ZipFile(zpath, "w") as zf:
        zf.write(xlsx, "synthetic.xlsx")
    return zpath


def test_workbook_to_csv_flattens_all_sheets(tmp_path):
    out = tmp_path / "out.csv"
    counts = workbook_to_csv(_synthetic_zip(tmp_path), out)
    assert counts == {"Year A": 2, "Year B": 1}

    with open(out, newline="") as fh:
        rows = list(csv.reader(fh))
    assert rows[0] == CSV_HEADER
    # Customer IDs lose the float ".0"; dates are ISO; source row is the Excel row number.
    assert rows[1] == ["100", "85123A", "SYNTHETIC MUG", "6", "2010-01-04 09:30:00",
                       "2.55", "12345", "United Kingdom", "Year A", "2"]
    # Missing customer stays empty; the blank row 3 is skipped, so this is Excel row 4.
    assert rows[2][6] == "" and rows[2][9] == "4"
    assert rows[3][8] == "Year B"


def test_sha256_of_known_bytes(tmp_path):
    p = tmp_path / "abc.txt"
    p.write_bytes(b"abc")
    assert sha256_of(p) == "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"
