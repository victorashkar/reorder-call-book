"""Download the UCI Online Retail II dataset and turn it into one flat CSV.

The raw zip (about 45 MB) and the full CSV are written under data/raw/ and are
never committed. What is recorded is a manifest with the zip's SHA-256 and the
row count of each sheet, so anyone can check they started from the same file.

Source: Chen, D. (2012). Online Retail II [Dataset]. UCI Machine Learning
Repository. https://doi.org/10.24432/C5CG6D  Licence: CC BY 4.0.
"""

from __future__ import annotations

import csv
import datetime as dt
import hashlib
import io
import json
import urllib.request
import zipfile
from pathlib import Path

SOURCE_URL = "https://archive.ics.uci.edu/static/public/502/online+retail+ii.zip"
DATASET_PAGE = "https://archive.ics.uci.edu/dataset/502/online+retail+ii"
LICENCE = "CC BY 4.0"

# Column names in the source workbook, and the snake_case names used from here on.
SOURCE_HEADER = [
    "Invoice", "StockCode", "Description", "Quantity",
    "InvoiceDate", "Price", "Customer ID", "Country",
]
CSV_HEADER = [
    "invoice", "stock_code", "description", "quantity",
    "invoice_date", "price", "customer_id", "country",
    "source_sheet", "source_row",
]


def sha256_of(path: Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def download(dest: Path, url: str = SOURCE_URL) -> Path:
    """Download the zip to dest unless it is already there."""
    dest.parent.mkdir(parents=True, exist_ok=True)
    if not dest.exists():
        tmp = dest.with_suffix(".part")
        with urllib.request.urlopen(url, timeout=120) as resp, open(tmp, "wb") as out:
            while chunk := resp.read(1 << 20):
                out.write(chunk)
        tmp.rename(dest)
    return dest


def _format_cell(name: str, value) -> str:
    if value is None:
        return ""
    if name == "InvoiceDate":
        if isinstance(value, dt.datetime):
            return value.strftime("%Y-%m-%d %H:%M:%S")
        return str(value)
    if name == "Customer ID":
        # Stored as a float in the workbook (e.g. 13085.0); IDs are whole numbers.
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value)
    return str(value)


def workbook_to_csv(zip_path: Path, out_csv: Path) -> dict:
    """Stream every sheet of the workbook inside the zip into one CSV.

    Returns per-sheet row counts (data rows, header excluded).
    """
    from openpyxl import load_workbook

    with zipfile.ZipFile(zip_path) as zf:
        xlsx_names = [n for n in zf.namelist() if n.lower().endswith(".xlsx")]
        if len(xlsx_names) != 1:
            raise ValueError(f"expected one .xlsx in {zip_path}, found {xlsx_names}")
        data = zf.read(xlsx_names[0])

    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    counts: dict[str, int] = {}
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    with open(out_csv, "w", newline="", encoding="utf-8") as fh:
        writer = csv.writer(fh)
        writer.writerow(CSV_HEADER)
        for ws in wb.worksheets:
            rows = ws.iter_rows(values_only=True)
            header = [str(h).strip() if h is not None else "" for h in next(rows)]
            if header[: len(SOURCE_HEADER)] != SOURCE_HEADER:
                raise ValueError(f"unexpected header in sheet {ws.title!r}: {header}")
            n = 0
            for excel_row, row in enumerate(rows, start=2):
                if all(v is None for v in row):
                    continue
                cells = [_format_cell(name, v) for name, v in zip(SOURCE_HEADER, row)]
                writer.writerow(cells + [ws.title, excel_row])
                n += 1
            counts[ws.title] = n
    wb.close()
    return counts


def fetch(raw_dir: Path) -> dict:
    """Download, convert and write data/raw/manifest.json. Returns the manifest."""
    zip_path = download(raw_dir / "online_retail_ii.zip")
    csv_path = raw_dir / "online_retail_ii.csv"
    counts = workbook_to_csv(zip_path, csv_path)
    manifest = {
        "source_url": SOURCE_URL,
        "dataset_page": DATASET_PAGE,
        "licence": LICENCE,
        "retrieved_utc": dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "zip_sha256": sha256_of(zip_path),
        "zip_bytes": zip_path.stat().st_size,
        "rows_per_sheet": counts,
        "rows_total": sum(counts.values()),
        "csv": csv_path.name,
    }
    (raw_dir / "manifest.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return manifest
