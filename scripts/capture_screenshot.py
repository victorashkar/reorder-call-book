"""Capture docs/call-list.png: a real rendering of the committed workbook.

LibreOffice opens the .xlsx, recalculates it and exports every sheet to HTML.
This script keeps the first rows of the Call List and the whole Checks sheet
from that export (nothing is retyped or edited) and photographs the page with
headless Chrome.

    python scripts/capture_screenshot.py --chrome "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
"""

from __future__ import annotations

import argparse
import re
import subprocess
import tempfile
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent


def sheet_tables(html: str) -> dict[str, str]:
    """Map sheet name -> its <table>...</table> from a LibreOffice HTML export."""
    out = {}
    pattern = r'<A NAME="table\d+"><h1>Sheet \d+: <em>(.*?)</em></h1></A>\s*(<table.*?</table>)'
    for m in re.finditer(pattern, html, flags=re.S):
        out[m.group(1)] = m.group(2)
    return out


def first_rows(table: str, n: int, skip: int = 0) -> str:
    """Rows skip..n of a table. The sheet's own title row is skipped: a long title in
    column A would stretch that column in HTML, which Excel does not do."""
    rows = re.findall(r"<tr.*?</tr>", table, flags=re.S)
    head = table[: table.index("<tr")]
    return head + "".join(rows[skip:n]) + "</table>"


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--workbook", default=str(REPO / "artifacts" / "reorder-call-book.xlsx"))
    ap.add_argument("--soffice", default=None)
    ap.add_argument("--chrome", required=True)
    ap.add_argument("--rows", type=int, default=24, help="Call List rows to show (title and header included)")
    ap.add_argument("--out", default=str(REPO / "docs" / "call-list.png"))
    args = ap.parse_args()

    import sys
    sys.path.insert(0, str(REPO / "src"))
    from callbook.recalc import find_soffice

    soffice = args.soffice or find_soffice()
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        subprocess.run([soffice, f"-env:UserInstallation={(tmp / 'profile').as_uri()}", "--headless",
                        "--convert-to", "html", "--outdir", str(tmp), args.workbook],
                       check=True, capture_output=True)
        html = (tmp / (Path(args.workbook).stem + ".html")).read_text(encoding="utf-8")
        style = re.search(r"<style.*?</style>", html, flags=re.S).group(0)
        tables = sheet_tables(html)
        page = (
            "<!DOCTYPE html><html><head><meta charset='utf-8'>" + style +
            "<style>body{margin:16px;background:#fff} h2{font:600 15px Calibri,Arial;margin:14px 0 6px}"
            " td{padding:1px 4px}</style></head><body>"
            "<h2>Call List (first rows), artifacts/reorder-call-book.xlsx recalculated by LibreOffice</h2>"
            + first_rows(tables["Call List"], args.rows, skip=1) +
            "<h2>Checks</h2>" + first_rows(tables["Checks"], 99, skip=1) + "</body></html>"
        )
        page_path = tmp / "page.html"
        page_path.write_text(page, encoding="utf-8")
        subprocess.run([args.chrome, "--headless=new", "--disable-gpu", "--hide-scrollbars",
                        f"--user-data-dir={tmp / 'chrome'}", "--window-size=1100,860",
                        "--force-device-scale-factor=1", f"--screenshot={Path(args.out).resolve()}",
                        page_path.as_uri()], check=True, capture_output=True)
    print(f"wrote {args.out}")


if __name__ == "__main__":
    main()
