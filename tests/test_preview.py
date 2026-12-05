"""preview.py: the exported JSON must equal the recalculated workbook (cell for cell and
against SQL), and the written page must embed that JSON and link its own workbook."""

import json
import re

import pytest
from openpyxl import load_workbook

from callbook.cadence import score
from callbook.clean import clean
from callbook.pipeline import build
from callbook.preview import _embed, render_html, write_site
from callbook.recalc import recalculate
from callbook.sqlrun import connect, load_raw_csv
from conftest import EXTRACT_CSV


def embedded_json(page: str) -> dict:
    m = re.search(r'<script type="application/json" id="preview-data">(.*?)</script>', page, flags=re.S)
    return json.loads(m.group(1))


def download_href(page: str) -> str:
    return re.search(r'<a class="download" id="download" href="([^"]+)"', page).group(1)


def test_embedded_json_cannot_close_its_script_element():
    text = _embed({"label": "</script><script>alert(1)</script>"})
    assert "</" not in text
    assert json.loads(text) == {"label": "</script><script>alert(1)</script>"}


def test_render_html_escapes_the_link():
    data = {"threshold": 2.5, "min_gap": 0, "as_of": "2011-06-30", "workbook": "a&b.xlsx"}
    page = render_html(data, '../x"y.xlsx')
    assert 'href="../x&quot;y.xlsx"' in page
    assert "Download the workbook (a&amp;b.xlsx)" in page
    assert "threshold of 2.5 times the usual gap" in page


# ---------------------------------------------------------------- recalculated in LibreOffice


@pytest.fixture(scope="module")
def extract_site(tmp_path_factory, soffice):
    tmp = tmp_path_factory.mktemp("preview")
    book = build(EXTRACT_CSV, tmp / "artifacts" / "book.xlsx").path
    recalculated = recalculate(book, tmp / "recalc", soffice)
    data = write_site(recalculated, book, tmp / "site")
    return tmp, book, load_workbook(recalculated, data_only=True), data


def sheet_rows(ws, first_row, ncols, key_col=1):
    """Read rows straight from the recalculated sheet, independently of preview.py."""
    out = []
    for row in ws.iter_rows(min_row=first_row, max_col=ncols, values_only=True):
        if row[key_col - 1] in (None, ""):
            break
        out.append([v.date().isoformat() if hasattr(v, "date") else v for v in row])
    return out


@pytest.mark.libreoffice
def test_json_equals_the_recalculated_call_list_and_checks(extract_site):
    _, _, wb, data = extract_site
    assert data["call_list"]["rows"] == sheet_rows(wb["Call List"], 5, 12, key_col=2)
    assert data["call_list"]["overdue"] == wb["Call List"]["C2"].value
    assert data["call_list"]["revenue_at_risk"] == wb["Call List"]["F2"].value
    assert data["checks"]["rows"] == sheet_rows(wb["Checks"], 4, 5)
    assert data["checks"]["all"] == "PASS"
    assert data["threshold"] == wb["Assumptions"]["B4"].value == 2.0


@pytest.mark.libreoffice
def test_json_equals_the_recalculated_summary_and_backtest(extract_site):
    _, _, wb, data = extract_site
    ws = wb["Summary"]
    revenue = sheet_rows(ws, 6, ws.max_column)
    n_months = len(data["summary"]["revenue_by_month"]["header"]) - 2
    assert data["summary"]["revenue_by_month"]["rows"] == [r[:2 + n_months] for r in revenue]
    head = 6 + len(revenue) + 2
    assert ws.cell(row=head, column=1).value == "Country"
    assert data["summary"]["call_list_by_country"]["rows"] == sheet_rows(ws, head + 1, 5)
    bt = sheet_rows(wb["Backtest"], 6, 19)
    assert data["backtest"]["rows"] == bt[:len(data["backtest"]["rows"])]
    assert data["backtest"]["rows"][-1][0] == "Pooled, full windows"


@pytest.mark.libreoffice
def test_json_call_list_matches_sql(extract_site):
    """The exported call list against the SQL scores on the same extract."""
    _, _, _, data = extract_site
    con = connect()
    load_raw_csv(con, EXTRACT_CSV)
    clean(con)
    score(con)
    sql = {int(c): (d, float(r), float(m)) for c, d, r, m in con.execute(
        "SELECT customer_id, days_since_last, overdue_ratio, revenue_12m "
        "FROM account_cadence WHERE scorable").fetchall()}
    rows = data["call_list"]["rows"]
    assert {r[1] for r in rows} == set(sql)
    for r in rows:
        days, ratio, rev = sql[r[1]]
        assert r[6] == days
        assert r[7] == pytest.approx(ratio)
        assert r[9] == pytest.approx(rev, abs=0.005)
        assert (r[8] == "OVERDUE") == (ratio >= 2.0)


@pytest.mark.libreoffice
def test_written_page_links_its_own_workbook(extract_site):
    tmp, book, _, data = extract_site
    page = (tmp / "site" / "index.html").read_text(encoding="utf-8")
    assert download_href(page) == "../artifacts/book.xlsx"
    assert (tmp / "site" / download_href(page)).resolve() == book.resolve()
    assert embedded_json(page) == data
    assert json.loads((tmp / "site" / "data.json").read_text()) == data


@pytest.mark.libreoffice
def test_cli_preview_from_a_recalculated_copy(extract_site, capsys):
    from callbook.cli import main

    tmp, book, _, data = extract_site
    out = tmp / "cli-site"
    assert main(["preview", str(book), "--site", str(out),
                 "--recalculated", str(tmp / "recalc" / "book.xlsx")]) == 0
    assert json.loads((out / "data.json").read_text()) == data
    printed = capsys.readouterr().out
    assert f"{len(data['call_list']['rows']):,} rows, {data['call_list']['overdue']:,} overdue" in printed
    assert "checks        PASS" in printed
