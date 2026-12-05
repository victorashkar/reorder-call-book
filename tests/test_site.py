"""The committed static preview (site/): made from the committed workbook, equal to a
fresh recalculation of it, linking it for download, and opening from disk (file://)
in a headless browser with no server."""

import json
import os
import platform
import re
import shutil
import subprocess
from html.parser import HTMLParser
from pathlib import Path

import pytest

from callbook.preview import export_values, sha256_file
from callbook.recalc import recalculate
from conftest import REPO

SITE = REPO / "site"
ARTIFACT = REPO / "artifacts" / "reorder-call-book.xlsx"
BUILD_RECORD = REPO / "artifacts" / "reorder-call-book.build.json"


def embedded_json(page: str) -> dict:
    m = re.search(r'<script type="application/json" id="preview-data">(.*?)</script>', page, flags=re.S)
    return json.loads(m.group(1))


def download_href(page: str) -> str:
    return re.search(r'<a class="download" id="download" href="([^"]+)"', page).group(1)


@pytest.fixture(scope="module")
def committed():
    page = (SITE / "index.html").read_text(encoding="utf-8")
    data = json.loads((SITE / "data.json").read_text(encoding="utf-8"))
    return page, data


# ---------------------------------------------------------------- committed page, no LibreOffice


def test_committed_site_was_made_from_the_committed_workbook(committed):
    _, data = committed
    assert data["workbook"] == ARTIFACT.name
    assert data["workbook_sha256"] == sha256_file(ARTIFACT)


def test_page_embeds_exactly_the_json_file(committed):
    page, data = committed
    assert embedded_json(page) == data


def test_page_links_the_workbook_by_a_relative_path_that_exists(committed):
    page, _ = committed
    href = download_href(page)
    assert href == "../artifacts/reorder-call-book.xlsx"
    assert (SITE / href).resolve() == ARTIFACT.resolve()
    assert ARTIFACT.exists()
    assert re.search(r'id="download" href="[^"]+" download>', page)


def test_page_needs_no_server_or_network(committed):
    """Everything is inline: no external script, style, font or data request."""
    page, _ = committed
    assert "http://" not in page and "https://" not in page
    assert not re.search(r"<script[^>]*\bsrc=", page)
    assert not re.search(r"<link\b", page)
    assert "fetch(" not in page and "XMLHttpRequest" not in page and "import(" not in page


def test_threshold_note_states_the_workbook_settings(committed):
    page, data = committed
    note = re.search(r'<p class="note" id="threshold-note">(.*?)</p>', page, flags=re.S).group(1)
    assert data["threshold"] == 2 and data["min_gap"] == 14 and data["as_of"] == "2011-12-09"
    assert "overdue threshold of 2 times the usual gap" in note
    assert "at least 14 days" in note and "as of 2011-12-09" in note
    assert "Assumptions sheet" in note and "does not recalculate" in note


def test_committed_values_agree_with_the_build_record_and_add_up(committed):
    """Figures worked out from the exported rows themselves, against the SQL totals the
    build recorded (artifacts/reorder-call-book.build.json)."""
    _, data = committed
    expected = json.loads(BUILD_RECORD.read_text())["expected_totals"]
    call = data["call_list"]
    rows = call["rows"]
    assert len(rows) == expected["scorable_accounts"] == 3154
    assert [r[0] for r in rows] == list(range(1, 3155))  # ranks 1..N in call order
    overdue = [r for r in rows if r[8] == "OVERDUE"]
    assert call["overdue"] == len(overdue) == 775
    assert call["revenue_at_risk"] == pytest.approx(sum(r[10] for r in overdue), abs=0.005)
    assert round(call["revenue_at_risk"], 2) == 480186.03
    assert round(sum(r[9] for r in rows), 2) == expected["scorable_revenue_12m"]
    # Rank 1 worked by hand: last order 2011-11-01, 38 days to 2011-12-09, usual gap 8
    # days below the 14-day floor, so 38 / 14 = 2.714... >= 2.
    first = rows[0]
    assert first[1:3] == [16029, "United Kingdom"] and first[4] == "2011-11-01"
    assert first[5] == 8 and first[6] == 38
    assert first[7] == pytest.approx(38 / 14) and first[8] == "OVERDUE"
    assert round(first[10], 2) == 47347.41

    by_country = data["summary"]["call_list_by_country"]
    total = by_country["rows"][-1]
    assert total[0] == "All countries"
    assert total[1:3] == [3154, 775]
    assert round(total[4], 2) == 480186.03
    revenue = data["summary"]["revenue_by_month"]
    assert revenue["header"][:2] == ["Country", "Total"] and len(revenue["header"]) == 2 + 25
    assert revenue["rows"][-1][0] == "All countries"
    assert round(revenue["rows"][-1][1], 2) == expected["summary_revenue_total"]

    pooled = data["backtest"]["rows"][-1]
    assert pooled[0] == "Pooled, full windows"
    assert len(data["backtest"]["rows"]) == 17  # 16 cutoffs and the pooled row
    assert pooled[2] == 15 and pooled[6] == 9116 and pooled[8] == 5136 and pooled[9] == 5726
    assert pooled[13] == pytest.approx(5136 / 9116) == pytest.approx(expected["backtest_precision_cadence"])
    assert pooled[14] == pytest.approx(5726 / 9116) == pytest.approx(expected["backtest_precision_flat"])

    checks = data["checks"]
    assert checks["header"] == ["Check", "Workbook", "Expected (SQL)", "Difference", "Result"]
    assert len(checks["rows"]) == 14 and all(r[4] == "PASS" for r in checks["rows"])
    assert checks["all"] == "PASS"


@pytest.mark.libreoffice
def test_committed_json_equals_a_fresh_recalculation(tmp_path, soffice, committed):
    """Recalculate the committed workbook again: the committed site must hold its values."""
    _, data = committed
    fresh = export_values(recalculate(ARTIFACT, tmp_path, soffice), ARTIFACT)

    def same(a, b):
        if isinstance(a, float) or isinstance(b, float):
            return a == pytest.approx(b, rel=1e-12, abs=1e-9)
        if isinstance(a, list):
            return len(a) == len(b) and all(same(x, y) for x, y in zip(a, b))
        if isinstance(a, dict):
            return a.keys() == b.keys() and all(same(a[k], b[k]) for k in a)
        return a == b

    assert same(fresh, data)


# ---------------------------------------------------------------- opened from disk in a browser


def find_chrome() -> str | None:
    env = os.environ.get("CHROME")
    if env and Path(env).exists():
        return env
    for name in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser"):
        if shutil.which(name):
            return shutil.which(name)
    mac = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
    return mac if platform.system() == "Darwin" and Path(mac).exists() else None


class Texts(HTMLParser):
    """Collect the text of elements by id and count table rows inside them."""

    def __init__(self):
        super().__init__()
        self.stack, self.text, self.rows = [], {}, {}

    def handle_starttag(self, tag, attrs):
        ident = dict(attrs).get("id")
        if tag in ("br", "input", "meta", "option"):
            return
        self.stack.append(ident)
        if tag == "tr":
            for i in filter(None, self.stack):
                self.rows[i] = self.rows.get(i, 0) + 1

    def handle_endtag(self, tag):
        if tag in ("br", "input", "meta", "option"):
            return
        if self.stack:
            self.stack.pop()

    def handle_data(self, data):
        for i in filter(None, self.stack):
            self.text[i] = self.text.get(i, "") + data


def test_page_renders_from_file_url_in_headless_chrome(tmp_path):
    chrome = find_chrome()
    if not chrome:
        pytest.skip("Chrome not found; set CHROME to run the browser test")
    proc = subprocess.run(
        [chrome, "--headless=new", "--disable-gpu", "--no-sandbox", f"--user-data-dir={tmp_path}",
         "--dump-dom", (SITE / "index.html").resolve().as_uri()],
        capture_output=True, text=True, timeout=120)
    assert proc.returncode == 0, proc.stderr
    dom = Texts()
    dom.feed(proc.stdout)
    assert dom.text["call-totals"] == "3,154 scored accounts; 775 OVERDUE; revenue at risk GBP 480,186.03."
    assert dom.text["call-count"] == "showing 50 of 3,154 rows, in call order"
    assert dom.rows["call-table"] == 1 + 50
    assert dom.rows["summary-call"] == 1 + 41 + 1
    assert dom.rows["summary-revenue"] == 1 + 41 + 1
    assert dom.rows["backtest-table"] == 1 + 16 + 1
    assert dom.rows["checks-table"] == 1 + 14
    assert dom.text["checks-all"] == "All checks: PASS"
    assert "FAIL" not in dom.text["checks-table"]
    assert "56.3%" in dom.text["backtest-table"] and "62.8%" in dom.text["backtest-table"]
