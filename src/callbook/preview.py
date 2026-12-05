"""A static preview of the call book for people without Excel.

The values come from a copy of the workbook that LibreOffice has recalculated,
so the page shows what the formulas give, not what Python wrote. Four sheets
are exported cell for cell: Call List, Summary, Backtest and Checks. They go to
`site/data.json`, and the same JSON is embedded in `site/index.html`, where
plain JavaScript draws the tables. Embedding it means the page opens straight
from disk (file://): browsers refuse `fetch()` of a local file, but they run an
inline script. The page links to the workbook for download by a relative path.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import html
import json
import os
import tempfile
from pathlib import Path

from openpyxl import load_workbook

from .call_list_sheet import CALL_FIRST_ROW
from .summary_sheet import SUMMARY_HEADER_ROW

CALL_HEADER_ROW = CALL_FIRST_ROW - 1
CALL_COLS = 12  # A:L
CHECKS_HEADER_ROW = 3
CHECKS_COLS = 5  # A:E
BACKTEST_HEADER_ROW = 5
BACKTEST_COLS = 19  # A:S, twelve counts and seven rates
SUMMARY_CALL_COLS = 5  # Country, accounts, overdue, revenue 12 months, revenue at risk


def _value(v):
    """A cell value as JSON: dates as YYYY-MM-DD, everything else unchanged."""
    if isinstance(v, dt.datetime):
        return v.date().isoformat() if v.time() == dt.time(0) else v.isoformat()
    if isinstance(v, dt.date):
        return v.isoformat()
    return v


def _row(ws, r: int, ncols: int, first_col: int = 1) -> list:
    return [_value(ws.cell(row=r, column=c).value) for c in range(first_col, first_col + ncols)]


def _rows_until_blank(ws, first_row: int, ncols: int, key_col: int = 1) -> list[list]:
    """Rows from first_row down to the first one whose key column is empty."""
    out, r = [], first_row
    while ws.cell(row=r, column=key_col).value not in (None, ""):
        out.append(_row(ws, r, ncols))
        r += 1
    return out


def _named_cell(wb, name: str):
    """Value of a single-cell defined name such as OverdueThreshold."""
    (sheet, ref), = wb.defined_names[name].destinations
    return _value(wb[sheet][ref.replace("$", "")].value)


def _call_list(wb) -> dict:
    ws = wb["Call List"]
    return {
        "header": _row(ws, CALL_HEADER_ROW, CALL_COLS),
        "rows": _rows_until_blank(ws, CALL_FIRST_ROW, CALL_COLS, key_col=2),
        "overdue": ws["C2"].value,
        "revenue_at_risk": ws["F2"].value,
    }


def _summary(wb) -> dict:
    ws = wb["Summary"]
    top = SUMMARY_HEADER_ROW
    ncols = 2
    while ws.cell(row=top, column=ncols + 1).value is not None:
        ncols += 1
    revenue = _rows_until_blank(ws, top + 1, ncols)
    # The last row read is "All countries"; the call list block starts three rows below it.
    head = top + len(revenue) + 3
    return {
        "revenue_by_month": {"header": _row(ws, top, ncols), "rows": revenue},
        "call_list_by_country": {"header": _row(ws, head, SUMMARY_CALL_COLS),
                                 "rows": _rows_until_blank(ws, head + 1, SUMMARY_CALL_COLS)},
    }


def _backtest(wb) -> dict | None:
    if "Backtest" not in wb.sheetnames:
        return None
    ws = wb["Backtest"]
    # Per-cutoff rows, then the pooled row; the note under the pooled row is left out.
    rows = _rows_until_blank(ws, BACKTEST_HEADER_ROW + 1, BACKTEST_COLS)
    pooled = next(i for i, r in enumerate(rows) if str(r[0]).startswith("Pooled"))
    return {"notes": [ws["A2"].value, ws["A3"].value, ws.cell(row=BACKTEST_HEADER_ROW + 2 + pooled,
                                                              column=1).value],
            "header": _row(ws, BACKTEST_HEADER_ROW, BACKTEST_COLS),
            "rows": rows[:pooled + 1]}


def _checks(wb) -> dict:
    ws = wb["Checks"]
    rows = _rows_until_blank(ws, CHECKS_HEADER_ROW + 1, CHECKS_COLS)
    return {"header": _row(ws, CHECKS_HEADER_ROW, CHECKS_COLS), "rows": rows,
            "all": _named_cell(wb, "ChecksAll")}


def sha256_file(path: Path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def export_values(recalculated: Path, workbook: Path) -> dict:
    """Read the recalculated copy and return the preview data.

    `workbook` is the file the copy was made from (the one offered for
    download); its name and SHA-256 are recorded so the page can be traced to it.
    """
    wb = load_workbook(recalculated, data_only=True)
    return {
        "workbook": Path(workbook).name,
        "workbook_sha256": sha256_file(workbook),
        "as_of": _named_cell(wb, "AsOfDate"),
        "threshold": _named_cell(wb, "OverdueThreshold"),
        "min_gap": _named_cell(wb, "MinGap"),
        "min_orders": _named_cell(wb, "MinOrders"),
        "call_list": _call_list(wb),
        "summary": _summary(wb),
        "backtest": _backtest(wb),
        "checks": _checks(wb),
    }


def _embed(data: dict) -> str:
    """JSON safe inside a <script> element: no '</' can close it early."""
    return json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")


def render_html(data: dict, download_href: str) -> str:
    threshold = data["threshold"]
    note = (
        f"Flags on this page are at the workbook's overdue threshold of {threshold:g} times the "
        f"usual gap (usual gap at least {data['min_gap']:g} days), as of {data['as_of']}. "
        "This page is a snapshot of the recalculated workbook and does not recalculate: in the "
        "workbook the threshold is a yellow cell on the Assumptions sheet, and changing it there "
        "moves the flags and totals."
    )
    return (PAGE
            .replace("__HREF__", html.escape(download_href, quote=True))
            .replace("__WORKBOOK__", html.escape(data["workbook"]))
            .replace("__NOTE__", html.escape(note))
            .replace("__DATA__", _embed(data)))


def write_site(recalculated: Path, workbook: Path, site_dir: Path) -> dict:
    """Write site_dir/data.json and site_dir/index.html; return the exported data."""
    site_dir.mkdir(parents=True, exist_ok=True)
    data = export_values(recalculated, workbook)
    (site_dir / "data.json").write_text(json.dumps(data, ensure_ascii=False, separators=(",", ":")) + "\n",
                                        encoding="utf-8")
    href = Path(os.path.relpath(Path(workbook).resolve(), site_dir.resolve())).as_posix()
    (site_dir / "index.html").write_text(render_html(data, href), encoding="utf-8")
    return data


def build_preview(workbook: Path, site_dir: Path, recalculated: Path | None = None,
                  soffice: str | None = None) -> dict:
    """Recalculate `workbook` with LibreOffice (unless a recalculated copy is given) and write the site."""
    if recalculated is not None:
        return write_site(recalculated, workbook, site_dir)
    from .recalc import recalculate

    with tempfile.TemporaryDirectory() as tmp:
        return write_site(recalculate(workbook, Path(tmp), soffice), workbook, site_dir)


PAGE = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>reorder-call-book: preview of the call book</title>
<style>
body { font: 14px/1.4 Calibri, Arial, sans-serif; margin: 16px 24px; color: #222; max-width: 1400px; }
h1 { font-size: 20px; margin: 0 0 6px; }
h2 { font-size: 17px; margin: 26px 0 6px; }
h3 { font-size: 15px; margin: 16px 0 6px; }
p { margin: 6px 0; max-width: 900px; }
.download { display: inline-block; margin: 8px 0; padding: 6px 12px; background: #305496; color: #fff;
            text-decoration: none; border-radius: 3px; }
.note { background: #fff2cc; border: 1px solid #e0c97a; padding: 6px 10px; }
.wrap { overflow-x: auto; }
table { border-collapse: collapse; margin: 4px 0 10px; }
th { background: #305496; color: #fff; font-weight: 600; padding: 3px 6px; vertical-align: bottom; }
td { border: 1px solid #d0d0d0; padding: 2px 6px; white-space: nowrap; }
td.n { text-align: right; font-variant-numeric: tabular-nums; }
tr.overdue td { background: #fce4d6; }
tr.total td { font-weight: 700; }
td.fail { color: #c00000; font-weight: 700; }
td.pass { color: #006100; }
nav a { margin-right: 12px; }
</style>
</head>
<body>
<h1>Call book preview</h1>
<p>Accounts that have gone quiet for longer than their own usual gap between orders, ranked by
revenue at risk. Data: UCI Online Retail II (one UK online retailer, 2009 to 2011, CC BY 4.0).
Account owners are synthetic, not in the source data.</p>
<p><a class="download" id="download" href="__HREF__" download>Download the workbook (__WORKBOOK__)</a></p>
<p class="note" id="threshold-note">__NOTE__</p>
<p id="source"></p>
<nav><a href="#call-list">Call List</a><a href="#summary">Summary</a><a href="#backtest">Backtest</a><a href="#checks">Checks</a></nav>
<noscript><p>The tables need JavaScript. The workbook download above works without it.</p></noscript>

<h2 id="call-list">Call List</h2>
<p id="call-totals"></p>
<p><label><input type="checkbox" id="overdue-only"> Overdue accounts only</label>
   <label style="margin-left:16px">Rows shown <select id="row-limit">
   <option value="50">50</option><option value="200">200</option><option value="0">all</option></select></label>
   <span id="call-count" style="margin-left:16px"></span></p>
<div class="wrap" id="call-table"></div>

<h2 id="summary">Summary</h2>
<h3>Call list by country (account's main country)</h3>
<div class="wrap" id="summary-call"></div>
<h3>Revenue by country and month (GBP, country on the invoice)</h3>
<div class="wrap" id="summary-revenue"></div>

<h2 id="backtest">Backtest</h2>
<div id="backtest-notes"></div>
<div class="wrap" id="backtest-table"></div>

<h2 id="checks">Checks</h2>
<p id="checks-all"></p>
<div class="wrap" id="checks-table"></div>

<script type="application/json" id="preview-data">__DATA__</script>
<script>
"use strict";
var DATA = JSON.parse(document.getElementById("preview-data").textContent);

function money(v) {
  return v.toLocaleString("en-GB", {minimumFractionDigits: 2, maximumFractionDigits: 2});
}
function pct(v) { return (v * 100).toFixed(1) + "%"; }
function num(v, digits) {
  return v.toLocaleString("en-GB", {minimumFractionDigits: digits, maximumFractionDigits: digits});
}
function month(iso) {
  var names = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  return names[parseInt(iso.slice(5, 7), 10) - 1] + " " + iso.slice(0, 4);
}
// formats[i] is how column i is shown: "text", "int", "1", "2", "money", "pct" or "month".
function cell(v, kind) {
  var td = document.createElement("td");
  if (v === null || v === "") { td.textContent = ""; return td; }
  if (typeof v === "number") {
    td.className = "n";
    if (kind === "money") td.textContent = money(v);
    else if (kind === "pct") td.textContent = pct(v);
    else if (kind === "1") td.textContent = num(v, 1);
    else if (kind === "2") td.textContent = num(v, 2);
    else if (kind === "int") td.textContent = num(v, 0);
    else td.textContent = String(v);
  } else {
    td.textContent = kind === "month" ? month(v) : String(v);
  }
  return td;
}
function table(header, rows, formats, rowClass, headerFormat) {
  var t = document.createElement("table");
  var tr = document.createElement("tr");
  header.forEach(function (h) {
    var th = document.createElement("th");
    th.textContent = headerFormat ? headerFormat(h) : h;
    tr.appendChild(th);
  });
  t.appendChild(tr);
  rows.forEach(function (r) {
    var row = document.createElement("tr");
    if (rowClass) row.className = rowClass(r);
    r.forEach(function (v, i) { row.appendChild(cell(v, formats[i])); });
    t.appendChild(row);
  });
  return t;
}
function put(id, node) {
  var el = document.getElementById(id);
  el.innerHTML = "";
  el.appendChild(node);
}

document.getElementById("source").textContent =
  "Values read from " + DATA.workbook + " (SHA-256 " + DATA.workbook_sha256.slice(0, 12) +
  "...) after LibreOffice recalculated every formula.";

// Call List
var CALL_FORMATS = ["int", "text", "text", "int", "text", "1", "int", "2", "text", "money", "money", "text"];
var call = DATA.call_list;
document.getElementById("call-totals").textContent =
  call.rows.length.toLocaleString("en-GB") + " scored accounts; " +
  call.overdue.toLocaleString("en-GB") + " OVERDUE; revenue at risk GBP " + money(call.revenue_at_risk) + ".";
function drawCallList() {
  var only = document.getElementById("overdue-only").checked;
  var limit = parseInt(document.getElementById("row-limit").value, 10);
  var rows = call.rows.filter(function (r) { return !only || r[8] === "OVERDUE"; });
  var shown = limit > 0 ? rows.slice(0, limit) : rows;
  document.getElementById("call-count").textContent =
    "showing " + shown.length.toLocaleString("en-GB") + " of " + rows.length.toLocaleString("en-GB") + " rows, in call order";
  put("call-table", table(call.header, shown, CALL_FORMATS,
    function (r) { return r[8] === "OVERDUE" ? "overdue" : ""; }));
}
document.getElementById("overdue-only").addEventListener("change", drawCallList);
document.getElementById("row-limit").addEventListener("change", drawCallList);
drawCallList();

// Summary
function totalRow(r) { return r[0] === "All countries" ? "total" : ""; }
var sc = DATA.summary.call_list_by_country;
put("summary-call", table(sc.header, sc.rows, ["text", "int", "int", "money", "money"], totalRow));
var sr = DATA.summary.revenue_by_month;
put("summary-revenue", table(sr.header, sr.rows,
  sr.header.map(function (h, i) { return i === 0 ? "text" : "money"; }), totalRow,
  function (h) { return /^\\d{4}-\\d{2}-\\d{2}$/.test(h) ? month(h) : h; }));

// Backtest
if (DATA.backtest) {
  var bt = DATA.backtest;
  var notes = document.getElementById("backtest-notes");
  bt.notes.forEach(function (n) { var p = document.createElement("p"); p.textContent = n; notes.appendChild(p); });
  var BT_FORMATS = ["text", "text", "text", "int", "int", "money", "int", "int", "int", "int", "money", "money",
                    "pct", "pct", "pct", "pct", "pct", "pct", "pct"];
  put("backtest-table", table(bt.header, bt.rows, BT_FORMATS,
    function (r) { return /^Pooled/.test(r[0]) ? "total" : ""; }));
} else {
  document.getElementById("backtest-notes").textContent = "This workbook was built without a Backtest sheet.";
}

// Checks
var ck = DATA.checks;
document.getElementById("checks-all").textContent = "All checks: " + ck.all;
// Backtest rows hold rates (shown to 4 decimals of a percent, the Checks sheet's format),
// the others money or counts; the difference column keeps 6 decimals.
var checksTable = table(ck.header, [], []);
ck.rows.forEach(function (r) {
  var rate = /^Backtest/.test(r[0]);
  var kind = function (v) {
    if (typeof v !== "number") return "text";
    return rate ? "rate" : (Number.isInteger(v) ? "int" : "money");
  };
  var row = document.createElement("tr");
  r.forEach(function (v, i) {
    var td;
    if (i === 3 && typeof v === "number") { td = cell(v, "x"); td.textContent = v.toFixed(rate ? 6 : 2); }
    else if (kind(v) === "rate") { td = cell(v, "x"); td.textContent = (v * 100).toFixed(4) + "%"; }
    else td = cell(v, kind(v));
    if (v === "FAIL") td.className = "fail";
    if (v === "PASS") td.className = "pass";
    row.appendChild(td);
  });
  checksTable.appendChild(row);
});
put("checks-table", checksTable);
</script>
</body>
</html>
"""
