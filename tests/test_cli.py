"""The command line on the committed extract, and the committed artifact itself."""

import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from callbook.cli import main
from conftest import EXTRACT_CSV, REPO

ARTIFACT = REPO / "artifacts" / "reorder-call-book.xlsx"


def test_build_command_writes_book_and_record(tmp_path, capsys):
    out = tmp_path / "book.xlsx"
    assert main(["build", "--source", str(EXTRACT_CSV), "--out", str(out)]) == 0
    text = capsys.readouterr().out
    assert "raw lines     18,905" in text
    assert "reconciles: True" in text
    record = json.loads((tmp_path / "book.build.json").read_text())
    assert record["as_of"] == "2011-12-08"
    assert record["kept_lines"] + sum(record["excluded"].values()) == record["raw_lines"] == 18905
    assert record["call_list_accounts"] == 80


def test_build_respects_as_of_and_threshold(tmp_path):
    out = tmp_path / "book.xlsx"
    main(["build", "--source", str(EXTRACT_CSV), "--out", str(out),
          "--as-of", "2011-06-30", "--threshold", "1.5"])
    ws = load_workbook(out)["Assumptions"]
    assert ws["B3"].value.date().isoformat() == "2011-06-30"
    assert ws["B4"].value == 1.5


def test_committed_artifact_matches_its_build_record():
    record = json.loads((ARTIFACT.parent / "reorder-call-book.build.json").read_text())
    wb = load_workbook(ARTIFACT)
    assert record["source_csv"] == "online_retail_ii.csv"  # built from the full data
    assert record["raw_lines"] == 1067371
    ws = wb["Data"]
    assert ws.max_row - 1 == record["account_months"]
    # 41 countries on the Summary, one row each, between the header and "All countries".
    summary = [r[0] for r in wb["Summary"].iter_rows(min_row=6, max_col=1, values_only=True)]
    assert summary.index("All countries") == 41
    assert summary[0] == "United Kingdom"
    dn = wb.defined_names["CallCustomer"]
    (_, ref), = dn.destinations
    first, last = ref.replace("$", "").replace("B", "").split(":")
    assert int(last) - int(first) + 1 == record["call_list_accounts"]


def test_cancelled_order_of_12346_is_off_the_committed_call_list():
    # Customer 12346's 74,215-unit order of 2011-01-18 was cancelled 16 minutes
    # later. Netted, it leaves 2 order days (2010-03-02 and 2010-06-28), fewer
    # than the 3 needed to be scored, so the account is not on the call list.
    wb = load_workbook(ARTIFACT)
    on_list = {row[0] for row in wb["Call List"].iter_rows(min_row=5, min_col=2, max_col=2,
                                                          values_only=True)}
    assert 14156 in on_list
    assert 12346 not in on_list
    # Its two remaining orders: 4 x 5.95 + 3.25 = 27.05 and 19 lines x 7.49 = 142.31.
    data = [r for r in wb["Data"].iter_rows(min_row=2, values_only=True) if r[0] == 12346]
    assert [(r[1].date().isoformat(), r[3]) for r in data] == [
        ("2010-03-01", 27.05), ("2010-06-01", 142.31)]


@pytest.mark.libreoffice
def test_committed_artifact_checks_pass(soffice, capsys):
    assert main(["check", str(ARTIFACT)]) == 0
    text = capsys.readouterr().out
    # 8 workbook checks + 6 backtest checks + "All checks"
    assert text.count("PASS") == 15 and "FAIL" not in text
    assert "Summary sheet grand total revenue (GBP)" in text
    assert "Pivot table grand total revenue (GBP)" in text
    # Full data, 14-day floor, pooled over 15 full windows: 5,136 / 9,116 and 5,726 / 9,116.
    rows = {line[6:48].strip(): line for line in text.splitlines()}
    assert float(rows["Backtest pooled precision, cadence rule"].split()[-1]) == pytest.approx(5136 / 9116)
    assert float(rows["Backtest pooled precision, flat rule"].split()[-1]) == pytest.approx(5726 / 9116)


def test_committed_artifact_backtest_chart_covers_16_cutoffs():
    from test_backtest_sheet import line_series
    from test_charts import chart_parts

    pkg, _, _, (chart,) = chart_parts(ARTIFACT, "Backtest")
    assert [s[2] for s in line_series(pkg, chart)] == [
        "Backtest!$N$6:$N$21", "Backtest!$O$6:$O$21", "Backtest!$M$6:$M$21"]


def test_committed_artifact_charts_cover_every_month_and_country():
    """Full data: 25 months (Dec 2009 to Dec 2011, columns C to AA) and 41 countries.
    Summary row 6 is the first country, so "All countries" is row 47; the call-list
    header is three rows lower (50), its countries rows 51 to 91."""
    from test_charts import chart_parts, series

    pkg, _, _, (line_chart, bar_chart) = chart_parts(ARTIFACT)
    assert series(pkg, line_chart)[:4] == ("lineChart", None, "Summary!$C$5:$AA$5", "Summary!$C$47:$AA$47")
    assert series(pkg, bar_chart)[:4] == ("barChart", "bar", "Summary!$A$51:$A$91", "Summary!$E$51:$E$91")
    ws = load_workbook(ARTIFACT)["Summary"]
    assert ws["A47"].value == "All countries" and ws["A92"].value == "All countries"
    assert ws["A51"].value == "United Kingdom"


@pytest.mark.libreoffice
def test_chart_png_command_writes_a_png(soffice, tmp_path, capsys):
    out = tmp_path / "charts.png"
    assert main(["chart-png", str(ARTIFACT), "--out", str(out)]) == 0
    assert out.read_bytes()[:8] == b"\x89PNG\r\n\x1a\n"
    assert f"wrote {out}" in capsys.readouterr().out


def test_backtest_command_on_the_extract(tmp_path, capsys):
    out = tmp_path / "accounts.csv"
    assert main(["backtest", "--source", str(EXTRACT_CSV), "--first", "2011-07-01",
                 "--last", "2011-09-30", "--accounts-out", str(out)]) == 0
    text = capsys.readouterr().out
    assert "window 90 days, threshold 2.0, min orders 3, usual gap floor 14 days, data ends 2011-12-08" in text
    first, second = text.split("cadence rule (top N")
    rows = [l for l in first.splitlines() if l[:4] == "2011"]
    assert [r[:10] for r in rows] == ["2011-07-31", "2011-08-31", "2011-09-30"]
    assert "window runs past the data" in rows[-1] and "past" not in rows[0]
    assert "vs flat rule (90+ days since last order)" in text
    compared = [l for l in second.splitlines() if l[:4] == "2011"]
    assert [r[:10] for r in compared] == ["2011-07-31", "2011-08-31", "2011-09-30"]
    assert "(2 cutoffs with a full window)" in text.splitlines()[-2]
    lines = out.read_text().splitlines()
    assert lines[0].startswith("cutoff,customer_id,orders,last_order")
    accounts = [int(r.split()[2]) for r in rows]
    assert len(lines) - 1 == sum(accounts)


def test_committed_sensitivity_csv_matches_the_committed_sheet():
    """artifacts/backtest-sensitivity.csv (`callbook backtest --sensitivity` on the full
    data) and the workbook's Sensitivity sheet (`callbook build`) hold the same counts."""
    import csv

    with open(ARTIFACT.parent / "backtest-sensitivity.csv", newline="") as fh:
        rows = list(csv.DictReader(fh))
    assert [(float(r["threshold"]), int(r["window_days"])) for r in rows] == [
        (t, w) for t in (1.5, 2.0, 2.5, 3.0) for w in (60, 90, 120)]
    ws = load_workbook(ARTIFACT)["Sensitivity"]
    for i, r in enumerate(rows):
        got = [ws.cell(row=6 + i, column=c).value for c in range(1, 12)]
        assert got == pytest.approx([
            float(r["threshold"]), int(r["window_days"]), int(r["cutoffs_pooled"]), int(r["scorable"]),
            int(r["no_order"]), float(r["revenue_no_order"]), int(r["flagged"]),
            int(r["flagged_no_order"]), float(r["flagged_revenue_no_order"]),
            int(r["silence_no_order"]), float(r["silence_revenue_no_order"])]), r
    # The list never gets longer as the threshold rises.
    lengths = [int(r["flagged"]) for r in rows if r["window_days"] == "90"]
    assert lengths == sorted(lengths, reverse=True)


def test_committed_gap_floor_sweep_backs_the_default_and_the_book():
    """artifacts/backtest-gap-floor.csv (full data, 90-day window) is where the default
    floor came from: of the floors tried, 14 days captures the most non-returning
    revenue at equal list length, and it is more precise than no floor. The committed
    workbook was built with that floor, so its Backtest sheet must hold the same counts."""
    import csv
    import datetime as dt

    from callbook.cadence import DEFAULT_MIN_GAP

    with open(ARTIFACT.parent / "backtest-gap-floor.csv") as fh:
        rows = {float(r["min_gap_days"]): r for r in csv.DictReader(fh)}
    assert sorted(rows) == [0, 3, 7, 10, 14, 21, 28]
    best = max(rows, key=lambda f: float(rows[f]["revenue_captured_cadence"]))
    assert best == DEFAULT_MIN_GAP == 14
    assert float(rows[14]["precision_cadence"]) > float(rows[0]["precision_cadence"])
    assert len({r["list_length"] for r in rows.values()}) == 1  # no floor changes N

    record = json.loads((ARTIFACT.parent / "reorder-call-book.build.json").read_text())
    assert record["min_gap_days"] == DEFAULT_MIN_GAP
    wb = load_workbook(ARTIFACT)
    assert wb["Assumptions"]["B5"].value == DEFAULT_MIN_GAP
    bt = wb["Backtest"]
    full = [r for r in bt.iter_rows(min_row=6, max_col=12, values_only=True)
            if isinstance(r[0], dt.datetime) and r[2] == "yes"]
    assert len(full) == int(rows[14]["cutoffs_pooled"]) == 15
    assert sum(r[6] for r in full) == int(rows[14]["list_length"])
    assert sum(r[8] for r in full) == int(rows[14]["cadence_no_order"])
    assert sum(r[9] for r in full) == int(rows[14]["flat_no_order"])
    assert round(sum(r[10] for r in full), 2) == float(rows[14]["cadence_revenue_no_order"])


def test_committed_artifact_carries_the_guard_rails():
    """Full data, as of 2011-12-09: 3,154 accounts on rows 5 to 3158, 15 check rows
    plus the "All checks" cell on row 19."""
    wb = load_workbook(ARTIFACT)
    rules = [(str(cf.sqref), r.formula) for cf in wb["Call List"].conditional_formatting for r in cf.rules]
    assert rules == [("A5:L3158", ['$I5="OVERDUE"'])]
    rules = [(str(cf.sqref), r.formula) for cf in wb["Checks"].conditional_formatting for r in cf.rules]
    assert rules == [("E4:E19", ['"FAIL"'])]
    assert wb["Checks"]["A19"].value == "All checks"
    dvs = {(ws, str(d.sqref)): (d.type, d.formula1, d.formula2)
           for ws in ("Assumptions", "Account Lookup") for d in wb[ws].data_validations.dataValidation}
    assert dvs == {
        ("Assumptions", "B3"): ("date", "DATE(2011,12,9)", "DATE(2012,11,30)"),
        ("Assumptions", "B4"): ("decimal", "1.0", "10.0"),
        ("Account Lookup", "B3"): ("list", "CallCustomer", None),
    }


@pytest.mark.parametrize("rows", [
    [],                                                       # header only
    [["1", "22423", "X", "1", "2011-03-01 10:00:00", "5.0", "", "United Kingdom",
      "Year 2010-2011", "2"]],                                # every line dropped
], ids=["header_only", "no_kept_lines"])
def test_build_with_no_kept_lines_says_so(tmp_path, capsys, rows):
    import csv

    from callbook.fetch import CSV_HEADER

    src = tmp_path / "raw.csv"
    with open(src, "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(CSV_HEADER)
        w.writerows(rows)
    out = tmp_path / "book.xlsx"
    assert main(["build", "--source", str(src), "--out", str(out)]) == 2
    err = capsys.readouterr().err
    assert f"no kept order lines in {src}" in err
    assert f"{len(rows)} raw lines" in err
    assert not out.exists()
