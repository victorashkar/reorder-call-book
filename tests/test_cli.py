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
    assert text.count("PASS") == 9 and "FAIL" not in text  # 8 checks + "All checks"
    assert "Summary sheet grand total revenue (GBP)" in text
    assert "Pivot table grand total revenue (GBP)" in text


def test_bench_reports_every_stage(capsys):
    from callbook.bench import STAGES, bench

    r = bench(EXTRACT_CSV, runs=1)
    assert r["raw_lines"] == 18905
    assert set(STAGES) <= set(r["median_seconds"])
    assert r["build_seconds"] == pytest.approx(sum(r["median_seconds"][s] for s in STAGES))
    assert main(["bench", "--source", str(EXTRACT_CSV), "--runs", "1"]) == 0
    assert "build total" in capsys.readouterr().out
