"""callbook bench: every stage of the build is timed, the record in
artifacts/bench.json is complete and consistent, and the README's benchmark
block is exactly what that record renders to."""

import json
import zipfile

import pytest

from callbook.bench import (README_END, README_START, RECALC_STAGE, STAGES, bench, readme_table,
                            run_once, update_readme)
from callbook.cadence import score
from callbook.clean import clean
from callbook.cli import main
from callbook.pipeline import gather_inputs
from callbook.workbook import write_book
from conftest import EXTRACT_CSV, REPO

BENCH_JSON = REPO / "artifacts" / "bench.json"
README = REPO / "README.md"


@pytest.fixture(scope="module")
def committed():
    return json.loads(BENCH_JSON.read_text())


def by_source(rec, name):
    (r,) = [r for r in rec["results"] if r["source"] == name]
    return r


def test_stage_list_covers_build_backtest_and_pivot():
    assert STAGES == ["load_csv", "clean_sql", "cadence_sql", "backtest", "sensitivity",
                      "write_pivot", "write_other"]


def test_bench_on_extract_times_every_stage_and_records_outputs():
    r = bench(EXTRACT_CSV, runs=1)
    assert r["raw_lines"] == 18905
    assert list(r["median_seconds"]) == STAGES
    assert all(r["median_seconds"][s] > 0 for s in STAGES)
    assert r["build_seconds"] == pytest.approx(sum(r["median_seconds"][s] for s in STAGES), abs=1e-4)
    o = r["outputs"]
    # The extract runs to 2011-12-08; 16 month-end cutoffs, the last without a full window.
    assert (o["backtest_cutoffs"], o["backtest_full_windows"]) == (16, 15)
    assert o["sensitivity_cells"] == 12
    assert o["pivot_records"] == o["account_months"]


def test_pivot_time_is_part_of_the_write_and_the_book_still_has_its_pivot(extract_con, tmp_path):
    report = clean(extract_con)
    inputs = gather_inputs(extract_con, score(extract_con), report)
    timings = {}
    out = write_book(inputs, tmp_path / "book.xlsx", timings=timings)
    assert 0 < timings["pivot"] < timings["total"]
    names = zipfile.ZipFile(out).namelist()
    assert "xl/pivotCache/pivotCacheRecords1.xml" in names
    assert "xl/pivotTables/pivotTable1.xml" in names
    # Without a timings dict nothing is wrapped and the same parts are written.
    plain = write_book(inputs, tmp_path / "plain.xlsx")
    assert sorted(zipfile.ZipFile(plain).namelist()) == sorted(names)


def test_committed_bench_json_has_every_stage(committed):
    assert committed["build_stages"] == STAGES
    assert committed["stages"] == STAGES + [RECALC_STAGE]
    assert [r["source"] for r in committed["results"]] == [
        "online_retail_ii_extract.csv", "online_retail_ii.csv"]
    for r in committed["results"]:
        for key in ("median_seconds", "min_seconds", "max_seconds"):
            assert list(r[key]) == committed["stages"], (r["source"], key)
        for s in committed["stages"]:
            assert 0 < r["min_seconds"][s] <= r["median_seconds"][s] <= r["max_seconds"][s]
        assert r["build_seconds"] == pytest.approx(sum(r["median_seconds"][s] for s in STAGES),
                                                   abs=1e-4)
        assert r["lines_per_second"] == round(r["raw_lines"] / r["build_seconds"])
    env = committed["environment"]
    assert all(env[k] for k in ("python", "duckdb", "openpyxl", "cpu", "libreoffice"))


def test_committed_full_data_outputs_match_the_readme_results(committed):
    """Hand-copied from the README's backtest tables and the build on the full data."""
    full = by_source(committed, "online_retail_ii.csv")
    assert full["raw_lines"] == 1067371
    o = full["outputs"]
    assert o["as_of"] == "2011-12-09"
    assert (o["account_months"], o["scorable_accounts"]) == (25431, 3154)
    assert (o["backtest_cutoffs"], o["backtest_full_windows"]) == (16, 15)
    assert (o["sensitivity_cells"], o["sensitivity_cutoffs"]) == (12, 14)
    assert o["backtest_pooled"] == {
        "listed": 9116, "shared": 6917, "no_order": 12066,
        "scorable": o["backtest_pooled"]["scorable"],
        "cadence_hits": 5136, "flat_hits": 5726,
        "revenue_no_order": 17848222.72,
        "cadence_revenue": 7536029.28, "flat_revenue": 6848830.11,
    }
    p = o["backtest_pooled"]
    # Base rate 41.2% in the README's pooled row is no order / scorable.
    assert f"{p['no_order'] / p['scorable']:.1%}" == "41.2%"
    assert f"{p['cadence_hits'] / p['listed']:.1%}" == "56.3%"
    assert f"{p['flat_hits'] / p['listed']:.1%}" == "62.8%"
    assert f"{p['cadence_revenue'] / p['revenue_no_order']:.1%}" == "42.2%"
    assert f"{p['flat_revenue'] / p['revenue_no_order']:.1%}" == "38.4%"


def test_readme_pooled_row_matches_the_committed_json(committed):
    p = by_source(committed, "online_retail_ii.csv")["outputs"]["backtest_pooled"]
    row = (f"| **Pooled, 15 full windows** | **{p['listed']:,}** | **{p['shared']:,}** | "
           f"**{p['no_order']:,}** | **{p['no_order'] / p['scorable']:.1%}** | "
           f"**{p['cadence_hits'] / p['listed']:.1%}** | **{p['flat_hits'] / p['listed']:.1%}** | "
           f"**{p['cadence_hits'] / p['no_order']:.1%}** | **{p['flat_hits'] / p['no_order']:.1%}** | "
           f"**{p['cadence_revenue'] / p['revenue_no_order']:.1%}** | "
           f"**{p['flat_revenue'] / p['revenue_no_order']:.1%}** |")
    assert row in README.read_text()


def test_extract_outputs_in_the_committed_json_are_reproduced(committed, tmp_path):
    """The extract is in the repo, so the counts the bench recorded for it can be
    recomputed here. (The file size depends on the zip library, so it is left out.)"""
    _, raw, outputs = run_once(EXTRACT_CSV, tmp_path / "b.xlsx")
    rec = by_source(committed, "online_retail_ii_extract.csv")
    assert raw == rec["raw_lines"]
    fresh = {k: v for k, v in outputs.items() if k != "xlsx_bytes"}
    assert fresh == {k: v for k, v in rec["outputs"].items() if k != "xlsx_bytes"}


def test_readme_benchmark_block_is_rendered_from_the_committed_json(committed):
    text = README.read_text()
    start, end = text.index(README_START), text.index(README_END)
    assert text[start + len(README_START):end].strip() == readme_table(committed)


def test_readme_table_numbers_by_hand():
    """A small made-up record: two stages per row checked by hand."""
    stages = dict.fromkeys(STAGES, 0.1)
    stages.update(backtest=1.0, sensitivity=2.0, write_pivot=0.3, write_other=0.2)
    rec = {
        "date": "2026-01-01", "command": "callbook bench --runs 1", "stages": list(STAGES),
        "build_stages": list(STAGES),
        "environment": {"cpu": "test CPU", "python": "3.x", "duckdb": "d", "openpyxl": "o"},
        "results": [{
            "source": "online_retail_ii.csv", "raw_lines": 1000, "runs": 1,
            "median_seconds": stages, "build_seconds": 3.8, "lines_per_second": 263,
            "outputs": {"backtest_cutoffs": 16, "backtest_full_windows": 15,
                        "sensitivity_cells": 12, "sensitivity_cutoffs": 14,
                        "pivot_records": 100, "xlsx_bytes": 2_500_000, "backtest_pooled": None},
        }],
    }
    table = readme_table(rec)
    assert "| Stage | Full data (1,000 lines) |" in table
    assert "| backtest and rule comparison | 1.000 s |" in table
    assert "| **build total** | **3.800 s** (263 raw lines/s) |" in table
    # 1.0 + 2.0 = 3.0 of 3.8 s is 78.9%; pivot 0.3 of 0.5 s writing is 60.0%.
    assert "take 3.000 s of the 3.800 s (78.9%)" in table
    assert "takes 0.300 s of the 0.500 s spent writing the workbook (60.0%); the file is 2.50 MB" in table
    assert RECALC_STAGE not in table


def test_update_readme_replaces_only_the_block(committed, tmp_path):
    readme = tmp_path / "README.md"
    readme.write_text(f"before\n{README_START}\nold table\n{README_END}\nafter\n")
    update_readme(committed, readme)
    assert readme.read_text() == (f"before\n{README_START}\n{readme_table(committed)}\n"
                                  f"{README_END}\nafter\n")
    readme.write_text("no markers\n")
    with pytest.raises(ValueError):
        update_readme(committed, readme)


def test_bench_command_writes_json_and_readme(tmp_path, capsys):
    out = tmp_path / "bench.json"
    assert main(["bench", "--source", str(EXTRACT_CSV), "--runs", "1", "--json", str(out)]) == 0
    assert "build total" in capsys.readouterr().out
    rec = json.loads(out.read_text())
    assert rec["stages"] == STAGES and len(rec["results"]) == 1
    readme = tmp_path / "README.md"
    readme.write_text(f"{README_START}\n{README_END}\n")
    assert main(["bench", "--from-json", str(out), "--readme", str(readme)]) == 0
    assert readme_table(rec) in readme.read_text()


def test_how_it_works_timings_match_the_committed_json(committed):
    m = by_source(committed, "online_retail_ii.csv")["median_seconds"]
    full = by_source(committed, "online_retail_ii.csv")
    text = (REPO / "docs" / "HOW_IT_WORKS.md").read_text()
    write = m["write_pivot"] + m["write_other"]
    for shown in (f"{full['build_seconds']:.3f} s",
                  f"({m['load_csv'] + m['clean_sql'] + m['cadence_sql']:.3f} s together)",
                  f"backtest takes {m['backtest']:.3f} s",
                  f"sensitivity grid {m['sensitivity']:.3f} s",
                  f"{(m['backtest'] + m['sensitivity']) / full['build_seconds']:.1%} of the",
                  f"takes {write:.3f} s",
                  f"({m['write_pivot']:.3f} s)"):
        assert shown in text, shown
