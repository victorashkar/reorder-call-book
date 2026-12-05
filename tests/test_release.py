"""The package version is the same in pyproject.toml, callbook.__version__, the newest
CHANGELOG.md heading, `callbook --version` and the Notes sheet."""

import datetime as dt
import json
import re

import pytest
from openpyxl import load_workbook

import callbook
from callbook.cli import main
from callbook.pipeline import build
from conftest import EXTRACT_CSV, REPO

CHANGELOG = REPO / "CHANGELOG.md"
HEADING = re.compile(r"^## \[(?P<name>[^\]]+)\](?: - (?P<date>\d{4}-\d{2}-\d{2}))?$", re.M)
SEMVER = re.compile(r"^\d+\.\d+\.\d+$")


def _pyproject_version() -> str:
    # tomllib is Python 3.11+ and CI also runs 3.10, so read the [project] table by hand.
    project = re.search(r"^\[project\]\n(.*?)(?=^\[)", (REPO / "pyproject.toml").read_text(), re.M | re.S)
    return re.search(r'^version = "([^"]+)"$', project.group(1), re.M).group(1)


def _headings() -> list[tuple[str, str | None]]:
    return [(m["name"], m["date"]) for m in HEADING.finditer(CHANGELOG.read_text())]


def _releases() -> list[tuple[str, str]]:
    return [(name, date) for name, date in _headings() if name != "Unreleased"]


def test_pyproject_init_and_newest_changelog_heading_agree():
    newest, _ = _releases()[0]
    assert _pyproject_version() == callbook.__version__ == newest == "1.0.0"


def test_changelog_headings_follow_keep_a_changelog():
    headings = _headings()
    assert headings[0] == ("Unreleased", None)  # always on top, no date
    releases = _releases()
    assert [name for name, _ in releases] == ["1.0.0", "0.2.0", "0.1.0"]
    for name, date in releases:
        assert SEMVER.match(name), name
        assert date is not None, f"{name} has no release date"
        dt.date.fromisoformat(date)
    versions = [tuple(int(p) for p in name.split(".")) for name, _ in releases]
    assert versions == sorted(versions, reverse=True)  # newest first
    dates = [date for _, date in releases]
    assert dates == sorted(dates, reverse=True)


def test_every_changelog_heading_has_a_link_reference():
    text = CHANGELOG.read_text()
    for name, _ in _headings():
        assert re.search(rf"^\[{re.escape(name)}\]: https://github\.com/\S+$", text, flags=re.M), name


def test_each_release_lists_at_least_one_change():
    text = CHANGELOG.read_text()
    starts = [m.start() for m in HEADING.finditer(text)] + [text.find("\n[Unreleased]:")]
    for (name, _), a, b in zip(_headings(), starts, starts[1:]):
        if name != "Unreleased":
            assert "\n- " in text[a:b], f"{name} lists no changes"


def test_version_flag_prints_the_package_version(capsys):
    with pytest.raises(SystemExit) as exc:
        main(["--version"])
    assert exc.value.code == 0
    assert capsys.readouterr().out.strip() == f"callbook {_pyproject_version()}"


def test_notes_sheet_shows_the_version(tmp_path):
    out = tmp_path / "book.xlsx"
    build(EXTRACT_CSV, out)
    ws = load_workbook(out)["Notes"]
    assert ws["A3"].value == "Version"
    assert ws["B3"].value.startswith(f"reorder-call-book {_pyproject_version()}. ")
    assert "CHANGELOG.md" in ws["B3"].value


def test_committed_workbook_was_built_by_this_version():
    """The release ships a book built by itself: the build record and the Notes sheet of
    artifacts/reorder-call-book.xlsx name the current version."""
    artifact = REPO / "artifacts" / "reorder-call-book.xlsx"
    record = json.loads(artifact.with_name("reorder-call-book.build.json").read_text())
    assert record["callbook_version"] == _pyproject_version()
    notes = load_workbook(artifact, read_only=True)["Notes"]
    assert [c.value for c in next(notes.iter_rows(min_row=3, max_row=3, max_col=2))] == [
        "Version", f"reorder-call-book {_pyproject_version()}. CHANGELOG.md in the repository lists "
                   "what changed in each version."]


# --- the 1.0.0 release: its entry, its notes and the figures they quote ---------

ARTIFACTS = REPO / "artifacts"
NOTES = REPO / "docs" / "RELEASE_NOTES_1.0.0.md"


def _changelog_entry(name: str) -> str:
    text = CHANGELOG.read_text()
    start = text.index(f"## [{name}]")
    return text[start:text.index("\n## [", start + 1)]


def _flat(text: str) -> str:
    return " ".join(text.split())


def _released_figures() -> dict[str, str]:
    """The figures a release quotes, worked out from the committed build record,
    preview data and benchmark record rather than typed in."""
    build = json.loads((ARTIFACTS / "reorder-call-book.build.json").read_text())
    site = json.loads((REPO / "site" / "data.json").read_text())
    bench = json.loads((ARTIFACTS / "bench.json").read_text())
    exp = build["expected_totals"]
    flag = site["call_list"]["header"].index("Flag")
    risk = site["call_list"]["header"].index("Revenue at risk (GBP)")
    overdue = [r for r in site["call_list"]["rows"] if r[flag] == "OVERDUE"]
    full = next(r for r in bench["results"] if r["source"] == build["source_csv"])
    med = full["median_seconds"]
    checks = site["checks"]["rows"]
    return {
        "raw": f"{build['raw_lines']:,}",
        "kept": f"{build['kept_lines']:,}",
        "revenue": f"GBP {exp['revenue_total']:,.2f}",
        "scored": f"{exp['scorable_accounts']:,}",
        "overdue": f"{len(overdue):,}",
        "at_risk": f"GBP {sum(r[risk] for r in overdue):,.2f}",
        "checks": f"{sum(r[-1] == 'PASS' for r in checks if r[0] != 'All checks')} of "
                  f"{sum(r[0] != 'All checks' for r in checks)}",
        "prec_cadence": f"{exp['backtest_precision_cadence']:.1%}",
        "prec_flat": f"{exp['backtest_precision_flat']:.1%}",
        "recall_cadence": f"{exp['backtest_recall_cadence']:.1%}",
        "recall_flat": f"{exp['backtest_recall_flat']:.1%}",
        "rev_cadence": f"{exp['backtest_revenue_cadence']:.1%}",
        "rev_flat": f"{exp['backtest_revenue_flat']:.1%}",
        "build_s": f"{full['build_seconds']:.3f} s",
        "recalc_s": f"{med['libreoffice_recalc']:.3f} s",
        "bt_share": f"{(med['backtest'] + med['sensitivity']) / full['build_seconds']:.1%}",
    }


def test_released_figures_are_the_hand_checked_ones():
    # Hand check against the committed files: build.json, the 775 OVERDUE rows of
    # site/data.json and the full-data row of bench.json, read once by eye.
    f = _released_figures()
    assert (f["raw"], f["kept"], f["revenue"], f["scored"]) == (
        "1,067,371", "770,567", "GBP 16,338,173.31", "3,154")
    assert (f["overdue"], f["at_risk"], f["checks"]) == ("775", "GBP 480,186.03", "14 of 14")
    assert (f["prec_cadence"], f["prec_flat"], f["recall_cadence"], f["recall_flat"],
            f["rev_cadence"], f["rev_flat"]) == ("56.3%", "62.8%", "42.6%", "47.5%", "42.2%", "38.4%")
    # (5.594 + 15.2939) / 23.5422 = 0.8873
    assert (f["build_s"], f["recalc_s"], f["bt_share"]) == ("23.542 s", "2.365 s", "88.7%")


def test_changelog_1_0_0_entry_lists_the_measured_results():
    entry = _flat(_changelog_entry("1.0.0"))
    f = _released_figures()
    for key in ("raw", "kept", "revenue", "scored", "overdue", "at_risk", "checks",
                "build_s", "recalc_s", "bt_share"):
        assert f[key] in entry, (key, f[key])
    assert (f"precision {f['prec_cadence']} for the cadence rule against {f['prec_flat']} "
            "for the flat 90-day rule") in entry
    assert f"recall {f['recall_cadence']} against {f['recall_flat']}" in entry
    assert f"{f['rev_cadence']} against {f['rev_flat']} of non-returning revenue" in entry
    assert "RELEASE_NOTES_1.0.0.md" in entry


def test_release_notes_quote_the_same_figures_and_the_open_excel_checks():
    notes = NOTES.read_text()
    f = _released_figures()
    assert notes.startswith(f"# reorder-call-book {_pyproject_version()}\n")
    assert f"tag `v{_pyproject_version()}`" in notes
    for key in ("kept", "revenue", "scored", "overdue", "at_risk", "build_s", "recalc_s"):
        assert f[key].removeprefix("GBP ") in notes, (key, f[key])
    assert f"| Lines kept after cleaning | {f['kept']} of {f['raw']} |" in notes
    assert f"| `callbook check` (LibreOffice 26.8.3.1) | {f['checks']} PASS |" in notes
    assert f"| Precision (listed accounts that placed no order) | {f['prec_cadence']} | {f['prec_flat']} |" in notes
    assert f"| Recall (non-returning accounts that were listed) | {f['recall_cadence']} | {f['recall_flat']} |" in notes
    assert f"| Non-returning revenue captured | {f['rev_cadence']} | {f['rev_flat']} |" in notes
    record = json.loads((ARTIFACTS / "reorder-call-book.build.json").read_text())
    manifest_sha = "572e36277c2390fbfde10664750731e0a86f55e33470d91919085f0408e67bfb"
    assert manifest_sha in notes and manifest_sha in (REPO / "docs" / "DATA.md").read_text()
    assert record["source_csv"] == "online_retail_ii.csv"
    # Desktop Excel is not claimed: the checklist is still open.
    assert "Nobody has opened the workbook in desktop Excel yet" in notes
    assert "None of the desktop Excel items has been" in (REPO / "docs" / "EXCEL_CHECKLIST.md").read_text()


def test_benchmark_record_was_timed_by_this_version():
    bench = json.loads((ARTIFACTS / "bench.json").read_text())
    assert bench["environment"]["callbook"] == _pyproject_version()


def test_how_it_works_quotes_the_current_benchmark():
    text = _flat((REPO / "docs" / "HOW_IT_WORKS.md").read_text())
    bench = json.loads((ARTIFACTS / "bench.json").read_text())
    full = next(r for r in bench["results"] if r["source"] == "online_retail_ii.csv")
    m = full["median_seconds"]
    assert f"the build takes {full['build_seconds']:.3f} s" in text
    assert f"({m['load_csv'] + m['clean_sql'] + m['cadence_sql']:.3f} s together)" in text
    assert (f"The backtest takes {m['backtest']:.3f} s and the sensitivity grid "
            f"{m['sensitivity']:.3f} s, {(m['backtest'] + m['sensitivity']) / full['build_seconds']:.1%}") in text
    assert f"Writing the workbook takes {m['write_pivot'] + m['write_other']:.3f} s" in text
    assert f"({m['write_pivot']:.3f} s) is the pivot table" in text
