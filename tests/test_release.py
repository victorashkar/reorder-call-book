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



def test_benchmark_record_was_timed_by_this_version():
    bench = json.loads((REPO / "artifacts" / "bench.json").read_text())
    assert bench["environment"]["callbook"] == _pyproject_version()
