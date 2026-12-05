"""The README architecture section and the HOW_IT_WORKS sheet map must match the code."""

import re
from pathlib import Path

import pytest
from openpyxl import load_workbook

from callbook.pipeline import build
from conftest import EXTRACT_CSV

REPO = Path(__file__).resolve().parent.parent
PACKAGE = REPO / "src" / "callbook"
README = REPO / "README.md"
HOW_IT_WORKS = REPO / "docs" / "HOW_IT_WORKS.md"


def package_modules() -> set[str]:
    """Every Python and SQL module in src/callbook, as written in the README (sql/ prefixed)."""
    py = {p.name for p in PACKAGE.glob("*.py")}
    sql = {f"sql/{p.name}" for p in (PACKAGE / "sql").glob("*.sql")}
    return py | sql


def _section(text: str, heading: str) -> str:
    start = text.index(heading)
    nxt = text.find("\n## ", start + len(heading))
    return text[start:] if nxt == -1 else text[start:nxt]


def _table_rows(section: str, header: str) -> list[list[str]]:
    lines = section[section.index(header):].splitlines()
    rows = []
    for ln in lines[2:]:
        if not ln.startswith("|"):
            break
        rows.append([c.strip() for c in ln.strip().strip("|").split("|")])
    return rows


def readme_module_table() -> set[str]:
    rows = _table_rows(_section(README.read_text(), "## Architecture"), "| Module | One job |")
    names = set()
    for first, *_ in rows:
        names |= set(re.findall(r"`([^`]+)`", first))
    return names


def readme_diagram() -> str:
    arch = _section(README.read_text(), "## Architecture")
    return arch[arch.index("```mermaid"):arch.index("```", arch.index("```mermaid") + 3)]


def test_package_modules_by_hand():
    # Counted by hand from `ls src/callbook src/callbook/sql`: 22 .py files and 2 .sql files.
    mods = package_modules()
    assert len(mods) == 24
    assert {"__init__.py", "pivot.py", "charts.py", "backtest.py", "preview.py",
            "sql/clean.sql", "sql/cadence.sql"} <= mods


def test_every_module_appears_in_the_readme_module_table():
    missing = package_modules() - readme_module_table()
    assert not missing, f"add these to the README module table: {sorted(missing)}"


def test_readme_module_table_names_no_module_that_does_not_exist():
    extra = readme_module_table() - package_modules()
    assert not extra, f"the README module table names files not in src/callbook: {sorted(extra)}"


def test_diagram_shows_every_module_that_does_a_step():
    # __init__.py holds only the version; cli.py appears as the `callbook ...` arrow labels.
    diagram = readme_diagram()
    for mod in sorted(package_modules() - {"__init__.py", "cli.py"}):
        assert mod in diagram, f"{mod} is missing from the README mermaid diagram"


def test_diagram_shows_cancellation_netting_pivot_charts_backtest_and_preview():
    diagram = readme_diagram()
    for step in ("cancellations netting", "Pivot sheet", "Charts sheet", "Backtest sheet",
                 "Sensitivity sheet", "site/index.html"):
        assert step in diagram


def test_diagram_arrow_labels_are_real_cli_commands():
    from callbook.cli import main  # noqa: F401  (import proves the module loads)
    cli_source = (PACKAGE / "cli.py").read_text()
    commands = set(re.findall(r'sub\.add_parser\(\s*"([a-z-]+)"', cli_source))
    used = set(re.findall(r"\|callbook ([a-z-]+)", readme_diagram()))
    assert used and used <= commands, sorted(used - commands)


# The sheet map ----------------------------------------------------------------

def sheet_map() -> dict[str, list[str]]:
    rows = _table_rows(_section(HOW_IT_WORKS.read_text(), "## Sheet-by-sheet map"),
                       "| Sheet | Written by |")
    return {r[0]: ([] if r[3] == "none" else [s.strip() for s in r[3].split(",")]) for r in rows}


def _refs(text: str, sheets: list[str], name_sheet: dict[str, str]) -> set[str]:
    found = set()
    for s in sheets:
        if re.search(r"(?<![A-Za-z])'?%s'?!" % re.escape(s), text):
            found.add(s)
    for name, s in name_sheet.items():
        if re.search(r"(?<![A-Za-z0-9_])%s(?![A-Za-z0-9_])" % name, text):
            found.add(s)
    return found


def sheets_read(wb) -> dict[str, list[str]]:
    """For each sheet, the other sheets its formulas, drop-downs, charts and pivot read."""
    sheets = wb.sheetnames
    name_sheet = {n: next(iter(d.destinations))[0] for n, d in wb.defined_names.items()}
    out = {}
    for ws in wb.worksheets:
        texts = [c.value for row in ws.iter_rows() for c in row
                 if isinstance(c.value, str) and c.value.startswith("=")]
        texts += [dv.formula1 for dv in ws.data_validations.dataValidation if dv.formula1]
        for chart in ws._charts:
            for series in chart.series:
                for ref in (series.val, series.cat, series.xVal, series.yVal):
                    for part in ("numRef", "strRef"):
                        r = getattr(ref, part, None) if ref is not None else None
                        if r is not None and r.f:
                            texts.append(r.f)
        found = set().union(*(_refs(t, sheets, name_sheet) for t in texts)) if texts else set()
        found |= {p.cache.cacheSource.worksheetSource.sheet for p in ws._pivots}
        found.discard(ws.title)
        out[ws.title] = [s for s in sheets if s in found]
    return out


@pytest.fixture(scope="module")
def book(tmp_path_factory):
    path = tmp_path_factory.mktemp("arch") / "book.xlsx"
    build(EXTRACT_CSV, path)
    return load_workbook(path)


def test_sheet_map_lists_every_sheet_in_tab_order(book):
    assert list(sheet_map()) == book.sheetnames


def test_sheet_map_reads_from_matches_the_workbook(book):
    assert sheet_map() == sheets_read(book)


def test_sheet_map_by_hand():
    # Read off the workbook by hand: Checks reads the pivot with GETPIVOTDATA, the
    # charts read Summary, and the two inputs sheets read nothing.
    m = sheet_map()
    assert m["Checks"] == ["Call List", "Summary", "Pivot", "Backtest", "Data"]
    assert m["Charts"] == ["Summary"]
    assert m["Assumptions"] == [] and m["Data"] == []
