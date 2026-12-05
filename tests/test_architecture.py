"""The README architecture section must match the code."""

import re
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
PACKAGE = REPO / "src" / "callbook"
README = REPO / "README.md"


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
    # Counted by hand from `ls src/callbook src/callbook/sql`: 21 .py files and 2 .sql files.
    mods = package_modules()
    assert len(mods) == 23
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

