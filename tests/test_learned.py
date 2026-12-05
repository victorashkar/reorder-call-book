"""The facts behind the README's "What I learned" and "Next steps" sections, and its CI badge.

Synthetic accounts and lines below are made up in code; the full-data test
reads the real UCI file when it has been fetched.
"""

import csv
import datetime as dt
import re

import duckdb
import pytest

from callbook.cadence import mean_gap_comparison, score
from callbook.clean import clean
from callbook.fetch import CSV_HEADER
from callbook.sqlrun import connect, load_raw_csv
from conftest import REPO, line

README = REPO / "README.md"
ROADMAP = REPO / "docs" / "ROADMAP.md"
CI = REPO / ".github" / "workflows" / "ci.yml"
RAW_CSV = REPO / "data" / "raw" / "online_retail_ii.csv"


def _section(text, heading):
    start = text.index(heading + "\n")
    nxt = text.find("\n## ", start + len(heading))
    return text[start:] if nxt == -1 else text[start:nxt]


# --- DuckDB pushes TRY_CAST into the CSV reader -------------------------------

def _write(path, rows):
    with open(path, "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(CSV_HEADER)
        w.writerows(rows)


BAD_ROWS = [
    line("500", "85123A", 6, "2011-03-01 10:00:00", 2.55, "1001", row=2),
    line("501", "85123A", "twelve", "2011-03-01 10:00:00", 2.55, "1001", row=3),
]


def _duckdb_major():
    return int(duckdb.__version__.split(".")[0])


def test_view_over_the_csv_fails_on_a_bad_quantity_from_duckdb_2(tmp_path):
    # Over a view, DuckDB 2.x moves clean.sql's TRY_CAST(quantity AS BIGINT) into the
    # CSV reader, which raises on "twelve" instead of returning NULL. DuckDB 1.x (1.5.6
    # is the newest release for Python 3.10) leaves the cast in the query, so the view
    # still gives 1 kept line and 1 unparseable. load_raw_csv materialises raw_lines as
    # a table so that both give the same answer. The 2.x check runs clean.sql's cast on
    # its own: whether DuckDB pushes it down inside the full script depends on how the
    # script nests its subqueries, and the table load must not depend on that.
    path = tmp_path / "raw.csv"
    _write(path, BAD_ROWS)
    con = connect()
    cols = ", ".join(f"'{c}': 'VARCHAR'" for c in CSV_HEADER)
    con.execute(f"CREATE VIEW raw_lines AS SELECT * FROM read_csv('{path}', header = true, "
                f"columns = {{{cols}}})")
    if _duckdb_major() >= 2:
        with pytest.raises(duckdb.ConversionException, match="CSV Error on Line: 3"):
            con.execute("SELECT invoice, TRY_CAST(quantity AS BIGINT) FROM raw_lines").fetchall()
    else:
        report = clean(con)
        assert report.raw_rows == 2 and report.kept_rows == 1
        assert report.excluded["unparseable"] == 1


def test_table_load_counts_the_bad_quantity_instead(tmp_path):
    path = tmp_path / "raw.csv"
    _write(path, BAD_ROWS)
    con = connect()
    load_raw_csv(con, path)
    report = clean(con)
    assert report.raw_rows == 2 and report.kept_rows == 1
    assert report.excluded["unparseable"] == 1
    assert report.reconciles


# --- Median gap against mean gap ----------------------------------------------

AS_OF = dt.date(2011, 6, 10)
ACCOUNTS = {
    # gaps 10, 10, 10, 100: median 10 (floored to 14), mean 32.5; last order 30 days ago.
    # median: 30 / 14 = 2.14, flagged. mean: 30 / 32.5 = 0.92, not flagged.
    "1001": ["2011-01-01", "2011-01-11", "2011-01-21", "2011-01-31", "2011-05-11"],
    # gaps 20, 20, 20: median = mean = 20; 41 days since: 2.05, flagged by both.
    "1002": ["2011-03-01", "2011-03-21", "2011-04-10", "2011-04-30"],
    # two order days: not scorable, left out.
    "1003": ["2011-03-01", "2011-04-01"],
    # gaps 30, 30, 3: median 30, mean 21; 47 days since.
    # median: 47 / 30 = 1.57, not flagged. mean: 47 / 21 = 2.24, flagged.
    "1004": ["2011-02-20", "2011-03-22", "2011-04-21", "2011-04-24"],
}


def test_mean_gap_comparison_by_hand(raw_con):
    rows, n = [], 0
    for customer, days in ACCOUNTS.items():
        for day in days:
            n += 1
            rows.append(line(str(600 + n), "85123A", 1, f"{day} 10:00:00", 10, customer))
    con = raw_con(rows)
    clean(con)
    score(con, as_of=AS_OF, min_orders=3, min_gap=14)
    got = mean_gap_comparison(con, threshold=2.0, min_gap=14)
    assert got["scorable"] == 3
    assert (got["mean_above_median"], got["mean_below_median"], got["mean_equals_median"]) == (1, 1, 1)
    # mean / median: 3.25, 1.0, 0.7 -> median 1.0
    assert got["median_of_mean_over_median"] == pytest.approx(1.0)
    assert got["flagged_by_median"] == 2      # 1001, 1002
    assert got["flagged_by_mean"] == 2        # 1002, 1004
    assert got["flagged_by_both"] == 1        # 1002
    # 5 and 4 order days of GBP 10 each, all inside the trailing 12 months.
    assert got["revenue_12m_by_median"] == 90
    assert got["revenue_12m_by_mean"] == 80


@pytest.mark.skipif(not RAW_CSV.exists(), reason="full data not fetched (callbook fetch)")
def test_mean_gap_comparison_on_the_full_data_matches_the_readme():
    con = connect()
    load_raw_csv(con, RAW_CSV)
    clean(con)
    assert score(con) == dt.date(2011, 12, 9)
    got = mean_gap_comparison(con)
    assert got["scorable"] == 3154
    assert (got["mean_above_median"], got["mean_below_median"], got["mean_equals_median"]) == (2008, 498, 648)
    assert round(got["median_of_mean_over_median"], 2) == 1.10
    assert (got["flagged_by_median"], got["flagged_by_mean"], got["flagged_by_both"]) == (775, 683, 670)
    assert f"{got['revenue_12m_by_median']:,.2f}" == "480,186.03"
    assert f"{got['revenue_12m_by_mean']:,.2f}" == "362,319.75"
    # The README's example: one 358-day gap pulls customer 18251's mean to 90 days.
    gaps = [r[0] for r in con.execute(
        "SELECT date_diff('day', lag(order_date) OVER (ORDER BY order_date), order_date) "
        "FROM order_days WHERE customer_id = '18251' ORDER BY order_date").fetchall()][1:]
    median_gap, since = con.execute(
        "SELECT median_gap_days, days_since_last FROM account_cadence "
        "WHERE customer_id = '18251'").fetchone()
    assert (median_gap, max(gaps), sum(gaps) / len(gaps), since) == (24, 358, 90, 87)
    assert round(since / median_gap, 1) == 3.6 and round(since / 90, 2) == 0.97


# --- README -------------------------------------------------------------------

BADGE = ("[![CI](https://github.com/victorashkar/reorder-call-book/actions/workflows/ci.yml/badge.svg"
         "?branch=main)](https://github.com/victorashkar/reorder-call-book/actions/workflows/ci.yml"
         "?query=branch%3Amain)")


def test_readme_badge_points_at_ci_yml_on_main():
    text = README.read_text()
    assert text.splitlines()[2] == BADGE
    assert CI.exists()


def test_ci_runs_on_push_and_pull_request():
    on = re.search(r"^on:\n((?:  .*\n)+)", CI.read_text(), re.M).group(1)
    assert "  push:" in on and "  pull_request:" in on


def test_what_i_learned_quotes_the_measured_figures():
    learned = _section(README.read_text(), "## What I learned")
    for fact in ("ConversionException", "0 unparseable", "24.8", "26.8.3.1",
                 "2,008 of the 3,154", "shorter for 498", "equal for 648", "1.10",
                 "18251", "358-day", "775 accounts", "683", "670", "105 only", "13 only",
                 "480,186.03", "362,319.75"):
        assert fact in learned, fact


def test_next_steps_are_the_open_roadmap_items():
    steps = _section(README.read_text(), "## Next steps")
    roadmap = ROADMAP.read_text()
    open_items = [m.group(1) for m in re.finditer(r"^(\d+)\. (?!.*Done)", roadmap, re.M)]
    assert open_items == [], f"roadmap items not marked done: {open_items}"
    assert "v1.0.0 is released" in steps and "docs/RELEASE_NOTES_1.0.0.md" in steps
    # The desktop Excel checks are the open part of items 4, 5, 8 and 15.
    assert "docs/EXCEL_CHECKLIST.md" in steps and "not yet checked by hand" in roadmap


def test_how_it_works_quotes_the_same_median_example():
    text = (REPO / "docs" / "HOW_IT_WORKS.md").read_text()
    for fact in ("customer 18251", "median of 24 days", "358 days", "average to 90",
                 "3.6 usual gaps", "(0.97)", "683 accounts instead of 775"):
        assert fact in text, fact
