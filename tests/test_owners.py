"""Synthetic account owners: hand-checked assignment, stability, and the label on every sheet."""

import datetime as dt

import pytest
from openpyxl import load_workbook

from callbook.owners import OWNER_LABEL, OWNERS, owner_for
from callbook.pipeline import build
from callbook.call_list_sheet import CALL_FIRST_ROW
from conftest import EXTRACT_CSV

OWNER_COL = 12  # column L on the Call List


# Worked by hand. The first 8 hex digits of SHA-256("owner:<id>") come from
# `printf 'owner:12347' | shasum -a 256`. Because 16 leaves 1 over when divided
# by 5, a hex number modulo 5 equals the sum of its digits modulo 5.
#   12347: aba64e98 -> 10+11+10+6+4+14+9+8 = 72, 72 mod 5 = 2 -> OWNERS[2]
#   16175: 9ce6a67d -> 9+12+14+6+10+6+7+13 = 77, 77 mod 5 = 2 -> OWNERS[2]
#   12346: e6030295 -> 14+6+0+3+0+2+9+5   = 39, 39 mod 5 = 4 -> OWNERS[4]
#   18287: df8358fb -> 13+15+8+3+5+8+15+11 = 78, 78 mod 5 = 3 -> OWNERS[3]
@pytest.mark.parametrize("customer, owner", [
    (12347, "Cleo Marsh"),
    (16175, "Cleo Marsh"),
    (12346, "Esme Varga"),
    (18287, "Dev Hollins"),
])
def test_owner_matches_the_hand_calculation(customer, owner):
    assert owner_for(customer) == owner
    assert owner_for(str(customer)) == owner  # same answer from a text ID


def test_owner_list_is_fixed_and_made_up():
    assert len(OWNERS) == len(set(OWNERS)) == 5
    assert "synthetic" in OWNER_LABEL and "not in the source data" in OWNER_LABEL


@pytest.fixture(scope="module")
def two_builds(tmp_path_factory):
    tmp = tmp_path_factory.mktemp("owners")
    first = build(EXTRACT_CSV, tmp / "a.xlsx")
    # A second build at an earlier as-of date: different call order, fewer accounts.
    second = build(EXTRACT_CSV, tmp / "b.xlsx", as_of=dt.date(2011, 6, 30))
    return load_workbook(first.path), load_workbook(second.path)


def owners_on_call_list(wb):
    ws = wb["Call List"]
    out = {}
    for r in range(CALL_FIRST_ROW, ws.max_row + 1):
        cust = ws.cell(row=r, column=2).value
        if cust is None:
            break
        out[cust] = ws.cell(row=r, column=OWNER_COL).value
    return out


def test_assignment_is_stable_across_builds(two_builds):
    a, b = (owners_on_call_list(wb) for wb in two_builds)
    common = set(a) & set(b)
    assert len(a) == 80 and len(common) > 0
    # Rows sit in a different order in the two builds; owners follow the customer.
    assert [c for c in a if c in common] != [c for c in b if c in common]
    assert {c: a[c] for c in common} == {c: b[c] for c in common}
    assert all(owner == owner_for(c) for c, owner in a.items())


def test_extract_accounts_are_spread_over_every_owner(two_builds):
    counts = {}
    for owner in owners_on_call_list(two_builds[0]).values():
        counts[owner] = counts.get(owner, 0) + 1
    # The extract picks customers by MD5 % 40; a hash that shared that MD5 would
    # put all 80 accounts with one owner.
    assert set(counts) == set(OWNERS)
    assert sum(counts.values()) == 80


def _shows_owner(ws):
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if v in OWNERS:
                return True
            if isinstance(v, str) and v.startswith("=") and ("CallOwner" in v or "OwnerFilter" in v):
                return True
    return False


def _has_label(ws):
    return any(isinstance(c.value, str) and OWNER_LABEL in c.value
               for row in ws.iter_rows() for c in row)


def test_every_sheet_showing_owners_carries_the_synthetic_label(two_builds):
    wb = two_builds[0]
    showing = [ws.title for ws in wb.worksheets if _shows_owner(ws)]
    assert showing == ["Call List", "Account Lookup"]
    assert [t for t in showing if not _has_label(wb[t])] == []
    ws = wb["Call List"]
    assert ws.cell(row=CALL_FIRST_ROW - 1, column=OWNER_COL).value == OWNER_LABEL
    assert ws.auto_filter.ref.startswith("A4:L")


def test_owner_filter_is_a_dropdown_of_the_fixed_names(two_builds):
    ws = two_builds[0]["Call List"]
    assert ws["C3"].value == "All"
    (dv,) = ws.data_validations.dataValidation
    assert dv.type == "list" and str(dv.sqref) == "C3"
    assert dv.formula1 == '"' + ",".join(("All", *OWNERS)) + '"'
