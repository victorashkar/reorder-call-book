"""The shared sheet look: one header blue, one named-range form, read back from a saved file."""

from openpyxl import Workbook, load_workbook

from callbook.sheetstyle import HEADER_BLUE, define_name, header_cell, header_row, title


def test_helpers_round_trip_through_a_saved_file(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Call List"
    title(ws, "A title")
    header_row(ws, 4, ["Rank", "Customer ID"], [6, 12])
    header_cell(ws, 6, 1, "Month", wrap=False)
    define_name(wb, "CallCustomer", "Call List", "$B$5:$B$9")
    path = tmp_path / "style.xlsx"
    wb.save(path)

    back = load_workbook(path)
    ws = back["Call List"]
    assert ws["A1"].value == "A title" and ws["A1"].font.b and ws["A1"].font.sz == 14
    # Header cells: white bold text on the blue, wrapped; widths as given.
    for ref in ("A4", "B4"):
        assert ws[ref].font.b and ws[ref].font.color.rgb == "00FFFFFF"
        assert ws[ref].fill.fgColor.rgb == "00" + HEADER_BLUE
        assert ws[ref].alignment.wrap_text and ws[ref].alignment.vertical == "center"
    assert ws.column_dimensions["A"].width == 6 and ws.column_dimensions["B"].width == 12
    # wrap=False keeps the colours but leaves the alignment alone.
    assert ws["A6"].fill.fgColor.rgb == "00" + HEADER_BLUE and not ws["A6"].alignment.wrap_text
    # A sheet name with a space is quoted, as Excel requires.
    assert back.defined_names["CallCustomer"].attr_text == "'Call List'!$B$5:$B$9"
    assert list(back.defined_names["CallCustomer"].destinations) == [("Call List", "$B$5:$B$9")]
