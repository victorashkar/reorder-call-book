"""The committed screenshot and GIF of the preview page (docs/preview.png, docs/preview.gif)
belong to the current page and workbook, and show what the page's data says they show.

The capture record docs/preview-capture.json is written by scripts/capture_preview.py
in the same run as the images. These tests read the image files with the standard
library only (PNG and GIF headers), so they run without Playwright or Pillow; the last
test captures again in Chromium when Playwright and its browser are installed."""

import importlib.util
import json
import struct
from pathlib import Path

import pytest

from callbook.preview import sha256_file
from conftest import REPO

DOCS = REPO / "docs"
SITE = REPO / "site"
ARTIFACT = REPO / "artifacts" / "reorder-call-book.xlsx"


def png_size(path: Path) -> tuple[int, int]:
    raw = path.read_bytes()
    assert raw[:8] == b"\x89PNG\r\n\x1a\n" and raw[12:16] == b"IHDR"
    return struct.unpack(">II", raw[16:24])


def gif_frames(path: Path) -> tuple[tuple[int, int], list[int]]:
    """Logical screen size and the delay of each frame in hundredths of a second,
    found by walking the GIF89a blocks."""
    raw = path.read_bytes()
    assert raw[:6] == b"GIF89a"
    width, height, packed = struct.unpack("<HHB", raw[6:11])
    pos = 13 + (3 * 2 ** ((packed & 7) + 1) if packed & 0x80 else 0)

    def skip_sub_blocks(i):
        while raw[i]:
            i += raw[i] + 1
        return i + 1

    delays, pending = [], None
    while raw[pos] != 0x3B:  # trailer
        if raw[pos] == 0x21:  # extension
            if raw[pos + 1] == 0xF9:  # graphic control: delay for the next image
                pending = struct.unpack("<H", raw[pos + 4:pos + 6])[0]
            pos = skip_sub_blocks(pos + 2)
        elif raw[pos] == 0x2C:  # image descriptor
            local = raw[pos + 9]
            pos += 10 + (3 * 2 ** ((local & 7) + 1) if local & 0x80 else 0)
            pos = skip_sub_blocks(pos + 1)  # LZW minimum code size, then the data
            delays.append(pending)
            pending = None
        else:
            raise AssertionError(f"unexpected GIF block 0x{raw[pos]:02x} at {pos}")
    return (width, height), delays


@pytest.fixture(scope="module")
def record():
    return json.loads((DOCS / "preview-capture.json").read_text(encoding="utf-8"))


@pytest.fixture(scope="module")
def data():
    return json.loads((SITE / "data.json").read_text(encoding="utf-8"))


def test_images_were_taken_of_the_current_page_and_workbook(record, data):
    """If the workbook or the page data changes, these hashes no longer match and the
    images must be captured again."""
    assert record["page"] == "site/index.html"
    assert record["site_data_sha256"] == sha256_file(SITE / "data.json")
    assert record["workbook"] == "artifacts/reorder-call-book.xlsx"
    assert record["workbook_sha256"] == data["workbook_sha256"] == sha256_file(ARTIFACT)


def test_png_and_gif_files_have_the_recorded_size_and_frames(record):
    assert png_size(REPO / record["png"]["file"]) == (1200, 760) == (record["png"]["width"], record["png"]["height"])
    size, delays = gif_frames(REPO / record["gif"]["file"])
    assert size == (1200, 760) == (record["gif"]["width"], record["gif"]["height"])
    assert len(delays) == record["gif"]["frames"] == len(record["frames"]) == 6
    assert delays == [160] * 6 and record["gif"]["frame_ms"] == 1600


def test_readme_embeds_both_images():
    readme = (REPO / "README.md").read_text(encoding="utf-8")
    assert "](docs/preview.png)" in readme and "](docs/preview.gif)" in readme
    assert "docs/call-list.png" not in readme


def test_frames_step_through_the_sections_in_order(record):
    frames = record["frames"]
    assert [f["label"] for f in frames] == [
        "Page as opened", "Call List", "Overdue accounts only", "Summary", "Backtest", "Checks"]
    # Each link brings its own section heading into the 760-pixel viewport.
    for f in frames[1:]:
        section = "Call List" if f["label"] == "Overdue accounts only" else f["label"]
        assert section in f["headings_in_view"]
    scrolls = [f["scroll_y"] for f in frames]
    assert scrolls[0] == 0 and scrolls[1] == scrolls[2] and scrolls[2] < scrolls[3] < scrolls[4] < scrolls[5]


def test_text_in_the_frames_matches_the_page_data(record, data):
    """Worked from data.json: 3,154 scored rows, 775 with flag OVERDUE, their revenue at
    risk summed, and all 14 checks PASS. The overdue switch leaves 50 of the 775 shown."""
    rows = data["call_list"]["rows"]
    overdue = [r for r in rows if r[8] == "OVERDUE"]
    at_risk = sum(r[10] for r in overdue)
    assert (len(rows), len(overdue), round(at_risk, 2)) == (3154, 775, 480186.03)
    totals = f"{len(rows):,} scored accounts; {len(overdue):,} OVERDUE; revenue at risk GBP {at_risk:,.2f}."
    assert totals == "3,154 scored accounts; 775 OVERDUE; revenue at risk GBP 480,186.03."

    frames = record["frames"]
    assert all(f["call_totals"] == totals for f in frames)
    assert all(f["checks_all"] == "All checks: PASS" for f in frames)
    assert all(r[4] == "PASS" for r in data["checks"]["rows"])
    assert [f["call_count"] for f in frames[:3]] == [
        "showing 50 of 3,154 rows, in call order",
        "showing 50 of 3,154 rows, in call order",
        "showing 50 of 775 rows, in call order",
    ]


def load_capture_script():
    spec = importlib.util.spec_from_file_location("capture_preview", REPO / "scripts" / "capture_preview.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_a_fresh_capture_matches_the_committed_record(tmp_path, record):
    """Runs Chromium through Playwright; skipped when either is not installed."""
    pytest.importorskip("playwright.sync_api")
    pytest.importorskip("PIL")
    capture = load_capture_script()
    try:
        fresh = capture.capture(tmp_path)
    except Exception as exc:  # browser binary not downloaded
        if "Executable doesn't exist" in str(exc):
            pytest.skip("Playwright's Chromium is not installed (python -m playwright install chromium)")
        raise
    assert capture.comparable(fresh) == capture.comparable(record)
    assert png_size(tmp_path / "preview.png") == (1200, 760)
    assert len(gif_frames(tmp_path / "preview.gif")[1]) == 6
