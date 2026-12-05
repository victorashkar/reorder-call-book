"""Screenshot and GIF of the committed preview page, taken by headless Chromium.

Playwright opens site/index.html from disk (file://, as a reader would), takes a
screenshot of the top of the page, then clicks through the page's section links
(Call List, Overdue accounts only, Summary, Backtest, Checks) and saves one
viewport frame per step as an animated GIF. Next to the images it writes
docs/preview-capture.json: the SHA-256 of the site/data.json and workbook the
page was made from, the image sizes, and the text the browser showed in each
frame. tests/test_preview_capture.py uses that record to fail when the images are
older than the page or the workbook.

    pip install -e ".[capture]"
    python -m playwright install chromium
    python scripts/capture_preview.py            # writes docs/preview.png, docs/preview.gif
    python scripts/capture_preview.py --check    # capture to a temporary folder and compare
"""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import sys
import tempfile
from pathlib import Path

REPO = Path(__file__).resolve().parent.parent
SITE = REPO / "site"
DOCS = REPO / "docs"
VIEWPORT = {"width": 1200, "height": 760}
FRAME_MS = 1600

# (label, action) in GIF order. An action is ("click", selector) or None for the page as opened.
STEPS = [
    ("Page as opened", None),
    ("Call List", ("click", 'nav a[href="#call-list"]')),
    ("Overdue accounts only", ("click", "#overdue-only")),
    ("Summary", ("click", 'nav a[href="#summary"]')),
    ("Backtest", ("click", 'nav a[href="#backtest"]')),
    ("Checks", ("click", 'nav a[href="#checks"]')),
]

# Text read from the page after each step, recorded so a test can tie the frame to the data.
READ_JS = """() => {
  const t = id => (document.getElementById(id) || {}).textContent || "";
  const inView = Array.from(document.querySelectorAll("h2")).filter(h => {
    const r = h.getBoundingClientRect();
    return r.top >= -1 && r.bottom <= window.innerHeight + 1;
  }).map(h => h.textContent);
  return {
    scroll_y: Math.round(window.scrollY),
    headings_in_view: inView,
    call_totals: t("call-totals"),
    call_count: t("call-count"),
    checks_all: t("checks-all"),
  };
}"""


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def capture(out_dir: Path) -> dict:
    """Write preview.png and preview.gif to out_dir and return the capture record."""
    from PIL import Image
    from playwright.sync_api import sync_playwright

    page_url = (SITE / "index.html").resolve().as_uri()
    frames, record_frames = [], []
    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(viewport=VIEWPORT, device_scale_factor=1, locale="en-GB")
        page.goto(page_url)
        page.wait_for_selector("#checks-table table")
        (out_dir / "preview.png").write_bytes(page.screenshot())
        for label, action in STEPS:
            if action is not None:
                page.click(action[1])
                page.wait_for_timeout(150)
            frames.append(Image.open(io.BytesIO(page.screenshot())).convert("RGB"))
            record_frames.append({"label": label, **page.evaluate(READ_JS)})
        version = browser.version
        browser.close()

    palette = [f.quantize(colors=128, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.NONE)
               for f in frames]
    palette[0].save(out_dir / "preview.gif", save_all=True, append_images=palette[1:],
                    duration=FRAME_MS, loop=0, optimize=True)
    data = json.loads((SITE / "data.json").read_text(encoding="utf-8"))
    return {
        "page": "site/index.html",
        "site_data_sha256": sha256(SITE / "data.json"),
        "workbook": f"artifacts/{data['workbook']}",
        "workbook_sha256": data["workbook_sha256"],
        "browser": f"Chromium {version} (Playwright, headless)",
        "viewport": VIEWPORT,
        "png": {"file": "docs/preview.png", "width": VIEWPORT["width"], "height": VIEWPORT["height"]},
        "gif": {"file": "docs/preview.gif", "width": VIEWPORT["width"], "height": VIEWPORT["height"],
                "frames": len(frames), "frame_ms": FRAME_MS},
        "frames": record_frames,
    }


def comparable(record: dict) -> dict:
    """The parts of a record that must not change between two captures of the same page.
    The browser version and scroll offsets are left out: the offsets depend on the fonts
    installed (Calibri on a Mac, a substitute on Linux), the text and headings do not."""
    out = {k: v for k, v in record.items() if k not in ("browser", "frames")}
    out["frames"] = [{k: v for k, v in f.items() if k != "scroll_y"} for f in record["frames"]]
    return out


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--out", default=str(DOCS), help="folder for preview.png, preview.gif and preview-capture.json")
    ap.add_argument("--check", action="store_true",
                    help="capture to a temporary folder and compare with the committed record; write nothing")
    args = ap.parse_args(argv)

    if args.check:
        with tempfile.TemporaryDirectory() as tmp:
            fresh = capture(Path(tmp))
        committed = json.loads((DOCS / "preview-capture.json").read_text(encoding="utf-8"))
        if comparable(fresh) != comparable(committed):
            print("docs/preview-capture.json is out of date; run scripts/capture_preview.py", file=sys.stderr)
            print(json.dumps(fresh, indent=2), file=sys.stderr)
            return 1
        print("committed preview images match a fresh capture of site/index.html")
        return 0

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    record = capture(out)
    (out / "preview-capture.json").write_text(json.dumps(record, indent=2) + "\n", encoding="utf-8")
    for name in ("preview.png", "preview.gif", "preview-capture.json"):
        print(f"wrote {out / name} ({(out / name).stat().st_size:,} bytes)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
