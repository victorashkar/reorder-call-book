"""Recalculate a workbook's formulas with LibreOffice in headless mode.

openpyxl writes formulas but cannot evaluate them. To test that the formulas
give the right answers, LibreOffice opens the file, recalculates every formula
and saves a copy whose cells hold the computed values, which openpyxl then reads.
LibreOffice is free; XLOOKUP needs version 24.8 or newer.
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path


def find_soffice() -> str | None:
    env = os.environ.get("SOFFICE")
    if env and Path(env).exists():
        return env
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    return None


def recalculate(xlsx: Path, out_dir: Path, soffice: str | None = None, timeout: int = 180) -> Path:
    """Write a recalculated copy of `xlsx` into `out_dir` and return its path."""
    soffice = soffice or find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice not found: install it or set SOFFICE to the soffice binary")
    out_dir.mkdir(parents=True, exist_ok=True)
    # A throwaway profile keeps runs independent and leaves the user's profile alone.
    with tempfile.TemporaryDirectory(prefix="lo-profile-") as profile:
        cmd = [
            soffice,
            f"-env:UserInstallation={Path(profile).as_uri()}",
            "--headless", "--norestore", "--nolockcheck",
            "--convert-to", "xlsx:Calc MS Excel 2007 XML",
            "--outdir", str(out_dir),
            str(xlsx),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    out = out_dir / (xlsx.stem + ".xlsx")
    if proc.returncode != 0 or not out.exists():
        raise RuntimeError(f"LibreOffice failed ({proc.returncode}): {proc.stdout}\n{proc.stderr}")
    return out


def _only_sheet_visible(xlsx: Path, sheet: str, out: Path) -> None:
    """Copy `xlsx` with every sheet but `sheet` hidden and `sheet` active.

    LibreOffice's image export draws the first printed page, and hidden sheets
    are not printed, so this makes page 1 the wanted sheet. Hidden sheets still
    calculate, so charts that read them keep their data. Only workbook.xml and
    the sheets' tabSelected flags change; every other part is copied byte for byte.
    """
    with zipfile.ZipFile(xlsx) as src:
        book = src.read("xl/workbook.xml").decode("utf-8")
        tags = re.findall(r"<sheet [^>]*/>", book)
        names = [re.search(r'name="([^"]*)"', t).group(1) for t in tags]
        if sheet not in names:
            raise ValueError(f"no sheet named {sheet!r} in {xlsx}")
        for tag, name in zip(tags, names):
            new = re.sub(r'\s+state="[^"]*"', "", tag)
            if name != sheet:
                new = new.replace("<sheet ", '<sheet state="hidden" ', 1)
            book = book.replace(tag, new, 1)
        index = names.index(sheet)
        view = re.search(r"<workbookView\b[^>]*>", book).group(0)
        new_view = re.sub(r'\s+(activeTab|firstSheet)="\d+"', "", view).replace(
            "<workbookView", f'<workbookView activeTab="{index}" firstSheet="{index}"', 1)
        book = book.replace(view, new_view, 1)
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
            for item in src.infolist():
                data = src.read(item.filename)
                if item.filename == "xl/workbook.xml":
                    data = book.encode("utf-8")
                elif item.filename.startswith("xl/worksheets/sheet"):
                    data = re.sub(rb'\s+tabSelected="(1|true)"', b"", data)
                dst.writestr(item, data)


def export_sheet_png(xlsx: Path, sheet: str, out_png: Path, soffice: str | None = None,
                     timeout: int = 180) -> Path:
    """Render the first page of one sheet to PNG with LibreOffice, after recalculating."""
    soffice = soffice or find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice not found: install it or set SOFFICE to the soffice binary")
    out_png.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="lo-png-") as tmp:
        tmp = Path(tmp)
        copy = tmp / (out_png.stem + ".xlsx")
        _only_sheet_visible(xlsx, sheet, copy)
        cmd = [
            soffice,
            f"-env:UserInstallation={(tmp / 'profile').as_uri()}",
            "--headless", "--norestore", "--nolockcheck",
            "--convert-to", "png:calc_png_Export",
            "--outdir", str(tmp / "out"),
            str(copy),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        made = tmp / "out" / (copy.stem + ".png")
        if proc.returncode != 0 or not made.exists():
            raise RuntimeError(f"LibreOffice failed ({proc.returncode}): {proc.stdout}\n{proc.stderr}")
        shutil.copyfile(made, out_png)
    return out_png
