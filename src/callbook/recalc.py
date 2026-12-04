"""Recalculate a workbook's formulas with LibreOffice in headless mode.

openpyxl writes formulas but cannot evaluate them. To test that the formulas
give the right answers, LibreOffice opens the file, recalculates every formula
and saves a copy whose cells hold the computed values, which openpyxl then reads.
LibreOffice is free; XLOOKUP needs version 24.8 or newer.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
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
