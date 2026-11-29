"""Formula recalculation through headless LibreOffice.

openpyxl writes formulas but never computes them. To validate reference
formulas, grade submissions without cached values, or screenshot computed
sheets, round-trip the file through LibreOffice which recalculates on load.

Caveat: LibreOffice lags Excel on newest functions (LAMBDA, LET (<24.8),
some dynamic-array helpers). Keep cross-check formulas to the common subset
or mark them ``excel_only`` in your own tests.
"""
from __future__ import annotations

import os
import shutil
import subprocess
import tempfile
from pathlib import Path


def soffice() -> str:
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        raise RuntimeError("LibreOffice (soffice) not found on PATH")
    return exe


def convert(src: str | Path, fmt: str, outdir: str | Path, timeout: int = 180) -> Path:
    """soffice --convert-to <fmt>; returns the output path. Uses a throwaway profile
    so parallel/CI runs never collide on the user profile lock."""
    src, outdir = Path(src).resolve(), Path(outdir).resolve()
    outdir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as prof:
        cmd = [soffice(), f"-env:UserInstallation=file://{prof}", "--headless", "--norestore",
               "--convert-to", fmt, "--outdir", str(outdir), str(src)]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout,
                             env={**os.environ, "HOME": prof})
    ext = fmt.split(":")[0]
    out = outdir / f"{src.stem}.{ext}"
    if not out.exists():
        raise RuntimeError(f"conversion failed: {res.stdout}\n{res.stderr}")
    return out


def recalculate(src: str | Path, dest: str | Path | None = None) -> Path:
    """Return a copy of ``src`` whose formula cells carry freshly computed cached values
    (so ``openpyxl.load_workbook(data_only=True)`` can read them)."""
    src = Path(src)
    with tempfile.TemporaryDirectory() as tmp:
        out = convert(src, "xlsx:Calc MS Excel 2007 XML", tmp)
        dest = Path(dest) if dest else src.with_name(src.stem + ".recalc.xlsx")
        shutil.move(str(out), dest)
    return dest
