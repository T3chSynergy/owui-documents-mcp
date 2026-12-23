"""Calculating formulas with LibreOffice, so that new files show results in previews and errors are noticed."""

from __future__ import annotations

import io
import logging
import subprocess
import tempfile
import threading
from pathlib import Path
from typing import Any

import openpyxl

log = logging.getLogger(__name__)
_ONE_AT_A_TIME = threading.Semaphore(2)


def calculate(data: bytes, soffice: str, timeout: int) -> dict[tuple[str, str], Any] | None:
    """Results by (sheet, cell), or None if the calculation did not work."""
    with _ONE_AT_A_TIME, tempfile.TemporaryDirectory(prefix="recalc-") as folder:
        source, target = Path(folder, "in.xlsx"), Path(folder, "out")
        source.write_bytes(data)
        command = [
            soffice, f"-env:UserInstallation=file://{folder}/profile", "--headless", "--norestore",
            "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(target), str(source),
        ]  # fmt: skip
        try:
            subprocess.run(command, check=True, capture_output=True, timeout=timeout)  # noqa: S603
            result = (target / "in.xlsx").read_bytes()
        except (subprocess.SubprocessError, OSError) as error:
            log.warning("LibreOffice could not calculate a workbook: %s", type(error).__name__)
            return None
    book = openpyxl.load_workbook(io.BytesIO(result), data_only=True, read_only=True)
    return {
        (sheet.title, cell.coordinate): cell.value
        for sheet in book.worksheets
        for row in sheet.iter_rows()
        for cell in row
        if cell.value is not None
    }
