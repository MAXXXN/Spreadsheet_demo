"""LibreOffice recalculation helpers."""

import shutil
import subprocess
from pathlib import Path


def find_soffice() -> str:
    """Locate a LibreOffice executable."""
    for candidate in ("soffice", "libreoffice"):
        path = shutil.which(candidate)
        if path:
            return path
    mac_path = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    if mac_path.exists():
        return str(mac_path)
    raise FileNotFoundError("LibreOffice executable not found.")


def recalculate_workbook(path: Path, soffice: str | None = None) -> None:
    """Force recalculation of an xlsx workbook in place."""
    executable = soffice or find_soffice()
    subprocess.run(
        [
            executable,
            "--headless",
            "--convert-to",
            "xlsx:Calc MS Excel 2007 XML",
            "--outdir",
            str(path.parent),
            str(path),
        ],
        check=True,
        timeout=180,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )

