# SPDX-License-Identifier: Apache-2.0
"""LibreOffice (MPL 2.0, instalowany osobno): stare .doc i .xls z formatowaniem oraz PDF z dokumentu."""

from __future__ import annotations

import io
import os
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path

from xoffice_addon.word import Invalid

TIMEOUT = 120
#: rozpakowany dokument (ochrona przed „bombą zip”)
MAX_UNZIPPED = 100 * 1024 * 1024
MISSING = (
    "Ta operacja wymaga LibreOffice na serwerze XBPM. Administrator zainstaluje go skryptem "
    "scripts/install-libreoffice z paczki X-Office."
)
_PLACES = (
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    "/usr/bin/soffice",
    "/usr/local/bin/soffice",
    "/opt/libreoffice/program/soffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
)
_KEEP_ENV = ("PATH", "PATHEXT", "SYSTEMROOT", "SYSTEMDRIVE", "WINDIR", "TEMP", "TMP", "TMPDIR", "LANG", "LC_ALL")


def find() -> str | None:
    given = os.environ.get("XOFFICE_SOFFICE", "")
    for candidate in (given, shutil.which("soffice"), shutil.which("libreoffice"), *_PLACES):
        if candidate and Path(candidate).is_file():
            return candidate
    return None


def check_size(data: bytes) -> None:
    """Pliki OOXML to ZIP: przed otwarciem sprawdzamy rozmiar po rozpakowaniu."""
    if not data.startswith(b"PK"):
        return
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            total = sum(i.file_size for i in archive.infolist())
    except zipfile.BadZipFile as exc:
        raise Invalid("Plik jest uszkodzony.") from exc
    if total > MAX_UNZIPPED:
        raise Invalid("Dokument po rozpakowaniu jest zbyt duży.")


def convert(data: bytes, suffix: str, target: str) -> bytes:
    """``suffix``: rozszerzenie źródła (``doc``), ``target``: ``docx``, ``xlsx`` albo ``pdf``."""
    soffice = find()
    if soffice is None:
        raise Invalid(MISSING)
    with tempfile.TemporaryDirectory(prefix="xoffice-") as folder:
        work = Path(folder)
        source = work / f"source.{suffix}"
        source.write_bytes(data)
        env = {k: v for k, v in os.environ.items() if k.upper() in _KEEP_ENV}
        # własny profil: równoległe zamiany nie blokują się nawzajem i nie ruszają profilu użytkownika
        env["HOME"] = env["USERPROFILE"] = folder
        command = [
            soffice,
            "--headless",
            "--norestore",
            f"-env:UserInstallation={(work / 'profile').as_uri()}",
            "--convert-to",
            target,
            "--outdir",
            str(work / "out"),
            str(source),
        ]
        try:
            subprocess.run(  # noqa: S603 - stała lista argumentów, plik o nazwie nadanej tutaj
                command, env=env, stdin=subprocess.DEVNULL, capture_output=True, timeout=TIMEOUT, check=False
            )
        except (subprocess.TimeoutExpired, OSError) as exc:
            raise Invalid("LibreOffice nie zamienił pliku.") from exc
        result = work / "out" / f"source.{target}"
        if not result.is_file():
            raise Invalid("LibreOffice nie zamienił pliku (uszkodzony albo zabezpieczony hasłem).")
        return result.read_bytes()
