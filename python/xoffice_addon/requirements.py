# SPDX-License-Identifier: Apache-2.0
"""Czego dodatek potrzebuje na serwerze poza bibliotekami Pythona i instalacja tego z ustawień dodatku.

Polecenie instalacji jest stałe (nic nie pochodzi z żądania), a trasy widzi tylko administrator serwera.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
import threading
from typing import Any

from xoffice_addon import office

TIMEOUT = 1800
MAX_LOG = 4000
DOWNLOAD = "https://www.libreoffice.org/download/"
_LINUX = (
    ("apt-get", ["install", "-y", "libreoffice-writer-nogui", "libreoffice-calc-nogui", "fonts-dejavu", "fonts-liberation"]),
    ("dnf", ["install", "-y", "libreoffice-writer", "libreoffice-calc", "dejavu-sans-fonts", "liberation-fonts"]),
    ("apk", ["add", "libreoffice-writer", "libreoffice-calc", "font-dejavu", "font-liberation"]),
    ("zypper", ["--non-interactive", "install", "libreoffice-writer", "libreoffice-calc", "dejavu-fonts", "liberation-fonts"]),
)


def command() -> list[str] | None:
    """Instalacja bez pytań. ``None``: na tym serwerze trzeba ręcznie."""
    if sys.platform == "win32":
        if not (winget := shutil.which("winget")):
            return None
        return [
            winget, "install", "--id", "TheDocumentFoundation.LibreOffice", "-e", "--scope", "machine", "--silent",
            "--disable-interactivity", "--accept-package-agreements", "--accept-source-agreements",
        ]  # fmt: skip
    if sys.platform == "darwin":
        brew = shutil.which("brew")
        return [brew, "install", "--cask", "libreoffice"] if brew else None
    for manager, args in _LINUX:
        if path := shutil.which(manager):
            if os.geteuid() == 0:  # type: ignore[attr-defined]
                return [path, *args]
            # -n: bez hasła albo od razu błąd, nigdy czekanie na wpisanie
            sudo = shutil.which("sudo")
            return [sudo, "-n", path, *args] if sudo else None
    return None


class Installer:
    """Jedna instalacja naraz, w osobnym wątku: trwa minuty, więc ekran pyta o stan."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self.running = False
        self.failed = False
        self.log = ""

    def start(self) -> bool:
        cmd = command()
        with self._lock:
            if self.running or cmd is None or office.find():
                return False
            self.running, self.failed, self.log = True, False, ""
        threading.Thread(target=self._run, args=(cmd,), daemon=True).start()
        return True

    def _run(self, cmd: list[str]) -> None:
        try:
            done = subprocess.run(  # noqa: S603 - stała lista argumentów
                cmd, stdin=subprocess.DEVNULL, capture_output=True, timeout=TIMEOUT, check=False
            )
            self.log = (done.stdout + done.stderr).decode("utf-8", "replace")[-MAX_LOG:].strip()
        except (subprocess.TimeoutExpired, OSError) as exc:
            self.log = str(exc)[-MAX_LOG:]
        finally:
            # o powodzeniu decyduje to, czy program jest, nie kod wyjścia
            self.failed = office.find() is None
            self.running = False

    def status(self) -> list[dict[str, Any]]:
        installed = office.find() is not None
        cmd = command()
        return [
            {
                "id": "libreoffice",
                "name": "LibreOffice",
                "installed": installed,
                "needed_for": {
                    "pl": "Zamiana na PDF (także po edycji PDF) oraz stare pliki DOC. XLS z formatowaniem i formułami.",
                    "en": "Conversion to PDF (also after editing a PDF) and old DOC files. XLS with formatting and formulas.",
                },
                "installing": self.running,
                "failed": self.failed and not installed,
                "log": self.log if self.failed and not installed else "",
                "can_install": cmd is not None,
                "command": " ".join(cmd) if cmd else "",
                "download": DOWNLOAD,
            }
        ]
