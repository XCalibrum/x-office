# SPDX-License-Identifier: Apache-2.0
"""Komendy lokalne: pliki z jednego katalogu na serwerze (``files``, ``read``, ``convert``).

``python cli.py <katalog> files | read <nazwa> | convert <nazwa> <pdf|docx|xlsx>``. Nazwa to sam plik w katalogu,
bez ścieżek, więc komenda nie sięga nigdzie indziej.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
#: XBPM trzyma skompilowane biblioteki poza katalogiem dodatku i zapisuje ich położenie w ``site.txt``
_aside = ROOT / "site.txt"
SITE = ROOT.parent / ".sites" / ROOT.name / _aside.read_text("utf-8").strip() if _aside.is_file() else ROOT / "site"
sys.path += [str(ROOT / "python"), str(SITE)]

from xoffice_addon import documents  # noqa: E402
from xoffice_addon.word import Invalid  # noqa: E402

MAX_BYTES = 10 * 1024 * 1024


def inside(folder: Path, name: str) -> Path:
    target = (folder / name).resolve()
    if target.parent != folder.resolve() or not target.is_file():
        raise Invalid(f"Nie ma pliku „{name}” w katalogu {folder}.")
    if target.stat().st_size > MAX_BYTES:
        raise Invalid("Plik jest zbyt duży.")
    return target


def run(argv: list[str]) -> str:
    folder, action, *rest = Path(argv[0]), *argv[1:]
    folder.mkdir(parents=True, exist_ok=True)
    if action == "files":
        names = sorted(p.name for p in folder.iterdir() if p.is_file())
        return "\n".join(names) if names else f"Katalog {folder} jest pusty."
    source = inside(folder, rest[0])
    if action == "read":
        return json.dumps(documents.read(source.name, source.read_bytes()), ensure_ascii=False)
    name, data = documents.convert(source.name, source.read_bytes(), rest[1])
    target = folder / name
    if target.exists():
        raise Invalid(f"Plik „{name}” już jest w katalogu.")
    target.write_bytes(data)
    return f"Zapisano {target}"


def main() -> int:
    sys.stdout.reconfigure(encoding="utf-8")  # type: ignore[union-attr]
    try:
        print(run(sys.argv[1:]))
    except Invalid as exc:
        print(exc)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
