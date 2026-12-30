# SPDX-License-Identifier: Apache-2.0
"""X-Office: dodatek do XBPM z narzędziami do plików Word i Excel. Sam nie ma ekranów ani tras."""

from __future__ import annotations

from pathlib import Path
from typing import Any


def local_commands(host: Any) -> list[dict[str, Any]]:
    """Komendy dla plików leżących na serwerze w ``addons-data/x-office/files``."""
    folder = (Path(host.data_dir) / "files").resolve()
    folder.mkdir(parents=True, exist_ok=True)
    cli = str(Path(__file__).resolve().with_name("cli.py"))
    name = {"name": "name", "description": "Nazwa pliku w katalogu", "pattern": r"\w[\w .,()+=-]{0,150}"}

    def command(key: str, title: str, about: str, args: list[str], params: list[dict[str, Any]]) -> dict[str, Any]:
        return {
            "id": key,
            "name": title,
            "description": f"{about} Katalog na serwerze: {folder}",
            "executable": host.python,
            "args": [cli, str(folder), *args],
            "params": params,
            "timeout_s": 180,
            "max_output_kb": 128,
        }

    to = {"name": "to", "description": "Format docelowy", "choices": ["pdf", "docx", "xlsx"]}
    return [
        command("files", "X-Office: lista plików", "Pliki Word i Excel z katalogu wymiany.", ["files"], []),
        command(
            "read",
            "X-Office: odczyt pliku",
            "Treść pliku Word albo Excel z katalogu wymiany.",
            ["read", "{name}"],
            [name],
        ),
        command(
            "convert",
            "X-Office: zamiana formatu",
            "Zapisuje w katalogu wymiany kopię w innym formacie (wymaga LibreOffice).",
            ["convert", "{name}", "{to}"],
            [name, to],
        ),
    ]


def create(host: Any) -> Any:
    from fastapi import APIRouter

    from xoffice_addon.server import Tools

    if not hasattr(host, "read_file"):
        raise RuntimeError("X-Office wymaga nowszego XBPM (brak Host.read_file).")
    tools = Tools(host)
    router = APIRouter()
    router.mcp_servers = {"catalog": tools.catalog, "tools": tools.tools, "call": tools.call}  # type: ignore[attr-defined]
    router.agent_server = "X-Office"  # type: ignore[attr-defined]
    router.local_commands = local_commands(host)  # type: ignore[attr-defined]
    return router
