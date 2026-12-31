# SPDX-License-Identifier: Apache-2.0
"""X-Office: dodatek do XBPM z narzędziami do plików Word i Excel. Ekran ma tylko w ustawieniach: wymagania serwera."""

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


def requirement_routes(router: Any, host: Any) -> None:
    """``/api/x/x-office/requirements``: stan i instalacja programów, tylko dla administratora serwera."""
    from fastapi import Depends

    from xoffice_addon.requirements import Installer

    installer = Installer()
    admin = Depends(host.admin)
    session = Depends(host.db_session)

    @router.get("/requirements")
    async def requirements(_actor: Any = admin) -> list[dict[str, Any]]:
        return installer.status()

    @router.post("/requirements/libreoffice/install")
    async def install(actor: Any = admin, s: Any = session) -> list[dict[str, Any]]:
        if installer.start():
            host.record_audit(s, "install", "libreoffice", {}, actor_id=actor.user_id)
            await s.commit()
        return installer.status()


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
    requirement_routes(router, host)
    return router
