# SPDX-License-Identifier: Apache-2.0
"""Wymagania serwera: trasy i instalacja z podmienionym poleceniem (nic się naprawdę nie instaluje)."""

from __future__ import annotations

import sys
import time
from pathlib import Path
from types import SimpleNamespace
from typing import Any

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "python"))

from xoffice_addon import office, requirement_routes, requirements


def wait(installer: requirements.Installer) -> None:
    for _ in range(200):
        if not installer.running:
            return
        time.sleep(0.05)
    raise AssertionError("instalacja nie skończyła się")


def test_failed_and_successful_install(monkeypatch: pytest.MonkeyPatch) -> None:
    found: list[str | None] = [None]
    monkeypatch.setattr(office, "find", lambda: found[0])
    monkeypatch.setattr(requirements, "command", lambda: [sys.executable, "-c", "print('brak praw')"])
    installer = requirements.Installer()
    assert installer.start()
    wait(installer)
    [item] = installer.status()
    assert item["failed"] and "brak praw" in item["log"] and not item["installed"]
    assert installer.start()
    wait(installer)
    found[0] = "soffice"
    assert installer.status()[0]["installed"] and not installer.status()[0]["failed"]
    assert not installer.start()


def test_routes(monkeypatch: pytest.MonkeyPatch) -> None:
    fastapi = pytest.importorskip("fastapi")
    from fastapi.testclient import TestClient

    monkeypatch.setattr(office, "find", lambda: None)
    monkeypatch.setattr(requirements, "command", lambda: [sys.executable, "-c", "pass"])
    audit: list[str] = []

    class Session:
        async def commit(self) -> None:
            pass

    def admin() -> Any:
        return SimpleNamespace(user_id="u1")

    host = SimpleNamespace(admin=admin, db_session=Session, record_audit=lambda _s, action, *a, **k: audit.append(action))
    router = fastapi.APIRouter()
    requirement_routes(router, host)
    app = fastapi.FastAPI()
    app.include_router(router)
    client = TestClient(app)
    assert client.get("/requirements").json()[0]["installed"] is False
    assert client.post("/requirements/libreoffice/install").status_code == 200
    assert audit == ["install"]
