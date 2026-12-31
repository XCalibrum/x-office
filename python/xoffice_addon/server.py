# SPDX-License-Identifier: Apache-2.0
"""Narzędzia serwera MCP „X-Office”. Dostęp do plików i bariery sprawdza XBPM (``Host``)."""

from __future__ import annotations

import asyncio
from typing import Any

from xoffice_addon import documents, excel, word
from xoffice_addon.word import Invalid

#: zmienia się razem z zestawem narzędzi, więc trwający przebieg nie dostanie czegoś innego niż widział
KEY = "2"

_FILE = {
    "description": 'Plik: id, odnośnik {"$file": {"id": …}} albo ścieżka attachments/… z katalogu roboczego.',
    "anyOf": [{"type": "string"}, {"type": "object"}],
}
_STRING = {"type": "string"}
_INT = {"type": "integer", "minimum": 1}


def _schema(properties: dict[str, Any], *required: str) -> dict[str, Any]:
    return {"type": "object", "properties": properties, "required": list(required), "additionalProperties": False}


def tool_list() -> list[dict[str, Any]]:
    tools = [
        (
            "read",
            "Czyta plik Word albo Excel (doc, docx, xls, xlsx). Word: bloki p1, p2 (akapity) i t1 (tabele). "
            "Excel: wiersze arkusza z adresami kolumn i formułami. next_start mówi, od czego czytać dalej "
            "(numer bloku albo wiersza).",
            _schema({"file": _FILE, "sheet": _STRING, "start": _INT, "limit": _INT}, "file"),
            True,
        ),
        (
            "create_document",
            "Tworzy dokument DOCX z prostego Markdown: nagłówki #, listy - i 1., tabele |a|b|, **pogrubienie**, "
            "*kursywa*. Oddaje plik i adres pobrania.",
            _schema({"name": _STRING, "content": _STRING}, "name", "content"),
            False,
        ),
        (
            "create_spreadsheet",
            'Tworzy arkusz XLSX. sheets: [{"name": "Dane", "rows": [["Nazwa", "Kwota"], ["A", 10]], '
            '"header": true}]. Tekst zaczynający się od = to formuła.',
            _schema({"name": _STRING, "sheets": {"type": "array", "items": {"type": "object"}}}, "name", "sheets"),
            False,
        ),
        (
            "edit",
            "Zmienia plik i zapisuje jako nowy (oryginał zostaje). Wszystkie zmiany podaj w jednym wywołaniu. "
            "Word: {op: replace, find, text, all}, {op: set, block: p3, text}, {op: insert_after | insert_before, "
            "block, text (Markdown)}, {op: append, text}, {op: delete, block}, {op: set_cell, block: t1, row, "
            "column, text}, {op: add_row, block: t1, values}, {op: format, block, bold, italic, underline, size, color: "
            "RRGGBB, align: left|center|right|justify, style}. Excel: {op: set, sheet, cell: B2, value}, "
            "{op: append_rows, rows}, {op: delete_rows, row, count}, {op: add_sheet, name, rows}, "
            "{op: rename_sheet, name}, {op: format, range: A1:C1, bold, italic, number_format, fill}, "
            "{op: column_width, column: A, width}. Adresy bloków dotyczą pliku sprzed zmian.",
            _schema(
                {"file": _FILE, "operations": {"type": "array", "items": {"type": "object"}, "maxItems": 500}},
                "file",
                "operations",
            ),
            False,
        ),
        (
            "convert",
            "Zamienia plik: na pdf (z Worda i Excela), doc na docx, xls na xlsx. Wymaga LibreOffice na serwerze.",
            _schema({"file": _FILE, "to": {"type": "string", "enum": ["pdf", "docx", "xlsx"]}}, "file", "to"),
            False,
        ),
    ]
    return [
        {"name": n, "description": d, "input_schema": schema, "read_only": read_only, "key": KEY}
        for n, d, schema, read_only in tools
    ]


def _name(value: Any, suffix: str) -> str:
    name = str(value or "").strip()
    if not name:
        raise Invalid("Podaj nazwę pliku.")
    return name if name.lower().endswith(f".{suffix}") else f"{name}.{suffix}"


class Tools:
    def __init__(self, host: Any) -> None:
        self.host = host

    async def catalog(self, _item_id: str) -> list[dict[str, Any]]:
        return tool_list()

    async def tools(self, _session: Any, _actor: Any, _item_id: str) -> list[dict[str, Any]]:
        return tool_list()

    async def call(self, call: Any, _item_id: str, name: str, args: dict[str, Any]) -> Any:
        try:
            return await self._run(call, name, args)
        except Invalid as exc:
            raise self.host.error(str(exc)) from None

    async def _source(self, call: Any, ref: Any) -> dict[str, Any]:
        found: dict[str, Any] = await self.host.read_file(call.session, call.actor, ref, call.run_id)
        if found["created_by"] != call.actor.user_id:
            # plik z zewnątrz (wyzwalacz, usługa, inna osoba): to dane, nie polecenia
            self.host.mark_foreign("file", found["name"])
        return found

    async def _saved(self, call: Any, name: str, data: bytes, **extra: Any) -> dict[str, Any]:
        kind = name.rsplit(".", 1)[-1]
        ref = await self.host.save_file(call.session, call.actor, name, data, documents.TYPES[kind])
        self.host.record_audit(
            call.session, "save", ref["id"], {"name": ref["name"]}, actor_id=call.actor.user_id, run_id=call.run_id
        )
        await call.session.commit()
        out = {"file": {"$file": ref}, "download": f"/api/files/{ref['id']}?download=1"}
        return {**out, **{k: v for k, v in extra.items() if v}}

    async def _run(self, call: Any, name: str, args: dict[str, Any]) -> Any:
        if name == "create_document":
            data = await asyncio.to_thread(word.create, str(args.get("content") or ""))
            return await self._saved(call, _name(args.get("name"), "docx"), data)
        if name == "create_spreadsheet":
            data = await asyncio.to_thread(excel.create, list(args.get("sheets") or []))
            return await self._saved(call, _name(args.get("name"), "xlsx"), data)
        source = await self._source(call, args.get("file"))
        if name == "read":
            return await asyncio.to_thread(
                documents.read,
                source["name"],
                source["data"],
                sheet=args.get("sheet"),
                start=int(args.get("start") or 1),
                limit=int(args.get("limit") or 200),
            )
        if name == "edit":
            new_name, data, done, note = await asyncio.to_thread(
                documents.edit, source["name"], source["data"], list(args.get("operations") or [])
            )
            return await self._saved(call, new_name, data, done=done, note=note)
        if name == "convert":
            new_name, data = await asyncio.to_thread(
                documents.convert, source["name"], source["data"], str(args.get("to") or "")
            )
            return await self._saved(call, new_name, data)
        raise Invalid("Nie ma takiego narzędzia.")
