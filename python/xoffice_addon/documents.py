# SPDX-License-Identifier: Apache-2.0
"""Rozpoznanie pliku i działania na nim, wspólne dla narzędzi agentów i komend lokalnych."""

from __future__ import annotations

import io
import zipfile
from pathlib import PurePosixPath
from typing import Any

from xoffice_addon import excel, office, word
from xoffice_addon.word import Invalid

TYPES = {
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "xlsm": "application/vnd.ms-excel.sheet.macroEnabled.12",
    "pdf": "application/pdf",
}
_OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def kind_of(name: str, data: bytes) -> str:
    """O rodzaju decyduje treść, rozszerzenie rozstrzyga tylko między starymi formatami i makrami."""
    suffix = PurePosixPath(name.replace("\\", "/")).suffix.lower().lstrip(".")
    if data.startswith(_OLE):
        return "xls" if suffix.startswith("xls") else "doc"
    if data.startswith(b"PK"):
        office.check_size(data)
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as archive:
                names = set(archive.namelist())
        except zipfile.BadZipFile as exc:
            raise Invalid("Plik jest uszkodzony.") from exc
        if "word/document.xml" in names:
            return "docx"
        if "xl/workbook.xml" in names:
            return "xlsm" if "xl/vbaProject.bin" in names else "xlsx"
    raise Invalid("X-Office obsługuje pliki DOC, DOCX, XLS i XLSX. PDF czyta X-Reader, a jego to_docx robi z niego DOCX do edycji.")


def renamed(name: str, suffix: str) -> str:
    stem = PurePosixPath(name.replace("\\", "/")).stem or "plik"
    return f"{stem}.{suffix}"


def modern(name: str, data: bytes) -> tuple[str, bytes, str]:
    """``(rodzaj, bajty, uwaga)`` w nowym formacie, na którym da się pracować."""
    kind = kind_of(name, data)
    if kind == "doc":
        return "docx", office.convert(data, "doc", "docx"), "Plik DOC zamieniony na DOCX."
    if kind == "xls":
        if office.find():
            return "xlsx", office.convert(data, "xls", "xlsx"), "Plik XLS zamieniony na XLSX."
        return "xlsx", excel.xls_to_xlsx(data), "Plik XLS zamieniony na XLSX bez formatowania i formuł."
    return kind, data, ""


def read(name: str, data: bytes, *, sheet: Any = None, start: int = 1, limit: int = 200) -> dict[str, Any]:
    kind = kind_of(name, data)
    if kind == "docx":
        return word.read(data, start)
    if kind == "doc":
        return {**word.read(office.convert(data, "doc", "docx"), start), "kind": "doc"}
    if kind == "xls":
        return excel.read_xls(data, sheet, start, limit)
    return excel.read(data, sheet, start, limit)


def edit(name: str, data: bytes, operations: list[dict[str, Any]]) -> tuple[str, bytes, list[str], str]:
    """``(nazwa, bajty, wykonane, uwaga)``. Oryginał zostaje, powstaje nowy plik."""
    if not operations:
        raise Invalid("Podaj listę „operations”.")
    kind, data, note = modern(name, data)
    if kind == "docx":
        out, done = word.edit(data, operations)
    else:
        out, done = excel.edit(data, operations, macros=kind == "xlsm")
        note = f"{note} Wykresy i obrazy ze źródłowego arkusza mogą nie przejść do nowego pliku.".strip()
    return renamed(name, kind), out, done, note


def convert(name: str, data: bytes, target: str) -> tuple[str, bytes]:
    kind = kind_of(name, data)
    if target not in ("pdf", "docx", "xlsx"):
        raise Invalid("Format docelowy to pdf, docx albo xlsx.")
    word_like = kind in ("doc", "docx")
    if (target == "docx" and not word_like) or (target == "xlsx" and word_like):
        raise Invalid("Dokumentu nie zamienisz na arkusz ani arkusza na dokument.")
    if target == kind:
        raise Invalid("Plik już ma ten format.")
    if target == "xlsx" and kind == "xls" and not office.find():
        return renamed(name, "xlsx"), excel.xls_to_xlsx(data)
    return renamed(name, target), office.convert(data, kind, target)
