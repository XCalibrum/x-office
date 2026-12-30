# SPDX-License-Identifier: Apache-2.0
"""Excel: odczyt .xlsx i .xls, tworzenie i edycja .xlsx. Formuły zostają formułami, liczy je arkusz."""

from __future__ import annotations

import datetime as dt
import io
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter

from xoffice_addon.word import Invalid

MAX_ROWS = 500
MAX_CHARS = 60_000
MAX_CELLS = 200_000


def _value(value: Any) -> Any:
    if isinstance(value, dt.datetime):
        return value.date().isoformat() if value.time() == dt.time() else value.isoformat(" ")
    if isinstance(value, (dt.date, dt.time)):
        return value.isoformat()
    if value is None or isinstance(value, (bool, int, float, str)):
        return value
    return str(value)


def load(data: bytes, macros: bool = False, values: bool = False) -> Any:
    try:
        return openpyxl.load_workbook(io.BytesIO(data), keep_vba=macros, data_only=values)
    except Exception as exc:
        raise Invalid("Plik XLSX jest uszkodzony albo to nie jest arkusz Excel.") from exc


def dump(book: Any) -> bytes:
    out = io.BytesIO()
    book.save(out)
    return out.getvalue()


def _sheet(book: Any, name: Any) -> Any:
    if not name:
        return book.worksheets[0]
    if str(name) not in book.sheetnames:
        raise Invalid(f"Nie ma arkusza „{name}”. Są: {', '.join(book.sheetnames)}.")
    return book[str(name)]


def _page(sheets: list[str], name: str, size: tuple[int, int], rows: Any, start: int, limit: int) -> dict[str, Any]:
    out: list[dict[str, Any]] = []
    chars = 0
    following = None
    for number, cells in rows:
        filled = {get_column_letter(c): v for c, v in cells if v not in (None, "")}
        if not filled:
            continue
        chars += len(str(filled))
        if len(out) >= limit or (chars > MAX_CHARS and out):
            following = number
            break
        out.append({"row": number, "cells": filled})
    result = {"sheets": sheets, "sheet": name, "max_row": size[0], "max_column": size[1], "rows": out}
    if following:
        result["next_start"] = following
    return result


def read(data: bytes, sheet: Any = None, start: int = 1, limit: int = 200) -> dict[str, Any]:
    book = load(data)
    cached = load(data, values=True)
    ws = _sheet(book, sheet)
    other = cached[ws.title]
    start, limit = max(1, start), max(1, min(limit, MAX_ROWS))

    def cell(row: int, column: int, value: Any) -> Any:
        if isinstance(value, str) and value.startswith("="):
            computed = _value(other.cell(row, column).value)
            return {"formula": value, "value": computed} if computed is not None else {"formula": value}
        return _value(value)

    rows = (
        (number, [(c, cell(number, c, v)) for c, v in enumerate(values, 1)])
        for number, values in enumerate(ws.iter_rows(min_row=start, values_only=True), start)
    )
    return {"kind": "xlsx", **_page(book.sheetnames, ws.title, (ws.max_row, ws.max_column), rows, start, limit)}


# ------------------------------------------------------------ stary format .xls


def _xls_book(data: bytes) -> Any:
    import xlrd

    try:
        return xlrd.open_workbook(file_contents=data)
    except Exception as exc:
        raise Invalid("Plik XLS jest uszkodzony, zabezpieczony hasłem albo to nie jest arkusz Excel.") from exc


def _xls_value(book: Any, cell: Any) -> Any:
    import xlrd

    if cell.ctype == xlrd.XL_CELL_DATE:
        return _value(xlrd.xldate_as_datetime(cell.value, book.datemode))
    if cell.ctype == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value)
    if cell.ctype == xlrd.XL_CELL_ERROR:
        return "#ERROR"
    if cell.ctype == xlrd.XL_CELL_NUMBER and cell.value == int(cell.value):
        return int(cell.value)
    return cell.value


def read_xls(data: bytes, sheet: Any = None, start: int = 1, limit: int = 200) -> dict[str, Any]:
    book = _xls_book(data)
    names = book.sheet_names()
    if sheet and str(sheet) not in names:
        raise Invalid(f"Nie ma arkusza „{sheet}”. Są: {', '.join(names)}.")
    ws = book.sheet_by_name(str(sheet) if sheet else names[0])
    start, limit = max(1, start), max(1, min(limit, MAX_ROWS))
    rows = (
        (i + 1, [(c + 1, _xls_value(book, ws.cell(i, c))) for c in range(ws.ncols)]) for i in range(start - 1, ws.nrows)
    )
    return {"kind": "xls", **_page(names, ws.name, (ws.nrows, ws.ncols), rows, start, limit)}


def xls_to_xlsx(data: bytes) -> bytes:
    """Same wartości (bez formatów i formuł). Z formatami robi to LibreOffice."""
    source = _xls_book(data)
    book = openpyxl.Workbook()
    book.remove(book.active)
    total = 0
    for ws in source.sheets():
        target = book.create_sheet(ws.name[:31])
        total += ws.nrows * ws.ncols
        if total > MAX_CELLS:
            raise Invalid("Arkusz jest zbyt duży do zamiany bez LibreOffice.")
        for r in range(ws.nrows):
            for c in range(ws.ncols):
                value = _xls_value(source, ws.cell(r, c))
                if value != "":
                    target.cell(r + 1, c + 1, value)
    return dump(book)


# ------------------------------------------------------------ tworzenie i edycja


def _put(ws: Any, ref: str, value: Any) -> None:
    if value is not None and not isinstance(value, (bool, int, float, str)):
        raise Invalid("Wartość komórki to tekst, liczba, prawda/fałsz albo null.")
    try:
        ws[ref] = value
    except Exception as exc:
        raise Invalid(
            f"Nie mogę zapisać komórki „{ref}” (zły adres, komórka scalona albo niedozwolone znaki)."
        ) from exc


def _rows(value: Any) -> list[list[Any]]:
    if not isinstance(value, list) or not all(isinstance(r, list) for r in value):
        raise Invalid("„rows” to lista wierszy, a każdy wiersz to lista wartości.")
    if sum(len(r) for r in value) > MAX_CELLS:
        raise Invalid("Za dużo komórek naraz.")
    return value


def _append(ws: Any, rows: list[list[Any]]) -> None:
    start = ws.max_row + 1 if ws.max_row > 1 or any(c.value is not None for c in ws[1]) else 1
    for r, row in enumerate(rows, start):
        for c, value in enumerate(row, 1):
            _put(ws, f"{get_column_letter(c)}{r}", value)


def create(sheets: list[dict[str, Any]]) -> bytes:
    if not sheets:
        raise Invalid("Podaj co najmniej jeden arkusz.")
    book = openpyxl.Workbook()
    book.remove(book.active)
    for i, spec in enumerate(sheets, 1):
        ws = book.create_sheet(str(spec.get("name") or f"Arkusz{i}")[:31])
        rows = _rows(spec.get("rows") or [])
        _append(ws, rows)
        if rows and spec.get("header", True) is not False:
            for cell in ws[1]:
                cell.font = Font(bold=True)
            ws.freeze_panes = "A2"
        for index in range(1, ws.max_column + 1):
            longest = max((len(str(r[index - 1])) for r in rows if len(r) >= index), default=8)
            ws.column_dimensions[get_column_letter(index)].width = min(max(longest + 2, 8), 60)
    return dump(book)


def _area(ws: Any, ref: str) -> list[Any]:
    try:
        found = ws[ref]
    except Exception as exc:
        raise Invalid(f"Zły zakres „{ref}” (np. A1:D1).") from exc
    if not isinstance(found, tuple):
        return [found]
    cells = [c for item in found for c in (item if isinstance(item, tuple) else (item,))]
    if len(cells) > MAX_CELLS:
        raise Invalid("Za duży zakres.")
    return cells


def _format(ws: Any, op: dict[str, Any]) -> None:
    for cell in _area(ws, str(op.get("range") or "")):
        if "bold" in op or "italic" in op:
            font = cell.font.copy(bold=op.get("bold", cell.font.bold), italic=op.get("italic", cell.font.italic))
            cell.font = font
        if op.get("number_format"):
            cell.number_format = str(op["number_format"])
        if op.get("fill"):
            color = str(op["fill"]).lstrip("#")
            try:
                cell.fill = PatternFill("solid", fgColor=color)
            except ValueError as exc:
                raise Invalid("Kolor podaj jako RRGGBB, np. FFF2CC.") from exc


def edit(data: bytes, operations: list[dict[str, Any]], macros: bool = False) -> tuple[bytes, list[str]]:
    book = load(data, macros=macros)
    done: list[str] = []
    for number, op in enumerate(operations, 1):
        kind = str(op.get("op", ""))
        try:
            if kind == "add_sheet":
                name = str(op.get("name") or "")[:31]
                if not name or name in book.sheetnames:
                    raise Invalid("Podaj nazwę nowego arkusza, której jeszcze nie ma.")
                _append(book.create_sheet(name), _rows(op.get("rows") or []))
                done.append(kind)
                continue
            ws = _sheet(book, op.get("sheet"))
            if kind == "set":
                _put(ws, str(op.get("cell") or ""), op.get("value"))
            elif kind == "append_rows":
                _append(ws, _rows(op.get("rows")))
            elif kind == "delete_rows":
                row, count = int(op.get("row") or 0), int(op.get("count") or 1)
                if row < 1 or count < 1:
                    raise Invalid("Podaj „row” (od 1) i „count”.")
                ws.delete_rows(row, count)
            elif kind == "rename_sheet":
                name = str(op.get("name") or "")[:31]
                if not name or name in book.sheetnames:
                    raise Invalid("Podaj nazwę, której jeszcze nie ma.")
                ws.title = name
            elif kind == "format":
                _format(ws, op)
            elif kind == "column_width":
                letter = str(op.get("column") or "").upper()
                column_index_from_string(letter)
                ws.column_dimensions[letter].width = float(op.get("width") or 12)
            else:
                raise Invalid(f"Nieznana operacja „{kind}”.")
        except Invalid as exc:
            raise Invalid(f"Operacja {number}: {exc}") from None
        except (ValueError, TypeError) as exc:
            raise Invalid(f"Operacja {number}: niepoprawne dane.") from exc
        done.append(kind)
    return dump(book), done
