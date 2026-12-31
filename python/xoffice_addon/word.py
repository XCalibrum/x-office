# SPDX-License-Identifier: Apache-2.0
"""Word (.docx): odczyt z adresami bloków (``p3``, ``t1``), tworzenie z prostego Markdown i edycja."""

from __future__ import annotations

import copy
import io
import re
from typing import Any

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run

MAX_CHARS = 60_000
_INLINE = re.compile(r"(\*\*.+?\*\*|\*[^*\n]+?\*)")


class Invalid(ValueError):
    """Komunikat dla agenta."""


def load(data: bytes) -> Any:
    try:
        return Document(io.BytesIO(data))
    except Exception as exc:
        raise Invalid("Plik DOCX jest uszkodzony albo to nie jest dokument Word.") from exc


def dump(doc: Any) -> bytes:
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def blocks(doc: Any) -> dict[str, Any]:
    """Akapity i tabele treści w kolejności dokumentu."""
    found: dict[str, Any] = {}
    paragraphs = tables = 0
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            paragraphs += 1
            found[f"p{paragraphs}"] = Paragraph(child, doc._body)
        elif child.tag == qn("w:tbl"):
            tables += 1
            found[f"t{tables}"] = Table(child, doc._body)
    return found


def read(data: bytes, start: int = 1) -> dict[str, Any]:
    doc = load(data)
    out: list[dict[str, Any]] = []
    size = 0
    items = list(blocks(doc).items())
    following = None
    for number, (key, block) in enumerate(items, 1):
        if number < start:
            continue
        if isinstance(block, Table):
            entry: dict[str, Any] = {"block": key, "rows": [[c.text for c in r.cells] for r in block.rows]}
            size += sum(len(c) for row in entry["rows"] for c in row)
        else:
            text = block.text
            if not text.strip():
                continue
            entry = {"block": key, "text": text}
            style = block.style.name if block.style is not None else ""
            if style and style != "Normal":
                entry["style"] = style
            size += len(text)
        if size > MAX_CHARS and out:
            following = number
            break
        out.append(entry)
    result: dict[str, Any] = {"kind": "docx", "blocks": out}
    header = [p.text for s in doc.sections for p in s.header.paragraphs if p.text.strip()]
    footer = [p.text for s in doc.sections for p in s.footer.paragraphs if p.text.strip()]
    if header:
        result["header"] = header
    if footer:
        result["footer"] = footer
    if following:
        result["next_start"] = following
    return result


# ------------------------------------------------------------ pisanie


def _runs(paragraph: Any, text: str) -> None:
    for part in _INLINE.split(text):
        if not part:
            continue
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            paragraph.add_run(part[2:-2]).bold = True
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            paragraph.add_run(part[1:-1]).italic = True
        else:
            paragraph.add_run(part)


def _style(doc: Any, name: str) -> str | None:
    """Styl, jeśli dokument go ma (cudze szablony bywają bez list i nagłówków)."""
    try:
        doc.styles[name]
    except KeyError:
        return None
    return name


def _cells(line: str) -> list[str]:
    return [c.strip().replace("\\|", "|") for c in re.split(r"(?<!\\)\|", line.strip().strip("|"))]


def add_markdown(doc: Any, text: str) -> list[Any]:
    """Dopisuje na końcu i oddaje nowe elementy (do przeniesienia w inne miejsce)."""
    added: list[Any] = []
    lines = text.replace("\r", "").split("\n")
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        i += 1
        if not line:
            continue
        if line.startswith("|"):
            rows = [_cells(line)]
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(_cells(lines[i]))
                i += 1
            rows = [r for r in rows if not all(re.fullmatch(r":?-{2,}:?", c) for c in r)]
            if not rows:
                continue
            width = max(len(r) for r in rows)
            table = doc.add_table(rows=len(rows), cols=width)
            if _style(doc, "Table Grid"):
                table.style = "Table Grid"
            for r, row in enumerate(rows):
                for c, value in enumerate(row):
                    _runs(table.cell(r, c).paragraphs[0], value)
            added.append(table._tbl)
            continue
        heading = re.match(r"(#{1,6})\s+(.*)", line)
        bullet = re.match(r"[-*]\s+(.*)", line)
        numbered = re.match(r"\d+[.)]\s+(.*)", line)
        if heading:
            style, line = f"Heading {len(heading.group(1))}", heading.group(2)
        elif bullet:
            style, line = "List Bullet", bullet.group(1)
        elif numbered:
            style, line = "List Number", numbered.group(1)
        else:
            style = ""
        paragraph = doc.add_paragraph(style=_style(doc, style) if style else None)
        _runs(paragraph, line)
        added.append(paragraph._p)
    return added


def create(content: str) -> bytes:
    doc = Document()
    add_markdown(doc, content)
    return dump(doc)


# ------------------------------------------------------------ edycja


def _text_paragraphs(doc: Any) -> list[Any]:
    """Wszystkie elementy ``w:p``: treść, tabele, nagłówki i stopki."""
    roots = [doc.element.body]
    for section in doc.sections:
        for part in (section.header, section.footer):
            if not part.is_linked_to_previous:
                roots.append(part._element)
    return [p for root in roots for p in root.iter(qn("w:p"))]


def _replace_in(paragraph: Any, find: str, new: str, every: bool) -> int:
    """Zamiana także wtedy, gdy szukany tekst jest rozbity na kilka fragmentów. Format daje pierwszy z nich."""
    count = 0
    position = 0
    while True:
        nodes = list(paragraph.iter(qn("w:t")))
        text = "".join(n.text or "" for n in nodes)
        at = text.find(find, position)
        if at < 0:
            return count
        end = at + len(find)
        offset = 0
        placed = False
        for node in nodes:
            value = node.text or ""
            start, stop = offset, offset + len(value)
            offset = stop
            if stop <= at or start >= end:
                continue
            before = value[: max(0, at - start)]
            after = value[max(0, end - start) :] if stop > end else ""
            node.text = before + ("" if placed else new) + after
            node.set(qn("xml:space"), "preserve")
            placed = True
        count += 1
        position = at + len(new)
        if not every:
            return count


def _set_text(paragraph: Any, text: str) -> None:
    """Nowa treść akapitu ze stylem akapitu i formatem pierwszego fragmentu."""
    element = paragraph._p
    first = next(iter(element.iter(qn("w:r"))), None)
    formatting = None if first is None else first.find(qn("w:rPr"))
    for child in list(element):
        if child.tag != qn("w:pPr"):
            element.remove(child)
    run = paragraph.add_run(text)
    if formatting is not None:
        run._r.insert(0, copy.deepcopy(formatting))


ALIGN = {"left": 0, "center": 1, "right": 2, "justify": 3}


def _format(doc: Any, block: Any, op: dict[str, Any]) -> None:
    """Wygląd akapitu albo całej tabeli; pomija to, czego operacja nie podaje."""
    if isinstance(block, Table):
        paragraphs = [p for row in block.rows for c in row.cells for p in c.paragraphs]
    else:
        paragraphs = [block]
    style, align, color = op.get("style"), op.get("align"), op.get("color")
    if style is not None and not _style(doc, str(style)):
        raise Invalid(f"Dokument nie ma stylu „{style}”.")
    if align is not None and align not in ALIGN:
        raise Invalid(f"„align” to jedno z: {', '.join(ALIGN)}.")
    if color is not None:
        color = str(color).lstrip("#")
        if not re.fullmatch(r"[0-9A-Fa-f]{6}", color):
            raise Invalid("Kolor podaj jako RRGGBB.")
    size = op.get("size")
    if size is not None and (not isinstance(size, (int, float)) or not 1 <= size <= 400):
        raise Invalid("Rozmiar czcionki to liczba od 1 do 400.")
    if all(op.get(k) is None for k in ("style", "align", "color", "size", "bold", "italic", "underline")):
        raise Invalid("Podaj, co zmienić: style, align, bold, italic, underline, size albo color.")
    for paragraph in paragraphs:
        if style is not None:
            paragraph.style = str(style)
        if align is not None:
            paragraph.alignment = ALIGN[align]
        # także fragmenty w odnośnikach, których paragraph.runs nie pokazuje
        for element in paragraph._p.iter(qn("w:r")):
            run = Run(element, paragraph)
            for key in ("bold", "italic", "underline"):
                if op.get(key) is not None:
                    setattr(run, key, bool(op[key]))
            if size is not None:
                run.font.size = Pt(size)
            if color is not None:
                run.font.color.rgb = RGBColor.from_string(color.upper())


def _block(found: dict[str, Any], key: Any, kind: type) -> Any:
    block = found.get(str(key))
    if not isinstance(block, kind):
        what = "tabeli (t1, t2…)" if kind is Table else "akapitu (p1, p2…)"
        raise Invalid(f"Nie ma {what} „{key}”. Adresy podaje narzędzie read.")
    return block


def edit(data: bytes, operations: list[dict[str, Any]]) -> tuple[bytes, list[str]]:
    """Adresy bloków dotyczą dokumentu sprzed zmian, więc operacje w jednym wywołaniu ich nie przesuwają."""
    doc = load(data)
    found = blocks(doc)
    done: list[str] = []
    #: ostatni element wstawiony za blokiem, żeby kolejne wstawienia szły po kolei
    tails: dict[str, Any] = {}
    for number, op in enumerate(operations, 1):
        kind = str(op.get("op", ""))
        try:
            if kind == "replace":
                find = str(op.get("find") or "")
                if not find:
                    raise Invalid("Podaj „find”.")
                every = op.get("all", True) is not False
                count = 0
                for paragraph in _text_paragraphs(doc):
                    count += _replace_in(paragraph, find, str(op.get("text") or ""), every)
                    if count and not every:
                        break
                if not count:
                    raise Invalid(f"Nie znaleziono tekstu „{find[:80]}”.")
                done.append(f"replace: {count}")
                continue
            if kind == "set":
                _set_text(_block(found, op.get("block"), Paragraph), str(op.get("text") or ""))
            elif kind == "delete":
                key = str(op.get("block"))
                if key not in found:
                    raise Invalid(f"Nie ma bloku „{key}”.")
                element = found.pop(key)._element
                element.getparent().remove(element)
            elif kind in ("insert_after", "insert_before"):
                key = str(op.get("block"))
                if key not in found:
                    raise Invalid(f"Nie ma bloku „{key}”.")
                anchor = found[key]._element
                added = add_markdown(doc, str(op.get("text") or ""))
                if not added:
                    raise Invalid("Podaj „text”.")
                if kind == "insert_before":
                    for element in added:
                        anchor.addprevious(element)
                else:
                    anchor = tails.get(key, anchor)
                    for element in added:
                        anchor.addnext(element)
                        anchor = element
                    tails[key] = anchor
            elif kind == "append":
                add_markdown(doc, str(op.get("text") or ""))
            elif kind == "format":
                key = str(op.get("block"))
                if key not in found:
                    raise Invalid(f"Nie ma bloku „{key}”.")
                _format(doc, found[key], op)
            elif kind == "set_cell":
                table = _block(found, op.get("block"), Table)
                row, column = int(op.get("row") or 0), int(op.get("column") or 0)
                if not (1 <= row <= len(table.rows) and 1 <= column <= len(table.columns)):
                    raise Invalid("Nie ma takiej komórki (wiersze i kolumny liczymy od 1).")
                cell = table.cell(row - 1, column - 1)
                _set_text(cell.paragraphs[0], str(op.get("text") or ""))
                for extra in cell.paragraphs[1:]:
                    extra._p.getparent().remove(extra._p)
            elif kind == "add_row":
                table = _block(found, op.get("block"), Table)
                values = [str(v) for v in op.get("values") or []]
                if len(values) > len(table.columns):
                    raise Invalid(f"Tabela ma {len(table.columns)} kolumn.")
                last = table.rows[-1]._tr
                new = copy.deepcopy(last)
                last.addnext(new)
                for i, cell in enumerate(table.rows[-1].cells):
                    _set_text(cell.paragraphs[0], values[i] if i < len(values) else "")
                    for extra in cell.paragraphs[1:]:
                        extra._p.getparent().remove(extra._p)
            else:
                raise Invalid(f"Nieznana operacja „{kind}”.")
        except Invalid as exc:
            raise Invalid(f"Operacja {number}: {exc}") from None
        done.append(kind)
    return dump(doc), done
