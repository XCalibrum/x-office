# SPDX-License-Identifier: Apache-2.0
"""Word, Excel i komendy lokalne na prawdziwych bibliotekach, bez XBPM."""

from __future__ import annotations

import io
import sys
from pathlib import Path

import openpyxl
import pytest
from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "python"))

from xoffice_addon import cli, documents, office, word
from xoffice_addon.word import Invalid


def sample_docx() -> bytes:
    doc = Document()
    doc.add_heading("Umowa", 1)
    p = doc.add_paragraph()
    p.add_run("Klient: {{NA")
    p.add_run("ZWA}} podpisuje.").bold = True
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "Poz."
    table.cell(0, 1).text = "Kwota"
    doc.sections[0].header.paragraphs[0].text = "Nr {{NAZWA}}"
    return word.dump(doc)


def test_read_and_edit_docx() -> None:
    data = sample_docx()
    found = documents.read("a.docx", data)
    assert [b["block"] for b in found["blocks"]] == ["p1", "p2", "t1"]
    name, out, done, _ = documents.edit(
        "a.docx",
        data,
        [
            {"op": "replace", "find": "{{NAZWA}}", "text": "Zażółć Sp. z o.o."},
            {"op": "set_cell", "block": "t1", "row": 2, "column": 2, "text": "100"},
            {"op": "add_row", "block": "t1", "values": ["2", "200"]},
            {"op": "insert_after", "block": "p2", "text": "- pierwszy\n- drugi"},
            {"op": "set", "block": "p1", "text": "Aneks"},
        ],
    )
    assert name == "a.docx" and done[0] == "replace: 2"
    doc = word.load(out)
    texts = [p.text for p in doc.paragraphs]
    assert texts == ["Aneks", "Klient: Zażółć Sp. z o.o. podpisuje.", "pierwszy", "drugi"]
    assert doc.paragraphs[0].style.name == "Heading 1"
    assert [c.text for c in doc.tables[0].rows[2].cells] == ["2", "200"]
    assert doc.sections[0].header.paragraphs[0].text == "Nr Zażółć Sp. z o.o."


def test_bad_operation_changes_nothing() -> None:
    with pytest.raises(Invalid, match="Operacja 1"):
        documents.edit("a.docx", sample_docx(), [{"op": "replace", "find": "brak", "text": "x"}])


def test_create_document() -> None:
    found = word.read(word.create("# Tytuł\n\nTekst **mocny**.\n\n|a|b|\n|---|---|\n|1|2|"))
    assert found["blocks"][0] == {"block": "p1", "text": "Tytuł", "style": "Heading 1"}
    assert found["blocks"][-1]["rows"] == [["a", "b"], ["1", "2"]]


def test_spreadsheet_roundtrip() -> None:
    from xoffice_addon import excel

    data = excel.create([{"name": "Dane", "rows": [["Nazwa", "Kwota"], ["A", 10], ["B", 20]]}])
    name, out, _, note = documents.edit(
        "b.xlsx",
        data,
        [
            {"op": "set", "cell": "B4", "value": "=SUM(B2:B3)"},
            {"op": "append_rows", "rows": [["C", 5]]},
            {"op": "format", "range": "A1:B1", "fill": "#FFF2CC"},
        ],
    )
    assert name == "b.xlsx" and "Wykresy" in note
    found = documents.read(name, out)
    assert found["rows"][3] == {"row": 4, "cells": {"B": {"formula": "=SUM(B2:B3)"}}}
    assert found["rows"][4]["cells"] == {"A": "C", "B": 5}
    page = documents.read(name, out, start=2, limit=1)
    assert page["rows"][0]["row"] == 2 and page["next_start"] == 3
    assert openpyxl.load_workbook(io.BytesIO(out))["Dane"]["A1"].font.bold


def test_wrong_kind() -> None:
    with pytest.raises(Invalid):
        documents.read("a.docx", b"%PDF-1.4")


def test_cli_stays_in_folder(tmp_path: Path) -> None:
    folder = tmp_path / "files"
    assert "pusty" in cli.run([str(folder), "files"])
    (folder / "a.docx").write_bytes(sample_docx())
    assert "Umowa" in cli.run([str(folder), "read", "a.docx"])
    (tmp_path / "secret.docx").write_bytes(sample_docx())
    with pytest.raises(Invalid):
        cli.run([str(folder), "read", "../secret.docx"])


@pytest.mark.skipif(office.find() is None, reason="brak LibreOffice")
def test_convert_to_pdf() -> None:
    name, data = documents.convert("a.docx", sample_docx(), "pdf")
    assert name == "a.pdf" and data.startswith(b"%PDF")


def test_format_docx() -> None:
    _, out, done, _ = documents.edit(
        "a.docx",
        sample_docx(),
        [
            {"op": "format", "block": "p2", "bold": False, "size": 14, "color": "#ff0000", "align": "center"},
            {"op": "format", "block": "t1", "italic": True},
        ],
    )
    doc = word.load(out)
    runs = doc.paragraphs[1].runs
    assert done == ["format", "format"] and doc.paragraphs[1].alignment == 1
    assert all(r.bold is False and r.font.size.pt == 14 and str(r.font.color.rgb) == "FF0000" for r in runs)
    assert doc.tables[0].cell(0, 0).paragraphs[0].runs[0].italic
    for bad in ({}, {"align": "x"}, {"color": "red"}, {"size": "14"}, {"style": "Brak"}):
        with pytest.raises(Invalid):
            word.edit(out, [{"op": "format", "block": "p2", **bad}])
