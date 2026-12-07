r"""Минимальная проверка: .venv\Scripts\python test_conversion.py"""

from pathlib import Path
from tempfile import TemporaryDirectory

import pymupdf
from docx import Document
from docx.enum.section import WD_ORIENT

from converter import convert_pdf


with TemporaryDirectory() as directory:
    folder = Path(directory)
    source, result = folder / "пример.pdf", folder / "результат.docx"
    with pymupdf.open() as pdf:
        page = pdf.new_page()
        page.insert_text((72, 72), "Local PDF to Word conversion")
        pdf.save(source)
    convert_pdf(source, result)
    assert "Local PDF to Word conversion" in "\n".join(p.text for p in Document(result).paragraphs)

    with pymupdf.open() as pdf:
        page = pdf.new_page()
        for x in (50, 215, 380, 545):
            page.draw_line((x, 100), (x, 180))
        for y in (100, 140, 180):
            page.draw_line((50, y), (545, y))
        for row in range(2):
            for column in range(3):
                page.insert_text((60 + column * 165, 125 + row * 40), f"Cell {row},{column}")
        pdf.new_page(width=700, height=900).insert_text((60, 60), "Second section")
        pdf.save(source)
    convert_pdf(source, result)
    original = Document(result)
    assert original.tables, "Test PDF must contain a recognized table"
    assert original.sections[0].page_width < original.sections[0].page_height
    convert_pdf(source, result, landscape=True)
    document = Document(result)
    assert all(s.orientation == WD_ORIENT.LANDSCAPE and s.page_width > s.page_height
               for s in document.sections)
    section = document.sections[0]
    available = section.page_width - section.left_margin - section.right_margin
    table = document.tables[0]
    assert abs(sum(c.width for c in table.columns) - available) < 2000
    assert not table.autofit
    assert [cell.text for row in table.rows for cell in row.cells] == [
        cell.text for row in original.tables[0].rows for cell in row.cells]
    assert abs(sum(cell.width for cell in table.rows[0].cells) - available) < 2000

    previous = result.read_bytes()
    source.write_bytes(b"invalid PDF")
    try:
        convert_pdf(source, result)
    except Exception:
        pass
    else:
        raise AssertionError("Invalid PDF must fail")
    assert result.read_bytes() == previous, "Existing document must survive failed conversion"
    assert sorted(p.name for p in folder.iterdir()) == sorted([source.name, result.name])

print("OK: conversion, landscape sections, table sizing, Unicode paths, and safe output")
