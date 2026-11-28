"""Разбор docx с таблицей внутри ячейки (состав комплекта).

`docx2python` не умеет вкладывать таблицы: внешняя таблица рвётся на куски.
Перед разбором вложенные таблицы превращаются в абзацы текста, поэтому
внешняя таблица читается целиком, а её количества остаются на своих местах.
"""

from __future__ import annotations

import glob
import os
import tempfile
import zipfile

from core.parsers.docx_parser import (
    FLAT_TEMP_PREFIX,
    extract_tables_from_docx,
    flatten_nested_tables,
)
from core.parsers.header_profiles import parse_table

NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _cell_xml(text: str = "", nested: list[list[str]] | None = None) -> str:
    """Ячейка; `\n` в тексте — отдельные абзацы, `nested` — таблица внутри ячейки."""
    paragraphs = "".join(
        f"<w:p><w:r><w:t>{line}</w:t></w:r></w:p>" for line in (text.split("\n") if text else [""])
    )
    inner = ""
    if nested:
        rows = "".join(
            "<w:tr>"
            + "".join(f"<w:tc><w:p><w:r><w:t>{value}</w:t></w:r></w:p></w:tc>" for value in row)
            + "</w:tr>"
            for row in nested
        )
        inner = (
            "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/></w:tblGrid>"
            f"{rows}</w:tbl><w:p/>"
        )
    return f"<w:tc>{paragraphs}{inner}</w:tc>"


def build_docx_rows(path: str, rows: list[str]) -> None:
    """docx с одной таблицей на 3 колонки; `rows` — строки из `_cell_xml`."""
    body = (
        "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/><w:gridCol/><w:gridCol/></w:tblGrid>"
        + "".join(f"<w:tr>{row}</w:tr>" for row in rows)
        + "</w:tbl><w:p><w:pPr><w:sectPr/></w:pPr></w:p>"
    )
    document = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{NS}" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<w:body>{body}</w:body></w:document>"
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="word/document.xml"/>'
        "</Relationships>"
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("[Content_Types].xml", content_types)
        archive.writestr("_rels/.rels", rels)
        archive.writestr(
            "word/_rels/document.xml.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
        )
        archive.writestr("word/document.xml", document)


NESTED = [["Кабинет Upanel 1.9S", "648 шт"], ["Блок питания Megmeet", "648 шт"]]


def build_docx(path: str, nested: list[list[str]] | None = None) -> None:
    """docx 4x3; у строки «Экран» ячейка наименования может быть таблицей."""
    build_docx_rows(path, [
        _cell_xml("№ п/п")
        + _cell_xml("Наименование и техническая характеристика")
        + _cell_xml("Кол-во"),
        _cell_xml("1") + _cell_xml("2") + _cell_xml("3"),
        _cell_xml("1") + _cell_xml("Экран светодиодный, в составе:", nested) + _cell_xml("1"),
        _cell_xml("2") + _cell_xml("Крепление настенное") + _cell_xml("2"),
    ])


def test_nested_table_keeps_outer_table_whole(tmp_path):
    path = tmp_path / "spec.docx"
    build_docx(str(path), NESTED)

    tables = extract_tables_from_docx(str(path))

    assert len(tables) == 1
    assert len(tables[0]) == 4
    # Количества строки остаются в своих колонках.
    assert tables[0][2][2] == "1"
    assert tables[0][3][1] == "Крепление настенное"


def test_nested_table_content_becomes_cell_text(tmp_path):
    path = tmp_path / "spec.docx"
    build_docx(str(path), NESTED)

    name = extract_tables_from_docx(str(path))[0][2][1]

    lines = name.split("\n")
    assert lines[0].startswith("Экран светодиодный, в составе:")
    # Строки вложенной таблицы остаются строками raw-текста.
    assert lines[1] == "Кабинет Upanel 1.9S | 648 шт"
    assert lines[2] == "Блок питания Megmeet | 648 шт"


def test_plain_paragraphs_still_join_with_space(tmp_path):
    path = tmp_path / "plain.docx"
    # Обычная ячейка из двух абзацев склеивается пробелом, как раньше.
    build_docx_rows(str(path), [
        _cell_xml("№ п/п") + _cell_xml("Наименование") + _cell_xml("Кол-во"),
        _cell_xml("1") + _cell_xml("Экран\nв сборе") + _cell_xml("1"),
    ])

    assert extract_tables_from_docx(str(path))[0][1][1] == "Экран в сборе"


def test_parsed_rows_keep_quantity(tmp_path):
    path = tmp_path / "spec.docx"
    build_docx(str(path), NESTED)

    parsed = parse_table(extract_tables_from_docx(str(path))[0])

    assert [row[0] for row in parsed.rows] == ["1", "2"]
    assert parsed.rows[0][2] == "1"
    # Строки состава остались отдельными строками и после разбора.
    assert parsed.rows[0][1].count("\n") == 2
    assert "Кабинет Upanel 1.9S | 648 шт" in parsed.rows[0][1].split("\n")


def test_flat_document_is_not_copied(tmp_path):
    path = tmp_path / "plain.docx"
    build_docx(str(path))
    before = set(glob.glob(os.path.join(tempfile.gettempdir(), FLAT_TEMP_PREFIX + "*")))

    assert flatten_nested_tables(str(path)) is None

    after = set(glob.glob(os.path.join(tempfile.gettempdir(), FLAT_TEMP_PREFIX + "*")))
    assert before == after


def test_temporary_copy_is_removed_after_parsing(tmp_path):
    path = tmp_path / "spec.docx"
    build_docx(str(path), NESTED)
    before = set(glob.glob(os.path.join(tempfile.gettempdir(), FLAT_TEMP_PREFIX + "*")))

    extract_tables_from_docx(str(path))

    after = set(glob.glob(os.path.join(tempfile.gettempdir(), FLAT_TEMP_PREFIX + "*")))
    assert before == after


def test_missing_file_is_not_fatal():
    assert flatten_nested_tables(os.path.join(tempfile.gettempdir(), "нет-такого.docx")) is None


def test_wrap_only_for_cells_with_line_breaks():
    from openpyxl import Workbook

    from core import report_book

    book = Workbook()
    sheet = book.active
    sheet.append(["Наименование", "Кол-во"])
    sheet.append(["Экран, в составе:\nКабинет | 648 шт", 1])
    sheet.append(["Крепление настенное", 2])

    assert report_book.wrap_line_breaks(sheet) == 1
    assert sheet.cell(row=2, column=1).alignment.wrap_text is True
    assert sheet.cell(row=3, column=1).alignment.wrap_text is not True
    book.close()
