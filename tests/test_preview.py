"""Встроенный просмотр docx/xlsx (`core/preview.py`)."""

from __future__ import annotations

import datetime as dt

from core import preview


def _docx(tmp_path, fill, name="проба.docx"):
    from docx import Document

    document = Document()
    fill(document)
    path = tmp_path / name
    document.save(str(path))
    return str(path)


def _xlsx(tmp_path, fill, name="книга.xlsx"):
    from openpyxl import Workbook

    workbook = Workbook()
    fill(workbook)
    path = tmp_path / name
    workbook.save(str(path))
    return str(path)


def test_docx_blocks_in_order(tmp_path):
    def fill(document):
        document.add_heading("Раздел 1", level=1)
        paragraph = document.add_paragraph()
        paragraph.add_run("жирный").bold = True
        paragraph.add_run(" обычный")
        table = document.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "Заголовок"
        table.cell(0, 1).text = "Значение"
        table.cell(1, 0).text = "ВОР"
        table.cell(1, 1).text = "34"

    result = preview.build_preview(_docx(tmp_path, fill))
    assert result["status"] == "ok"
    assert result["kind"] == "docx"
    html = result["html"]
    assert "<h1>Раздел 1</h1>" in html
    assert "<strong>жирный</strong>" in html
    assert "обычный" in html
    assert html.index("Раздел 1") < html.index("ВОР")
    assert '<table class="docx-table">' in html
    assert "<th>Заголовок</th>" in html and "<td>34</td>" in html


def test_docx_merged_cells_have_colspan(tmp_path):
    def fill(document):
        table = document.add_table(rows=2, cols=3)
        table.cell(0, 0).merge(table.cell(0, 1)).text = "Объединено"

    html = preview.build_preview(_docx(tmp_path, fill))["html"]
    assert '<th colspan="2">Объединено</th>' in html


def test_docx_nested_table_is_shown(tmp_path):
    def fill(document):
        table = document.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "Наименование"
        table.cell(0, 1).text = "Кол-во"
        cell = table.cell(1, 0)
        cell.text = "Экран светодиодный, в составе:"
        inner = cell.add_table(rows=2, cols=2)
        inner.cell(0, 0).text = "Кабинет Upanel 1.9S"
        inner.cell(0, 1).text = "648 шт"
        inner.cell(1, 0).text = "Блок питания Megmeet"
        inner.cell(1, 1).text = "648 шт"
        table.cell(1, 1).text = "1"

    html = preview.build_preview(_docx(tmp_path, fill))["html"]
    # Внутренняя таблица не теряется: она внутри ячейки внешней.
    assert html.count('<table class="docx-table">') == 2
    assert "Кабинет Upanel 1.9S" in html and "648 шт" in html
    assert html.index("Экран светодиодный") < html.index("Кабинет Upanel 1.9S")


def test_docx_text_is_escaped(tmp_path):
    def fill(document):
        document.add_paragraph("<script>alert(1)</script>")

    html = preview.build_preview(_docx(tmp_path, fill))["html"]
    assert "<script>" not in html
    assert "&lt;script&gt;" in html


def test_xlsx_sheets_dates_and_numbers(tmp_path):
    def fill(workbook):
        sheet = workbook.active
        sheet.title = "Данные"
        sheet.append(["Дата", "Кол-во", "Масса"])
        sheet.append([dt.date(2026, 5, 20), 34, 1.5])
        sheet["A3"] = dt.datetime(2026, 5, 21, 10, 30)
        workbook.create_sheet("Пусто")

    result = preview.build_preview(_xlsx(tmp_path, fill))
    assert result["status"] == "ok"
    assert result["kind"] == "xlsx"
    assert [s["name"] for s in result["sheets"]] == ["Данные", "Пусто"]
    html = result["sheets"][0]["html"]
    assert "<th>Дата</th>" in html
    assert "20.05.2026" in html
    assert "<td>34</td>" in html
    assert "<td>1.5</td>" in html
    assert "21.05.2026 10:30" in html
    assert result["sheets"][1]["empty"] is True


def test_xlsx_long_sheet_is_truncated(tmp_path):
    def fill(workbook):
        sheet = workbook.active
        sheet.append(["строка"])
        for index in range(preview.MAX_ROWS + 5):
            sheet.append([index])

    result = preview.build_preview(_xlsx(tmp_path, fill))
    assert any("показано" in note for note in result["notices"])
    assert result["sheets"][0]["html"].count("<tr>") == preview.MAX_ROWS


def test_xlsx_values_are_escaped_and_trimmed(tmp_path):
    def fill(workbook):
        sheet = workbook.active
        sheet.append(["Текст"])
        sheet.append(["<b>значение</b>\nвторая строка"])

    result = preview.build_preview(_xlsx(tmp_path, fill))
    html = result["sheets"][0]["html"]
    assert "<b>значение</b>" not in html
    assert "&lt;b&gt;значение&lt;/b&gt; вторая строка" in html


def test_legacy_doc_without_word_falls_back_to_word(tmp_path, monkeypatch):
    from core import doc_converter

    legacy = tmp_path / "старый.doc"
    legacy.write_bytes(b"\xd0\xcf\x11\xe0")
    calls = []
    monkeypatch.setattr(doc_converter, "read_doc_stamp_source",
                        lambda path, cache: calls.append(cache) or path)
    result = preview.build_preview(str(legacy))
    assert result["status"] == "error"
    assert result["fallback"] is True
    assert "Word" in result["message"]
    assert calls == [preview.CONVERTED_DIR]


def test_legacy_doc_uses_converted_docx(tmp_path, monkeypatch):
    from core import doc_converter

    def fill(document):
        document.add_paragraph("Старый документ")

    converted = _docx(tmp_path, fill, "конвертированный.docx")
    legacy = tmp_path / "старый.doc"
    legacy.write_bytes(b"\xd0\xcf\x11\xe0")
    monkeypatch.setattr(doc_converter, "read_doc_stamp_source", lambda path, cache: converted)
    result = preview.build_preview(str(legacy))
    assert result["status"] == "ok"
    assert result["kind"] == "docx"
    assert result["title"] == "старый.doc"
    assert "Старый документ" in result["html"]


def test_unknown_files_are_rejected(tmp_path):
    text = tmp_path / "файл.txt"
    text.write_text("данные", encoding="utf-8")
    assert preview.build_preview(str(text))["status"] == "error"
    old_sheet = tmp_path / "книга.xls"
    old_sheet.write_bytes(b"\xd0\xcf\x11\xe0")
    result = preview.build_preview(str(old_sheet))
    assert result["status"] == "error"
    assert result.get("fallback") is None


def test_missing_and_empty_path(tmp_path):
    missing = preview.build_preview(str(tmp_path / "нет.docx"))
    assert missing["status"] == "error"
    assert "не найден" in missing["message"]
    assert preview.build_preview("")["status"] == "error"


def test_broken_xlsx_reports_error(tmp_path):
    path = tmp_path / "битая.xlsx"
    path.write_bytes(b"not a zip")
    result = preview.build_preview(str(path))
    assert result["status"] == "error"
    assert "прочитать" in result["message"]


def test_blank_xlsx_has_no_rows(tmp_path):
    def fill(workbook):
        workbook.active.title = "Лист1"

    result = preview.build_preview(_xlsx(tmp_path, fill))
    assert result["status"] == "ok"
    assert result["notices"] == ["Все листы пусты."]
