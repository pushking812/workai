"""Лист `Ошибки` отчёта ВОР+СО заполняется моделью Python, а не запросом книги.

Эталон строк — `core/pq_model/sheets.py` (сверен с запросом `Ошибки` на восьми
комплектах, `docs/pq_parity.md`). Тест проверяет именно подключение модели к
книге: шапка, строки, диапазон таблицы и формат даты.
"""

from __future__ import annotations

import datetime as dt
import importlib
import os
import re
import shutil
import zipfile

import openpyxl
import pytest

from core import database, documents_store, query_builder, workbook
from core.pq_model import sheets

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
pytestmark = pytest.mark.skipif(
    not os.path.isfile(os.path.join(ROOT, query_builder.TEMPLATES["ВОР"]["path"])),
    reason="нет шаблона ВОР")

VOR_ROLES = ["NПП", "НаименованиеРабот", "ЕдИзм", "КолВо"]
SO_ROLES = ["NПП", "НаименованиеИТехХар", "ЕдИзм", "КолВо"]


@pytest.fixture()
def vor_so(tmp_path, monkeypatch):
    """Шаблон ВОР+СО без запросов (структура книги), собранный во временную папку."""
    monkeypatch.syspath_prepend(os.path.join(ROOT, "scripts"))
    monkeypatch.chdir(ROOT)
    module = importlib.import_module("make_vor_so_template")
    target = str(tmp_path / "шаблон ВОР+СО.xlsx")
    monkeypatch.setattr(module, "TARGET", target)
    module.build()
    return {**query_builder.VOR_SO_TEMPLATE, "path": target}


def _add(db, tmp_path, name, doc_type, roles, rows):
    """Документ комплекта с сохранёнными строками (как после «Сохранить»)."""
    connection = database.init_db(db)
    try:
        file_id = database.add_file(
            connection, "h_" + name,
            str(tmp_path / "РД" / "ЕСТ-ПМ-80825-Р-1-АПС" / "ИЗМ1" / name), name,
            {"doc_code": "ЕСТ-ПМ-80825-Р-1-АПС." + doc_type, "doc_type": doc_type, "revision": "1",
             "revision_date": "2026-05-20", "stamp_date": "2026-05-20",
             "revision_date_source": "stamp", "stamp_status": "OK"},
        )
        documents_store.save_document_tables(connection, file_id, [{
            "table_no": 1,
            "headers": [str(index) for index in range(1, len(roles) + 1)],
            "canonical_headers": list(roles),
            "rows": [
                {"row_index": number, "row_no_original": str(number),
                 "cells": [str(value) for value in row], "canonical": dict(zip(roles, row))}
                for number, row in enumerate(rows, 1)
            ],
        }])
        # CSV — только путь для списка книги (этап 4 ещё не убрал его из пайплайна).
        csv = tmp_path / f"h_{file_id}_table_1.csv"
        csv.write_text(";".join(roles) + "\n", encoding="utf-8-sig")
        connection.execute("UPDATE files SET csv_path = ? WHERE id = ?", (str(csv), file_id))
        connection.commit()
        return file_id
    finally:
        connection.close()


def _serial(value):
    """Значение ячейки к виду модели: дата -> серийный номер Excel, пусто -> ""."""
    if isinstance(value, dt.datetime):
        return (value.date() - dt.date(1899, 12, 30)).days
    if value is None:
        return ""
    return value


def test_errors_sheet_is_filled_from_model(tmp_path, vor_so):
    db = str(tmp_path / "t.db")
    vor = _add(db, tmp_path, "a.docx", "ВОР", VOR_ROLES, [["1", "Монтаж", "шт.", "2"]])
    # две строки СО с одним номером: запрос и модель дают замечание «дубль номера в СО»
    so = _add(db, tmp_path, "b.doc", "СО", SO_ROLES,
              [["1", "Монтаж", "шт.", "2"], ["1", "Монтаж", "шт.", "2"]])

    connection = database.init_db(db)
    try:
        columns, expected = sheets.build("errors", connection, [vor, so])
    finally:
        connection.close()
    assert columns == list(sheets.ERROR_COLUMNS) and expected, "модель должна дать хотя бы одно замечание"

    result = query_builder.build_queries(
        [vor, so], db, out_dir=str(tmp_path / "out"), mode=query_builder.MODE_VOR_SO, vor_so=vor_so)
    book = result["books"][-1]
    assert book["errors"] == len(expected)

    sheet = openpyxl.load_workbook(book["path"])["Ошибки"]
    values = [list(row) for row in sheet.iter_rows(values_only=True)]
    assert values[0] == list(sheets.ERROR_COLUMNS)
    assert [[_serial(value) for value in row] for row in values[1:]] == [
        [_serial(value) for value in row] for row in expected]
    assert sheet.tables["Ошибки"].ref == f"A1:{query_builder._col_letter(len(columns) - 1)}{len(expected) + 1}"
    # имя внешнего диапазона запроса идёт за таблицей: иначе Excel «лечит» книгу
    with zipfile.ZipFile(book["path"]) as archive:
        book_xml = archive.read("xl/workbook.xml").decode("utf-8")
    assert (f'>Ошибки!$A$1:${query_builder._col_letter(len(columns) - 1)}${len(expected) + 1}'
            "</definedName>" in book_xml)


def test_errors_sheet_without_data_keeps_empty_row(tmp_path, vor_so):
    """Документы без строк в БД: строк данных нет, но пустая строка остаётся.

    Таблицу из одной шапки Excel не открывает, поэтому `fill_table` держит строку 2.
    """
    db = str(tmp_path / "t.db")
    vor = _add(db, tmp_path, "a.docx", "ВОР", VOR_ROLES, [])
    so = _add(db, tmp_path, "b.doc", "СО", SO_ROLES, [])
    result = query_builder.build_queries(
        [vor, so], db, out_dir=str(tmp_path / "out"), mode=query_builder.MODE_VOR_SO, vor_so=vor_so)
    book = result["books"][-1]
    assert book["errors"] == 0
    sheet = openpyxl.load_workbook(book["path"])["Ошибки"]
    last = query_builder._col_letter(len(sheets.ERROR_COLUMNS) - 1)
    # пустая строка 2 без значений: openpyxl может не показать её в max_row, диапазон таблицы её держит
    assert sheet.tables["Ошибки"].ref == f"A1:{last}2"


def test_real_template_keeps_query_table_columns(tmp_path):
    """В шаблоне лист `Ошибки` — таблица запроса: `queryTableFieldId` и uid не теряются."""
    template = os.path.join(ROOT, query_builder.VOR_SO_TEMPLATE["path"])
    if not os.path.isfile(template):
        pytest.skip("нет шаблона ВОР+СО")
    book = str(shutil.copy2(template, tmp_path / "книга.xlsx"))
    columns = list(sheets.ERROR_COLUMNS)
    values = ["дубль номера в СО", "Ш", "1", 46162, "5", None, 2, "Работа", None, None, "Пояснение", "К"]
    workbook.fill_table(book, "Ошибки", "Ошибки", columns, [values], kinds={"ДатаИзм": "date"})
    with zipfile.ZipFile(book) as archive:
        sheet_file = workbook.sheet_path(archive, "Ошибки")
        table_file = workbook.table_path(archive, sheet_file, "Ошибки")
        table = archive.read(table_file).decode("utf-8")
    assert 'queryTableFieldId="1"' in table and 'xr3:uid=' in table
    assert 'ref="A1:L2"' in table
    sheet = openpyxl.load_workbook(book)["Ошибки"]
    assert sheet.tables["Ошибки"].ref == "A1:L2"
    assert sheet["A2"].value == "дубль номера в СО" and sheet["E2"].value == "5"
    assert isinstance(sheet["D2"].value, (dt.date, dt.datetime))  # дата, а не число


def test_external_data_name_follows_table_range(tmp_path):
    """Имя внешнего диапазона запроса (`ExternalData_N`) идёт за диапазоном таблицы.

    Книга шаблона — таблица-запрос: если `ref` таблицы вырос, а имя осталось от
    шапки, Excel при открытии «лечит» книгу и выбрасывает `queryTables/queryTableN.xml`
    (COM отдаёт 0x800A03EC). Проверено на живой книге: правка одного имени
    возвращает открытие.
    """
    template = os.path.join(ROOT, query_builder.VOR_SO_TEMPLATE["path"])
    if not os.path.isfile(template):
        pytest.skip("нет шаблона ВОР+СО")
    book = str(shutil.copy2(template, tmp_path / "книга.xlsx"))
    columns = list(sheets.ERROR_COLUMNS)
    rows = [["дубль номера в СО", "Ш", "1", 46162, "5", None, 2, "Работа", None, None, "Пояснение", "К"],
            ["дубль номера в ВОР", "Ш", "1", 46162, "7", None, 1, "Работа", None, None, "Пояснение", "К"]]
    workbook.fill_table(book, "Ошибки", "Ошибки", columns, rows, kinds={"ДатаИзм": "date"})
    with zipfile.ZipFile(book) as archive:
        book_xml = archive.read("xl/workbook.xml").decode("utf-8")
        sheet_file = workbook.sheet_path(archive, "Ошибки")
        table_file = workbook.table_path(archive, sheet_file, "Ошибки")
        table = archive.read(table_file).decode("utf-8")
        table_rels = archive.read("xl/tables/_rels/%s.rels" % os.path.basename(table_file)).decode("utf-8")
    index = workbook.sheet_index(book_xml, "Ошибки")
    assert re.search(r'<definedName name="ExternalData_\d+" localSheetId="%d"[^>]*>'
                     r"Ошибки!\$A\$1:\$L\$3</definedName>" % index, book_xml)
    assert 'ref="A1:L3"' in table
    assert "queryTables/queryTable" in table_rels  # связка таблицы с запросом осталась
    assert "!$A$1:$L$2<" not in book_xml
