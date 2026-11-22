"""Готовые книги: листы-результаты заполняет модель Python, автообновление запросов выключено.

Решение 2026-11-22 (после паритета PQ ↔ Python): книга открывается с данными,
поэтому `refreshOnLoad` в собранных книгах снимается, а листы-результаты
(`ФайлBinary`, `Связь_ВОР_СО`, `Пересечение`, `Только_в_СО`, `Только_в_ВОР`)
заполняются тем же выводом модели, что сверен с запросами книги.
"""

from __future__ import annotations

import datetime as dt
import os
import shutil
import zipfile

import openpyxl
import pytest

from core import query_builder, workbook
from core.pq_model import sheets as pq_sheets

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
VOR_TEMPLATE = os.path.join(ROOT, "PQ", "ВОР", "шаблон ВОР.xlsx")
VOR_SO_TEMPLATE = os.path.join(ROOT, "PQ", "ВОР+СО", "шаблон ВОР+СО.xlsx")
DATE_SERIAL = 46348  # 2026-11-22


def _copy(template: str, tmp_path, name: str) -> str:
    if not os.path.isfile(template):
        pytest.skip("нет шаблона (xlsx в .gitignore): " + template)
    target = str(tmp_path / name)
    shutil.copyfile(template, target)
    return target


def _connections(path: str) -> str:
    with zipfile.ZipFile(path) as archive:
        return archive.read("xl/connections.xml").decode("utf-8")


def _columns(path: str, sheet: str, table: str) -> list[str]:
    with zipfile.ZipFile(path) as archive:
        sheet_file = workbook.sheet_path(archive, sheet)
        table_file = workbook.table_path(archive, sheet_file, table)
        return workbook.table_columns(archive.read(table_file).decode("utf-8"))


def _header(path: str, sheet: str) -> list[str]:
    book = openpyxl.load_workbook(path, read_only=True)
    try:
        row = next(book[sheet].iter_rows(min_row=1, max_row=1, values_only=True))
        return [str(value) for value in row if value not in (None, "")]
    finally:
        book.close()


def test_disable_refresh_on_load_keeps_queries(tmp_path):
    path = _copy(VOR_TEMPLATE, tmp_path, "vor.xlsx")
    assert "refreshOnLoad" in _connections(path)

    assert workbook.disable_refresh_on_load(path) is True
    connections = _connections(path)
    assert "refreshOnLoad" not in connections
    with zipfile.ZipFile(path) as archive:
        assert [n for n in archive.namelist() if n.startswith("xl/queryTables/queryTable")]
    assert workbook.disable_refresh_on_load(path) is False  # повтор ничего не меняет


def test_fill_result_sheet_writes_rows_and_date(tmp_path, monkeypatch):
    path = _copy(VOR_TEMPLATE, tmp_path, "vor.xlsx")
    columns = _columns(path, "ФайлBinary", "ФайлBinary")
    rows = [{"ИдСтроки": "7_table_1|2", "ШифрПроекта": "Ш-1", "НомИзмПроекта": 1,
             "ДатаИзм": DATE_SERIAL, "КолВо": 5, "ЕдИзм": "шт"}]
    monkeypatch.setattr(query_builder, "pq_build", lambda kind, connection, ids: (columns, rows))

    assert query_builder._fill_result_sheet(path, "ФайлBinary", "ФайлBinary", "vor", [7], None) == 1

    book = openpyxl.load_workbook(path)
    try:
        sheet = book["ФайлBinary"]
        assert [cell.value for cell in sheet[1]][:len(columns)] == columns
        assert sheet["A2"].value == "7_table_1|2"
        assert sheet["D2"].value == dt.datetime(2026, 11, 22)
        assert sheet["L2"].value == 5
    finally:
        book.close()


def test_build_type_book_is_ready_without_refresh(tmp_path, monkeypatch):
    source = _copy(VOR_TEMPLATE, tmp_path, "шаблон.xlsx")
    output = str(tmp_path / "ВОР_1.xlsx")
    columns = _columns(source, "ФайлBinary", "ФайлBinary")
    rows = [{"ИдСтроки": "7_table_1|2", "ШифрПроекта": "Ш-1", "НомИзмПроекта": 1,
             "ДатаИзм": DATE_SERIAL, "КолВо": 5}]
    monkeypatch.setattr(query_builder, "pq_build", lambda kind, connection, ids: (columns, rows))
    monkeypatch.setattr(query_builder, "fill_template",
                        lambda template, book, rows, sheet, table, reference=None:
                        shutil.copyfile(source, book))
    monkeypatch.setattr(query_builder, "_fill_data_sheet", lambda book, rows, db_path: 0)

    result = query_builder._build_type_book(
        "ВОР", [{"file_id": 7, "kit_key": ("Ш-1", 1, "2026-11-22")}],
        {"ВОР": {"path": source, "sheet": "СписокВОР", "table": "СписокВОР"}},
        output, None)

    assert result["rows"] == 1
    assert "refreshOnLoad" not in _connections(output)
    book = openpyxl.load_workbook(output)
    try:
        assert book["ФайлBinary"]["A2"].value == "7_table_1|2"  # книга открывается с данными
    finally:
        book.close()


def test_vor_so_results_filled_and_queries_off_on_open(tmp_path, monkeypatch):
    template = _copy(VOR_SO_TEMPLATE, tmp_path, "шаблон ВОР+СО.xlsx")

    def fake_build(kind, connection, ids):
        return {
            "link": (["ИдСтроки", "ШифрПроекта", "ДатаИзм"],
                     [{"ИдСтроки": "7_table_1|2", "ШифрПроекта": "Ш-1", "ДатаИзм": DATE_SERIAL}]),
            "crossing": (["ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "NППСО", "СО_Наименование",
                          "СтрокВОР", "СтрокСО", "Связь", "КлючСО"],
                         [{"ШифрПроекта": "Ш-1", "НомИзмПроекта": 1, "ДатаИзм": DATE_SERIAL,
                           "NППСО": "1", "СО_Наименование": "Кабель", "СтрокВОР": 1,
                           "СтрокСО": 1, "Связь": "по номеру", "КлючСО": "К"}]),
            "only_so": (["ИдСтроки", "ШифрПроекта", "ДатаИзм"],
                        [{"ИдСтроки": "8_table_1|2", "ШифрПроекта": "Ш-1", "ДатаИзм": DATE_SERIAL}]),
            "only_vor": (["ИдСтроки", "ШифрПроекта", "ДатаИзм"],
                         [{"ИдСтроки": "7_table_1|3", "ШифрПроекта": "Ш-1", "ДатаИзм": DATE_SERIAL}]),
        }[kind]

    monkeypatch.setattr(query_builder, "pq_build", fake_build)
    monkeypatch.setattr(query_builder, "_build_type_book",
                        lambda doc_type, rows, templates, output, db_path:
                        {"doc_type": doc_type, "path": output, "files": 1, "rows": len(rows)})
    monkeypatch.setattr(query_builder, "_fill_errors_sheet",
                        lambda book, file_ids, db_path: 0)

    books = query_builder._build_vor_so(
        {"ВОР": [{"file_id": 7, "kit_key": ("Ш-1", 1, "2026-11-22")}],
         "СО": [{"file_id": 8, "kit_key": ("Ш-1", 1, "2026-11-22")}]},
        query_builder.TEMPLATES, {"path": template, "label": "ВОР+СО",
                                  "params_sheet": "Параметры",
                                  "params_cells": {"ВОР": "B2", "СО": "C2"}},
        str(tmp_path), "20261122_120000", None)

    book_path = books[-1]["path"]
    assert "refreshOnLoad" not in _connections(book_path)
    # столбцы листа берутся из шаблона: у таблиц-запросов в них queryTableFieldId
    crossing = _columns(template, "Пересечение", "Пересечение")
    assert _header(book_path, "Пересечение") == crossing
    assert crossing == list(pq_sheets.CROSSING_COLUMNS)          # 9 колонок, со «Связь»
    link = _columns(template, "Связь_ВОР_СО", "Связь_ВОР_СО")
    assert _header(book_path, "Связь_ВОР_СО") == link and len(link) == 34
    only_so = _columns(template, "Только_в_СО", "Только_в_СО")
    assert _header(book_path, "Только_в_СО") == only_so
    assert only_so == list(pq_sheets.ONLY_SO_COLUMNS)            # все 21 колонка СО
    book = openpyxl.load_workbook(book_path)
    try:
        assert book["Пересечение"]["A2"].value == "Ш-1"
        assert book["Пересечение"]["H2"].value == "по номеру"     # Связь — предпоследний столбец
        assert book["Пересечение"]["I2"].value == "К"             # КлючСО — последний
        assert book["Только_в_СО"]["A2"].value == "8_table_1|2"
        assert book["Только_в_ВОР"]["A2"].value == "7_table_1|3"
        assert book["Связь_ВОР_СО"]["A2"].value == "7_table_1|2"
        assert book["Связь_ВОР_СО"]["D2"].value == dt.datetime(2026, 11, 22)  # ДатаИзм — 4-й столбец
    finally:
        book.close()
