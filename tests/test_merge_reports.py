"""Объединённые отчёты (ТЗ §7): книга на тип, лист `Данные` и `Сводная` для ВОР+СО.

Сводную считает Python (`core/pivot.py`), поэтому лист `Сводная` проверяется
значениями и уровнями «Структуры»; Excel при сборке не участвует.
"""

from __future__ import annotations

import openpyxl

from api import controller
from api.controller import Controller
from core import database, documents_store, pivot, report_merge
from core.pq_model import link_table


def _add_file(connection, name, doc_type, cells, canonical):
    file_id = database.add_file(
        connection, "h_" + name, f"/x/{doc_type}/{name}", name,
        {"doc_code": "ЕСТ-ПМ-80825-Р-1-АПС", "doc_type": doc_type,
         "revision": "0", "revision_date": "2026-05-20"},
    )
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": list(canonical),
        "canonical_headers": list(canonical),
        "rows": [{"row_index": 1, "cells": cells, "canonical": canonical}],
    }])
    return file_id


def _vor_so_report(connection, name, npp="1.11"):
    """Отчёт ВОР+СО: пара «по наименованию» — в связи будет одна строка на отчёт."""
    vor_id = _add_file(connection, f"vor_{name}.docx", "ВОР",
                       ["1.8", "Речевой автоинформатор настенный", "шт.", "1", ""],
                       {"NПП": "1.8", "НаименованиеРабот": "Речевой автоинформатор настенный",
                        "ЕдИзм": "шт.", "КолВо": "1", "NППРДСО": ""})
    so_id = _add_file(connection, f"so_{name}.docx", "СО",
                      [npp, "Речевой автоинформатор", "шт.", "1"],
                      {"NПП": npp, "НаименованиеИТехХар": "Речевой автоинформатор",
                       "ЕдИзм": "шт.", "КолВо": "1"})
    return documents_store.add_report(connection, "ВОР+СО", [vor_id, so_id], file_path=None)


def _merge(db, report_ids, root):
    connection = database.init_db(db)
    try:
        return report_merge.merge_reports(connection, report_ids, root=root)
    finally:
        connection.close()


def test_merged_vor_so_uses_link_table_with_source(tmp_path):
    """`Данные` книги ВОР+СО — таблица связи (34 + `Источник`), лист `Сводная` есть."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        first = _vor_so_report(connection, "a")
        second = _vor_so_report(connection, "b")
    finally:
        connection.close()

    result = _merge(db, [first, second], str(tmp_path / "merged"))
    assert result["status"] == "ok"
    book = next(b for b in result["books"] if b["report_type"] == "ВОР+СО")
    assert book["pivot"] is True

    workbook = openpyxl.load_workbook(book["path"])
    assert workbook.sheetnames == ["Метаданные", "Данные", "Сводная", "Ошибки"]
    sheet = workbook["Данные"]
    header = [cell.value for cell in sheet[1]]
    assert header == ["Источник"] + list(link_table.COLUMNS)
    rows = list(sheet.iter_rows(min_row=2, values_only=True))
    assert len(rows) == 2  # по одной паре связи из каждого отчёта
    assert {row[0] for row in rows} == {f"Отчет {first}", f"Отчет {second}"}
    table = sheet.tables[report_merge.DATA_TABLE]
    assert table.ref == f"A1:AI{len(rows) + 1}"
    meta = list(workbook["Метаданные"].iter_rows(values_only=True))
    assert {row[0] for row in meta[1:]} == {f"Отчет {first}", f"Отчет {second}"}
    pivot_sheet = workbook["Сводная"]
    assert [cell.value for cell in pivot_sheet[1]] == list(pivot.HEADERS)
    assert pivot_sheet["A2"].value == "Речевой автоинформатор настенный"
    assert pivot_sheet["B2"].value == "2"  # объём ВОР по работе, не по материалам
    assert pivot_sheet["C3"].value == "2"  # учтённый объём СО по материалу
    assert pivot_sheet.row_dimensions[3].outline_level == 1
    assert pivot_sheet.row_dimensions[4].outline_level == 2
    workbook.close()


def test_merged_vor_so_without_rows_keeps_empty_table_row(tmp_path, monkeypatch):
    """Книга без строк связи: в таблице остаётся пустая строка (иначе Excel не откроет)."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        report_id = _vor_so_report(connection, "a")
    finally:
        connection.close()
    monkeypatch.setattr(report_merge.link_table, "build",
                        lambda connection, ids: (list(link_table.COLUMNS), []))

    result = _merge(db, [report_id], str(tmp_path / "merged"))
    book = result["books"][0]
    assert book["rows"] == 0
    workbook = openpyxl.load_workbook(book["path"])
    sheet = workbook["Данные"]
    assert [cell.value for cell in sheet[1]] == ["Источник"] + list(link_table.COLUMNS)
    assert list(sheet.iter_rows(min_row=2, values_only=True)) == [(None,) * 35]
    assert sheet.tables[report_merge.DATA_TABLE].ref == "A1:AI2"
    workbook.close()


def test_merged_vor_keeps_document_rows_and_three_sheets(tmp_path):
    """ВОР без пары: прежняя книга — строки документов и три листа, сводной нет."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        file_id = _add_file(connection, "vor.docx", "ВОР", ["1.8", "Работа", "шт.", "1", ""],
                            {"NПП": "1.8", "НаименованиеРабот": "Работа", "ЕдИзм": "шт.",
                             "КолВо": "1"})
        report_id = documents_store.add_report(connection, "ВОР", [file_id], file_path=None)
    finally:
        connection.close()

    result = _merge(db, [report_id], str(tmp_path / "merged"))
    book = result["books"][0]
    assert book["pivot"] is False
    workbook = openpyxl.load_workbook(book["path"])
    assert workbook.sheetnames == ["Метаданные", "Данные", "Ошибки"]
    header = [cell.value for cell in workbook["Данные"][1]]
    assert header[:4] == ["Источник", "Документ", "Файл", "Пусто"]
    assert "НаименованиеРабот" in header
    workbook.close()


def _reports_for_controller(db):
    connection = database.init_db(db)
    try:
        vor_so = _vor_so_report(connection, "a")
        file_id = _add_file(connection, "vor.docx", "ВОР", ["1.8", "Работа", "шт.", "1", ""],
                            {"NПП": "1.8", "НаименованиеРабот": "Работа", "ЕдИзм": "шт.",
                             "КолВо": "1"})
        vor = documents_store.add_report(connection, "ВОР", [file_id], file_path=None)
    finally:
        connection.close()
    return vor_so, vor


def test_controller_merges_without_excel(tmp_path, monkeypatch):
    """Объединение не запускает Excel: сводную считает Python, книги открываются."""
    db = str(tmp_path / "t.db")
    monkeypatch.setattr(report_merge, "MERGED_ROOT", str(tmp_path / "merged"))
    vor_so, vor = _reports_for_controller(db)
    opened: list[str] = []

    def no_excel(*args, **kwargs):
        raise AssertionError("Excel в объединении отчётов не участвует")

    monkeypatch.setattr(controller.excel_refresh, "refresh_merged_pivots", no_excel)
    monkeypatch.setattr(controller.excel_refresh, "refresh_pivots", no_excel)

    result = Controller(db).merge_reports([vor_so, vor], opener=opened.append)
    assert result["status"] == "ok"
    assert "refresh" not in result
    assert len(opened) == 2
    merged = next(book for book in result["books"] if book["report_type"] == "ВОР+СО")
    assert merged["pivot"] is True
    workbook = openpyxl.load_workbook(merged["path"])
    assert workbook["Сводная"]["A1"].value == "Названия строк"
    workbook.close()
