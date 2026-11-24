"""Уровни разделов на листе `Данные`: строки сворачиваются по колонке `Раздел`.

Модель ВОР и СО кладёт в `Раздел` путь заголовков документа («ОБОРУДОВАНИЕ |
Шкафы»), книга КЖ — название раздела журнала (`core.kzh.build`), поэтому книга
отчёта получает ту же структуру, что и документ: строки раздела собираются в
группу Excel, вложенный раздел — на уровень глубже.
"""

from __future__ import annotations

import datetime as dt

import openpyxl

from core import database, documents_store, kit_report, kit_rows, report_book, report_merge

KIT_CODE = "ЕСТ-ПМ-80825-Р-1-АПС"
VOR_HEADERS = ["№ п/п", "Наименование работ", "Ед. изм.", "Кол-во"]
VOR_CANONICAL = ["NПП", "НаименованиеРабот", "ЕдИзм", "КолВо"]
# Заголовки идут подряд и образуют путь из двух уровней; пункты между ними
# остаются в разделе верхнего уровня.
VOR_ROWS = [
    ["", "ОБОРУДОВАНИЕ", "", ""],
    ["1.1", "Монтаж", "шт.", "2"],
    ["", "ОБОРУДОВАНИЕ", "", ""],
    ["", "Шкафы", "", ""],
    ["1.2", "Установка", "шт.", "1"],
]


def _add_document(connection, name, doc_type, headers, canonical, rows):
    """Документ с таблицей в БД: строки как в документе, роли — канонические."""
    file_id = database.add_file(
        connection, "h_" + name, f"/x/{KIT_CODE}/ИЗМ0/{name}", name,
        {"doc_code": f"{KIT_CODE}.{doc_type}", "doc_type": doc_type, "revision": "0",
         "revision_date": "2026-05-20", "stamp_status": "OK"},
    )
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": list(headers),
        "canonical_headers": list(canonical),
        "rows": [{"row_index": index, "cells": [str(cell) for cell in row],
                  "canonical": dict(zip(canonical, row))}
                 for index, row in enumerate(rows, 1)],
    }])
    return file_id


def _vor_document(db):
    connection = database.init_db(db)
    try:
        file_id = _add_document(connection, "вор.docx", "ВОР", VOR_HEADERS, VOR_CANONICAL,
                                VOR_ROWS)
        groups, skipped = kit_rows.collect_groups(connection, [file_id])
    finally:
        connection.close()
    assert skipped == []
    return file_id, groups


# Журнал КЖ: строка-раздел (объединённая ячейка на всю ширину) и один кабель.
KZH_HEADERS = ["ОбозначениеКабеляПро", "Трасса|Начало", "Трасса|Конец", "УчастокТрассыКаб",
               "КабельПровод|ПоПроекту|Марка", "КабельПровод|ПоПроекту|КолЧислоИСечЖил",
               "КабельПровод|ПоПроекту|ДлинаМ"]
KZH_SECTION = "КЛ-6кВ"
KZH_ROWS = [
    [KZH_SECTION] * len(KZH_HEADERS),
    ["КЛ-1", "Щит", "Прибор", "", "ВВГнг(А)-LS", "3х2,5", "10"],
]


def _kzh_document(db):
    connection = database.init_db(db)
    try:
        file_id = _add_document(connection, "кж.doc", "КЖ", KZH_HEADERS, KZH_HEADERS, KZH_ROWS)
        groups, skipped = kit_rows.collect_groups(connection, [file_id])
    finally:
        connection.close()
    assert skipped == []
    return file_id, groups


def test_kit_book_data_rows_follow_sections(tmp_path):
    """Книга ВОР: пункт верхнего раздела — уровень 1, вложенного — уровень 2."""
    db = str(tmp_path / "t.db")
    _file_id, groups = _vor_document(db)
    books = kit_report.build_kit_reports(groups, out_dir=str(tmp_path / "kits"), db_path=db,
                                         now=dt.datetime(2026, 5, 20, 12, 0, 0))
    book = next(item for item in books if item["doc_type"] == "ВОР")
    workbook = openpyxl.load_workbook(book["path"])
    try:
        sheet = workbook["Данные"]
        header = [cell.value for cell in sheet[1]]
        section = header.index("Раздел") + 1
        assert sheet.cell(row=2, column=section).value == "ОБОРУДОВАНИЕ"
        assert sheet.cell(row=3, column=section).value == "ОБОРУДОВАНИЕ | Шкафы"
        assert sheet.row_dimensions[2].outline_level == 1
        assert sheet.row_dimensions[3].outline_level == 2
        assert sheet.sheet_properties.outlinePr.summaryBelow is False
        assert sheet.sheet_format.outlineLevelRow == 2
    finally:
        workbook.close()


def test_merged_book_data_rows_follow_sections(tmp_path):
    """Объединённая книга ВОР: структура та же, что у книги комплекта."""
    db = str(tmp_path / "t.db")
    file_id, _groups = _vor_document(db)
    connection = database.init_db(db)
    try:
        report_id = documents_store.add_report(connection, "ВОР", [file_id], file_path=None)
        result = report_merge.merge_reports(connection, [report_id],
                                            root=str(tmp_path / "merged"))
    finally:
        connection.close()
    assert result["status"] == "ok"
    workbook = openpyxl.load_workbook(result["books"][0]["path"])
    try:
        sheet = workbook["Данные"]
        header = [cell.value for cell in sheet[1]]
        section = header.index("Раздел") + 1
        assert sheet.cell(row=2, column=section).value == "ОБОРУДОВАНИЕ"
        assert sheet.cell(row=3, column=section).value == "ОБОРУДОВАНИЕ | Шкафы"
        assert sheet.row_dimensions[2].outline_level == 1
        assert sheet.row_dimensions[3].outline_level == 2
    finally:
        workbook.close()


def test_kzh_book_rows_follow_sections(tmp_path):
    """Книга КЖ: строка-раздел стала колонкой `Раздел`, пункт журнала — уровень 1."""
    db = str(tmp_path / "t.db")
    _file_id, groups = _kzh_document(db)
    books = kit_report.build_kit_reports(groups, out_dir=str(tmp_path / "kits"), db_path=db,
                                         now=dt.datetime(2026, 5, 20, 12, 0, 0))
    book = next(item for item in books if item["doc_type"] == "КЖ")
    workbook = openpyxl.load_workbook(book["path"])
    try:
        sheet = workbook["Данные"]
        header = [cell.value for cell in sheet[1]]
        section = header.index("Раздел") + 1
        point = header.index("ОбозначениеКабеляПро") + 1
        assert sheet.cell(row=2, column=section).value == "КЛ-6кВ"
        assert sheet.cell(row=2, column=point).value == "КЛ-1"
        assert sheet.max_row == 2  # строки-раздела в данных нет
        assert sheet.row_dimensions[2].outline_level == 1
        assert sheet.sheet_properties.outlinePr.summaryBelow is False
    finally:
        workbook.close()


def test_sections_skipped_without_section_column():
    """Лист без колонки `Раздел` (диагностика связи) структуру не получает."""
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.append(["Документ", "Марка"])
    sheet.append(["кж.doc", "ВВГ"])
    assert report_book.apply_section_levels(sheet, ["Документ", "Марка"], 1) == 0
    assert sheet.row_dimensions[2].outline_level in (0, None)
    assert report_book.section_level("") == 0
    assert report_book.section_level("A | B | C") == 3
    book.close()
