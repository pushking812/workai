"""Объединённые отчёты (ТЗ §7): книга на тип, лист `Данные` и `Сводная` для ВОР+СО.

Сводную считает Python (`core/pivot.py`), поэтому лист `Сводная` проверяется
значениями и уровнями «Структуры»; Excel при сборке не участвует.
"""

from __future__ import annotations

import datetime as dt

import openpyxl

from api import controller
from api.controller import Controller
from core import cable_link, database, documents_store, kzh, pivot, report_merge
from core import workbook as core_workbook
from core.pq_model import link_table, so_table, vor_table


def _add_file(connection, name, doc_type, cells, canonical, revision="0",
              revision_date="2026-05-20"):
    file_id = database.add_file(
        connection, "h_" + name, f"/x/{doc_type}/{name}", name,
        {"doc_code": "ЕСТ-ПМ-80825-Р-1-АПС", "doc_type": doc_type,
         "revision": revision, "revision_date": revision_date},
    )
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": list(canonical),
        "canonical_headers": list(canonical),
        "rows": [{"row_index": 1, "cells": cells, "canonical": canonical}],
    }])
    return file_id


def _add_file_tables(connection, name, doc_type, tables):
    """Документ из нескольких таблиц: `[(cells, canonical), ...]` по порядку."""
    file_id = database.add_file(
        connection, "h_" + name, f"/x/{doc_type}/{name}", name,
        {"doc_code": "ЕСТ-ПМ-80825-Р-1-АПС", "doc_type": doc_type,
         "revision": "0", "revision_date": "2026-05-20"},
    )
    documents_store.save_document_tables(connection, file_id, [
        {"table_no": number, "headers": list(canonical),
         "canonical_headers": list(canonical),
         "rows": [{"row_index": 1, "cells": cells, "canonical": canonical}]}
        for number, (cells, canonical) in enumerate(tables, 1)])
    return file_id


def _vor_so_report(connection, name, npp="1.11", revision="0", revision_date="2026-05-20"):
    """Отчёт ВОР+СО: пара «по наименованию» — в связи будет одна строка на отчёт."""
    vor_id = _add_file(connection, f"vor_{name}.docx", "ВОР",
                       ["1.8", "Речевой автоинформатор настенный", "шт.", "1", ""],
                       {"NПП": "1.8", "НаименованиеРабот": "Речевой автоинформатор настенный",
                        "ЕдИзм": "шт.", "КолВо": "1", "NППРДСО": ""},
                       revision, revision_date)
    so_id = _add_file(connection, f"so_{name}.docx", "СО",
                      [npp, "Речевой автоинформатор", "шт.", "1"],
                      {"NПП": npp, "НаименованиеИТехХар": "Речевой автоинформатор",
                       "ЕдИзм": "шт.", "КолВо": "1"}, revision, revision_date)
    return documents_store.add_report(connection, "ВОР+СО", [vor_id, so_id], file_path=None)


def _merge(db, report_ids, root):
    connection = database.init_db(db)
    try:
        return report_merge.merge_reports(connection, report_ids, root=root)
    finally:
        connection.close()


def test_merged_vor_so_uses_link_table_with_source(tmp_path):
    """`Данные` книги ВОР+СО — таблица связи (37 + `Источник`) с типами, сводная — Python."""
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
    assert header == ["Источник"] + list(link_table.BOOK_COLUMNS)
    rows = list(sheet.iter_rows(min_row=2, values_only=True))
    assert len(rows) == 2  # по одной паре связи из каждого отчёта
    assert {row[0] for row in rows} == {f"Отчет {first}", f"Отчет {second}"}
    table = sheet.tables[report_merge.DATA_TABLE]
    assert table.ref == f"A1:AL{len(rows) + 1}"
    # ДатаИзм — дата с форматом ДД.ММ.ГГГГ, количества — числа с запятой в дробях
    date_column = header.index("ДатаИзм") + 1
    assert isinstance(sheet.cell(row=2, column=date_column).value, dt.date)
    assert sheet.cell(row=2, column=date_column).number_format == core_workbook.DATE_FORMAT
    amount_column = header.index("КолВо") + 1
    assert sheet.cell(row=2, column=amount_column).value == 1
    assert (sheet.cell(row=2, column=amount_column).number_format
            == core_workbook.INTEGER_FORMAT)
    meta = list(workbook["Метаданные"].iter_rows(values_only=True))
    assert {row[0] for row in meta[1:]} == {f"Отчет {first}", f"Отчет {second}"}
    pivot_sheet = workbook["Сводная"]
    assert [cell.value for cell in pivot_sheet[1]] == list(pivot.HEADERS)
    assert pivot_sheet["A2"].value == "Речевой автоинформатор настенный"
    assert pivot_sheet["B2"].value == 2  # объём ВОР по работе, не по материалам
    assert pivot_sheet["C2"].value == 2  # СуммаСО работы — в строке СуммаВОР
    assert pivot_sheet["C3"].value == 2  # учтённый объём СО по материалу
    assert pivot_sheet["C2"].number_format == core_workbook.INTEGER_FORMAT
    assert pivot_sheet.row_dimensions[3].outline_level == 1
    assert pivot_sheet.row_dimensions[4].outline_level == 2
    workbook.close()


def test_merged_vor_so_splits_kits_of_one_project(tmp_path):
    """Два комплекта одного шифра в объединённой ВОР+СО — отдельные ветки сводной."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        first = _vor_so_report(connection, "a")
        second = _vor_so_report(connection, "b", revision="1", revision_date="2026-09-17")
    finally:
        connection.close()

    result = _merge(db, [first, second], str(tmp_path / "merged"))
    book = next(b for b in result["books"] if b["report_type"] == "ВОР+СО")
    merged = openpyxl.load_workbook(book["path"])
    sheet = merged["Сводная"]
    labels = [sheet.cell(row=number, column=1).value
              for number in range(2, sheet.max_row + 1)]
    assert {"ЕСТ-ПМ-80825-Р-1-АПС, изм. 0, 20.05.2026",
            "ЕСТ-ПМ-80825-Р-1-АПС, изм. 1, 17.09.2026"} <= set(labels)
    assert sheet.row_dimensions[2].outline_level == 0  # комплект — уровень строк
    assert sheet.row_dimensions[3].outline_level == 1  # работа
    merged.close()


def test_merged_vor_so_without_rows_keeps_empty_table_row(tmp_path, monkeypatch):
    """Книга без строк связи: в таблице остаётся пустая строка (иначе Excel не откроет)."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        report_id = _vor_so_report(connection, "a")
    finally:
        connection.close()
    monkeypatch.setattr(report_merge.link_table, "build_book",
                        lambda connection, ids: (list(link_table.BOOK_COLUMNS), []))

    result = _merge(db, [report_id], str(tmp_path / "merged"))
    book = result["books"][0]
    assert book["rows"] == 0
    workbook = openpyxl.load_workbook(book["path"])
    sheet = workbook["Данные"]
    assert [cell.value for cell in sheet[1]] == ["Источник"] + list(link_table.BOOK_COLUMNS)
    assert list(sheet.iter_rows(min_row=2, values_only=True)) == [(None,) * 38]
    assert sheet.tables[report_merge.DATA_TABLE].ref == "A1:AL2"
    workbook.close()


def test_merged_vor_uses_model_rows_and_pivot(tmp_path):
    """ВОР без пары: `Данные` — вывод модели (`ФайлBinary`), сводная по работам ВОР."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        first = _add_file(connection, "vor.docx", "ВОР", ["1.8", "Работа", "шт.", "1", ""],
                          {"NПП": "1.8", "НаименованиеРабот": "Работа", "ЕдИзм": "шт.",
                           "КолВо": "1"})
        second = _add_file(connection, "vor2.docx", "ВОР",
                           ["2.1", "Работа с объёмами", "м3 м3 м3", "17,6 6,1 11,5", ""],
                           {"NПП": "2.1", "НаименованиеРабот": "Работа с объёмами",
                            "ЕдИзм": "м3 м3 м3", "КолВо": "17,6 6,1 11,5"})
        report_id = documents_store.add_report(connection, "ВОР", [first, second], file_path=None)
    finally:
        connection.close()

    result = _merge(db, [report_id], str(tmp_path / "merged"))
    book = result["books"][0]
    assert book["pivot"] is True
    merged = openpyxl.load_workbook(book["path"])
    assert merged.sheetnames == ["Метаданные", "Данные", "Сводная", "Ошибки"]
    sheet = merged["Данные"]
    header = [cell.value for cell in sheet[1]]
    assert header == ["Источник"] + list(vor_table.COLUMNS)
    # вычисляемые моделью столбцы, а не только канонические роли документа
    assert {"Раздел", "ДопКолВО", "ЛистыРД", "NППРДСО", "Проверка"} <= set(header)
    assert report_merge.DATA_TABLE in sheet.tables
    amount_column = header.index("КолВо") + 1
    amounts = [sheet.cell(row=number, column=amount_column).value
               for number in range(2, sheet.max_row + 1)]
    assert amounts == [1, 17.6]  # «17,6 6,1 11,5» разобрано моделью
    assert sheet.cell(row=2, column=amount_column).number_format == core_workbook.INTEGER_FORMAT
    extra_column = header.index("ДопКолВО") + 1
    assert sheet.cell(row=3, column=extra_column).value == "6,1 м3 | 11,5 м3"
    pivot_sheet = merged["Сводная"]
    # Сводная ВОР: колонка `Пункт` (номер из модели) и суммы ВОР.
    assert [cell.value for cell in pivot_sheet[1]] == [
        pivot.NUMBER_HEADER, pivot.ROW_HEADER, "СуммаВОР"]
    assert (pivot_sheet["A2"].value, pivot_sheet["B2"].value, pivot_sheet["C2"].value) == (
        "1.8", "Работа", 1)
    assert (pivot_sheet["A3"].value, pivot_sheet["C3"].value) == ("2.1", 17.6)
    assert pivot_sheet["B4"].value == pivot.TOTAL_LABEL
    merged.close()


def test_merged_vor_pivot_keeps_kit_sections_and_numbers(tmp_path):
    """Сводная объединённого ВОР: комплект -> раздел -> пункты, колонка `Пункт`."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        kit_id = documents_store.get_or_create_kit(
            connection, "ЕСТ-ПМ-80825-Р-1-АПС", 1, folder="РД/АПС", kit_date="2026-05-20")
        names = ["NПП", "НаименованиеРабот", "ЕдИзм", "КолВо"]
        file_id = database.add_file(
            connection, "h_vor.docx", "/x/ВОР/vor.docx", "vor.docx",
            {"doc_code": "ЕСТ-ПМ-80825-Р-1-АПС", "doc_type": "ВОР",
             "revision": "1", "revision_date": "2026-05-20"},
        )
        # Одна таблица: строка-раздел и пункт под ней (раздел ставит модель ВОР).
        documents_store.save_document_tables(connection, file_id, [{
            "table_no": 1, "headers": list(names), "canonical_headers": list(names),
            "rows": [
                {"row_index": 1, "cells": ["", "1. Оборудование", "", ""],
                 "canonical": {"НаименованиеРабот": "1. Оборудование"}},
                {"row_index": 2, "cells": ["1.1", "Монтаж прибора", "шт.", "2"],
                 "canonical": {"NПП": "1.1", "НаименованиеРабот": "Монтаж прибора",
                               "ЕдИзм": "шт.", "КолВо": "2"}},
            ]}])
        documents_store.set_file_kit(connection, file_id, kit_id)
        report_id = documents_store.add_report(connection, "ВОР", [file_id],
                                              kit_id=kit_id, file_path=None)
    finally:
        connection.close()

    result = _merge(db, [report_id], str(tmp_path / "merged"))
    merged = openpyxl.load_workbook(result["books"][0]["path"])
    try:
        sheet = merged["Сводная"]
        assert [cell.value for cell in sheet[1]] == [
            pivot.NUMBER_HEADER, pivot.ROW_HEADER, "СуммаВОР"]
        # комплект -> раздел -> пункт: уровни структуры и номер пункта
        assert sheet["B2"].value.startswith("ЕСТ-ПМ-80825-Р-1-АПС")
        assert (sheet["A3"].value, sheet["B3"].value) == (None, "1. Оборудование")
        assert (sheet["A4"].value, sheet["B4"].value, sheet["C4"].value) == (
            "1.1", "Монтаж прибора", 2)
        assert sheet["B5"].value == "Итог по разделу 1. Оборудование"
        assert sheet["B6"].value.startswith("Итог по комплекту")
        assert sheet["B7"].value == pivot.TOTAL_LABEL
        assert [sheet.row_dimensions[number].outline_level for number in range(2, 8)] == [
            0, 1, 2, 1, 0, 0]
    finally:
        merged.close()


def test_merged_vor_keeps_rows_of_all_document_tables(tmp_path):
    """Строки всех таблиц документа попадают в `Данные` (раньше бралась только первая)."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        file_id = _add_file_tables(connection, "vor.docx", "ВОР", [
            (["1.1", "Работа 1", "шт.", "1", ""],
             {"NПП": "1.1", "НаименованиеРабот": "Работа 1", "ЕдИзм": "шт.", "КолВо": "1"}),
            (["2.1", "Работа 2", "шт.", "3", ""],
             {"NПП": "2.1", "НаименованиеРабот": "Работа 2", "ЕдИзм": "шт.", "КолВо": "3"}),
        ])
        report_id = documents_store.add_report(connection, "ВОР", [file_id], file_path=None)
    finally:
        connection.close()

    result = _merge(db, [report_id], str(tmp_path / "merged"))
    merged = openpyxl.load_workbook(result["books"][0]["path"])
    sheet = merged["Данные"]
    header = [cell.value for cell in sheet[1]]
    names_column = header.index("НаименованиеРабот") + 1
    tables_column = header.index("Таблица") + 1
    names = [sheet.cell(row=number, column=names_column).value
             for number in range(2, sheet.max_row + 1)]
    tables = [sheet.cell(row=number, column=tables_column).value
              for number in range(2, sheet.max_row + 1)]
    assert names == ["Работа 1", "Работа 2"]
    assert tables == [1, 2]
    merged.close()


def test_merged_so_uses_model_columns(tmp_path):
    """СО: `Данные` — модель `ФайлBinary` (вычисляемые `КлючСО`, `РазделНПП`)."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        file_id = _add_file(connection, "so.docx", "СО",
                            ["1.8", "Прибор", "шт.", "2"],
                            {"NПП": "1.8", "НаименованиеИТехХар": "Прибор",
                             "ЕдИзм": "шт.", "КолВо": "2"})
        report_id = documents_store.add_report(connection, "СО", [file_id], file_path=None)
    finally:
        connection.close()

    result = _merge(db, [report_id], str(tmp_path / "merged"))
    merged = openpyxl.load_workbook(result["books"][0]["path"])
    sheet = merged["Данные"]
    header = [cell.value for cell in sheet[1]]
    assert header == ["Источник"] + list(so_table.COLUMNS)
    assert {"Раздел", "РазделНПП", "Комплект", "КлючСО", "Проверка"} <= set(header)
    row = dict(zip(header, [cell.value for cell in sheet[2]]))
    assert row["НаименованиеИТехХар"] == "Прибор"
    assert row["КолВо"] == 2
    assert row["КлючСО"]  # ключ пункта СО посчитан моделью
    amount_column = header.index("КолВо") + 1
    assert sheet.cell(row=2, column=amount_column).number_format == core_workbook.INTEGER_FORMAT
    merged.close()


def test_merged_kzh_uses_book_columns(tmp_path):
    """КЖ: `Данные` — канонический состав журнала (`core.kzh`), без отброшенных колонок."""
    db = str(tmp_path / "t.db")
    dropped = "ПроходЧерез|Трубу|Обозначение"
    values = ["КЛ-1", "Щит", "Прибор", "1", "ВВГ", "3х2,5", "12,5"]
    connection = database.init_db(db)
    try:
        file_id = _add_file_tables(connection, "kzh.docx", "КЖ", [
            (values + ["Т1"], dict(zip(list(kzh.KZH_ORDER) + [dropped], values + ["Т1"]))),
        ])
        report_id = documents_store.add_report(connection, "КЖ", [file_id], file_path=None)
    finally:
        connection.close()

    result = _merge(db, [report_id], str(tmp_path / "merged"))
    book = result["books"][0]
    assert book["report_type"] == "КЖ"
    merged = openpyxl.load_workbook(book["path"])
    assert merged.sheetnames == ["Метаданные", "Данные", "Сводная", "Ошибки"]
    header = [cell.value for cell in merged["Данные"][1]]
    assert header == ["Источник"] + list(kzh.COLUMNS)
    assert dropped not in header
    length_column = header.index("КабельПровод|ПоПроекту|ДлинаМ") + 1
    assert merged["Данные"].cell(row=2, column=length_column).value == 12.5
    # Сводная книги КЖ — раздел → тип кабеля → марка и жильность, с итогами.
    pivot_sheet = merged["Сводная"]
    assert [cell.value for cell in pivot_sheet[1]] == list(kzh.PIVOT_HEADERS)
    assert pivot_sheet["A2"].value == "ВВГ"
    assert (pivot_sheet["A3"].value, pivot_sheet["B3"].value, pivot_sheet["C3"].value) == \
        ("3х2,5", 12.5, 1)
    assert pivot_sheet["A4"].value == "Итог по типу ВВГ"
    assert pivot_sheet["A5"].value == "Общий итог"
    merged.close()


def test_merged_cable_link_book_has_pairs_and_pivot(tmp_path):
    """Объединённая книга `КЖ+СО`: пары журнала и спецификации, сводная по марке и сечению."""
    db = str(tmp_path / "t.db")
    values = ["КЛ-1", "Щит", "Прибор", "1", "ВВГнг(А)-LS", "3х2,5", "10"]
    canonical_so = {"NПП": "1", "НаименованиеИТехХар": "Кабель ВВГнг(А)-LS",
                    "ТипМаркаОбозначение": "ВВГнг(А)-LS 3х2,5", "ЕдИзм": "м", "КолВо": "10"}
    connection = database.init_db(db)
    try:
        kzh_id = _add_file_tables(connection, "kzh.docx", "КЖ", [(values, dict(zip(kzh.KZH_ORDER, values)))])
        so_id = _add_file_tables(
            connection, "so.docx", "СО",
            [(["1", "Кабель ВВГнг(А)-LS", "ВВГнг(А)-LS 3х2,5", "м", "10"], canonical_so)])
        report_id = documents_store.add_report(connection, "КЖ+СО", [kzh_id, so_id], file_path=None)
    finally:
        connection.close()

    result = _merge(db, [report_id], str(tmp_path / "merged"))
    assert result["status"] == "ok"
    book = result["books"][0]
    assert book["report_type"] == "КЖ+СО" and book["rows"] == 1
    merged = openpyxl.load_workbook(book["path"])
    try:
        assert merged.sheetnames == [
            "Метаданные", "Данные", "Итоговая", "Сводная",
            "Пересечение", "Только_в_СО", "Только_в_КЖ", "Ошибки"]
        # `Данные` — плоская связь: строка журнала слева, строка спецификации справа.
        header = [cell.value for cell in merged["Данные"][1]]
        assert header[:5] == ["Источник", "Документ", "Таблица", "Строка", "Раздел"]
        assert header[-3:] == ["Статус", "Режим", "КлючСО"]
        row = dict(zip(header, [cell.value for cell in merged["Данные"][2]]))
        assert (row["Источник"], row["Статус"], row["Режим"]) == ("Отчет 1", "объёмы совпали", "ключ")
        assert row["КабельПровод|ПоПроекту|ДлинаМ"] == 10
        assert (row["СО_NПП"], float(row["СО_КолВо"])) == ("1", 10)
        # `Итоговая` — пары с суммами по марке и сечению (бывший `Данные`).
        summary_sheet = merged["Итоговая"]
        assert [cell.value for cell in summary_sheet[1]] == \
            ["Источник"] + list(cable_link.LINK_COLUMNS)
        summary_row = [cell.value for cell in summary_sheet[2]]
        assert (summary_row[1], summary_row[3], summary_row[5], summary_row[6]) == \
            ("объёмы совпали", "ВВГнг(А)-LS", 10, 10)
        assert row["КлючСО"] == summary_row[8]
        assert merged["Пересечение"].max_row == 2
        assert merged["Только_в_СО"].max_row == 1 and merged["Только_в_КЖ"].max_row == 1
        pivot_sheet = merged["Сводная"]
        assert [cell.value for cell in pivot_sheet[1]] == list(cable_link.PIVOT_HEADERS)
        assert pivot_sheet["A2"].value == "ВВГнг(А)-LS"
        assert (pivot_sheet["A3"].value, pivot_sheet["B3"].value, pivot_sheet["C3"].value) == \
            ("3x2.5", 10, 10)
        # Общий стиль сводных: итог по марке и «Общий итог» в конце.
        assert pivot_sheet["D3"].value == 0
        assert pivot_sheet["E3"].value == 1
        assert pivot_sheet["A4"].value == "Итог по марке ВВГнг(А)-LS"
        assert pivot_sheet["A5"].value == pivot.TOTAL_LABEL
    finally:
        merged.close()


def test_merged_vor_so_errors_are_model_diagnostics(tmp_path):
    """`Ошибки` книги `ВОР+СО` — диагностика связи модели, как в книге комплекта."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        report_id = _vor_so_report(connection, "a")
    finally:
        connection.close()

    result = _merge(db, [report_id], str(tmp_path / "merged"))
    book = next(b for b in result["books"] if b["report_type"] == "ВОР+СО")
    merged = openpyxl.load_workbook(book["path"])
    try:
        sheet = merged["Ошибки"]
        header = [cell.value for cell in sheet[1]]
        assert header == list(report_merge.MODEL_ERRORS_HEADER)
        rows = list(sheet.iter_rows(min_row=2, values_only=True))
        assert rows and {row[0] for row in rows} == {f"Отчет {report_id}"}
        # пара ВОР↔СО найдена по наименованию — это замечание модели, а не документа
        kinds = {row[header.index("ТипПроблемы")] for row in rows}
        assert kinds == {"связь по наименованию"}
        assert all(row[header.index("Пояснение")] for row in rows)
        # дата — значением с форматом, как на `Данные` и в книге комплекта
        date_column = header.index("ДатаИзм") + 1
        assert isinstance(sheet.cell(row=2, column=date_column).value, dt.date)
        assert sheet.cell(row=2, column=date_column).number_format == core_workbook.DATE_FORMAT
        assert sheet.freeze_panes == "A2"
    finally:
        merged.close()


def test_merged_kzh_errors_add_journal_repeats(tmp_path):
    """`Ошибки` книги `КЖ`: замечания документов плюс повторы обозначений кабеля."""
    db = str(tmp_path / "t.db")
    values = ["КЛ-1", "Щит", "Прибор", "1", "ВВГ", "3х2,5", "12,5"]
    connection = database.init_db(db)
    try:
        file_id = _add_file_tables(connection, "kzh.docx", "КЖ", [
            (values, dict(zip(kzh.KZH_ORDER, values))),
            (values[:6] + ["7,5"], dict(zip(kzh.KZH_ORDER, values[:6] + ["7,5"]))),
        ])
        report_id = documents_store.add_report(connection, "КЖ", [file_id], file_path=None)
    finally:
        connection.close()

    result = _merge(db, [report_id], str(tmp_path / "merged"))
    merged = openpyxl.load_workbook(result["books"][0]["path"])
    try:
        sheet = merged["Ошибки"]
        assert [cell.value for cell in sheet[1]] == list(report_merge.DOCUMENT_ERRORS_HEADER)
        rows = list(sheet.iter_rows(min_row=2, values_only=True))
        assert len(rows) == 1  # одна позиция повторяется в двух строках журнала
        source, document, note = rows[0]
        assert (source, document) == (f"Отчет {report_id}", "kzh.docx")
        assert note.startswith("КЛ-1: обозначение повторяется")
    finally:
        merged.close()


def test_merged_cable_link_errors_list_mismatched_pairs(tmp_path):
    """`Ошибки` книги `КЖ+СО`: пары, где объёмы не совпали, плюс повторы обозначений."""
    db = str(tmp_path / "t.db")
    kzh_values = ["КЛ-1", "Щит", "Прибор", "1", "ВВГнг(А)-LS", "3х2,5", "10"]
    canonical_so = {"NПП": "1", "НаименованиеИТехХар": "Кабель ВВГнг(А)-LS",
                    "ТипМаркаОбозначение": "ВВГнг(А)-LS 3х2,5", "ЕдИзм": "м", "КолВо": "5"}
    connection = database.init_db(db)
    try:
        kzh_id = _add_file_tables(connection, "kzh.docx", "КЖ",
                                  [(kzh_values, dict(zip(kzh.KZH_ORDER, kzh_values)))])
        so_id = _add_file_tables(
            connection, "so.docx", "СО",
            [(["1", "Кабель ВВГнг(А)-LS", "ВВГнг(А)-LS 3х2,5", "м", "5"], canonical_so)])
        report_id = documents_store.add_report(connection, "КЖ+СО", [kzh_id, so_id], file_path=None)
    finally:
        connection.close()

    result = _merge(db, [report_id], str(tmp_path / "merged"))
    merged = openpyxl.load_workbook(result["books"][0]["path"])
    try:
        sheet = merged["Ошибки"]
        assert [cell.value for cell in sheet[1]] == list(report_merge.CABLE_ERRORS_HEADER)
        rows = list(sheet.iter_rows(min_row=2, values_only=True))
        assert len(rows) == 1
        source, label, note = rows[0]
        assert source == f"Отчет {report_id}"
        assert label.startswith("ВВГнг(А)-LS")
        assert note == "в КЖ больше: 10 м в КЖ, 5 м в СО"
        assert sheet.freeze_panes == "A2"
    finally:
        merged.close()


def test_merged_errors_sheet_keeps_header_without_remarks(tmp_path):
    """Замечаний нет — лист `Ошибки` держит шапку и строку-заглушку (как книги комплекта)."""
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
    merged = openpyxl.load_workbook(result["books"][0]["path"])
    try:
        sheet = merged["Ошибки"]
        assert [cell.value for cell in sheet[1]] == list(report_merge.DOCUMENT_ERRORS_HEADER)
        assert sheet.max_row == 2
        assert sheet.cell(row=2, column=3).value == "Замечаний нет"
    finally:
        merged.close()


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
