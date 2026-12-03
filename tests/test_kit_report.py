"""Одиночные отчёты комплекта: книги собирает Python, запросов в них нет.

Проверяется главное отличие от прежней сборки: книга создаётся с нуля (openpyxl),
а не копией шаблона Power Query, поэтому в архиве нет `xl/connections.xml`,
`xl/queryTables/*` и `customXml/*`. Состав листов — как у объединённых отчётов
(`core.report_merge`): `Метаданные | Данные | Ошибки`, у `ВОР+СО` дополнительно
`Сводная | Пересечение | Только_в_СО | Только_в_ВОР`.
"""

from __future__ import annotations

import datetime as dt
import zipfile

import openpyxl
import pytest

from api.controller import Controller
from core import database, documents_store, kit_report, kit_rows, kzh, versions
from core import workbook as core_workbook

KIT_CODE = "ЕСТ-ПМ-80825-Р-1-АПС"
DATE_SERIAL = 46162  # 2026-05-20


def _add_file(connection, name, doc_type, headers, canonical):
    file_id = database.add_file(
        connection, "h_" + name, f"/x/{KIT_CODE}/ИЗМ0/{name}", name,
        {"doc_code": f"{KIT_CODE}.{doc_type}", "doc_type": doc_type, "revision": "0",
         "revision_date": "2026-05-20", "stamp_status": "OK"},
    )
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": list(headers),
        "canonical_headers": list(canonical),
        "rows": [{"row_index": 1, "cells": [str(i) for i in range(len(headers))],
                  "canonical": canonical}],
    }])
    return file_id


@pytest.fixture()
def kit(tmp_path):
    """Комплект из одного ВОР и одного СО с данными в БД."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        vor = _add_file(connection, "вор.docx", "ВОР",
                        ["№ п/п", "Наименование работ", "Ед. изм.", "Кол-во"],
                        {"NПП": "1.8", "НаименованиеРабот": "Монтаж прибора",
                         "ЕдИзм": "шт.", "КолВо": "2", "NППРДСО": ""})
        so = _add_file(connection, "со.doc", "СО",
                       ["Поз.", "Наименование и техническая характеристика", "Ед. изм.", "Кол-во"],
                       {"NПП": "1.8", "НаименованиеИТехХар": "Прибор",
                        "ЕдИзм": "шт.", "КолВо": "2"})
    finally:
        connection.close()
    return db, [vor, so]


def _groups(db, file_ids):
    connection = database.init_db(db)
    try:
        groups, skipped = kit_rows.collect_groups(connection, file_ids)
    finally:
        connection.close()
    assert skipped == []
    return groups


def _build(db, file_ids, root, monkeypatch):
    monkeypatch.setattr(kit_report, "REPORTS_KITS_ROOT", str(root))
    return kit_report.build_kit_reports(_groups(db, file_ids), db_path=db,
                                        now=dt.datetime(2026, 5, 20, 12, 0, 0))


def _sheet_names(path):
    book = openpyxl.load_workbook(path, read_only=True)
    try:
        return book.sheetnames
    finally:
        book.close()


def test_so_book_pivot_has_kit_level_and_numbers(tmp_path, monkeypatch):
    """Сводная книги СО: раздел -> комплект («в составе:») -> пункты, колонка `Пункт`."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        names = ["NПП", "НаименованиеИТехХар", "ЕдИзм", "КолВо"]
        file_id = database.add_file(
            connection, "h_so.doc", f"/x/{KIT_CODE}/ИЗМ0/со.doc", "со.doc",
            {"doc_code": f"{KIT_CODE}.СО", "doc_type": "СО", "revision": "0",
             "revision_date": "2026-05-20", "stamp_status": "OK"},
        )
        # Одна таблица: раздел, комплект «в составе:» и его пункт.
        documents_store.save_document_tables(connection, file_id, [{
            "table_no": 1, "headers": list(names), "canonical_headers": list(names),
            "rows": [
                {"row_index": 1, "cells": ["", "Кабельная продукция", "", ""],
                 "canonical": {"НаименованиеИТехХар": "Кабельная продукция"}},
                {"row_index": 2,
                 "cells": ["3.1", "ОКЛ «Спецкаблайн» в составе:", "к-т", "1"],
                 "canonical": {"NПП": "3.1", "НаименованиеИТехХар": "ОКЛ «Спецкаблайн» в составе:",
                               "ЕдИзм": "к-т", "КолВо": "1"}},
                {"row_index": 3, "cells": ["3.1.1", "Кабель огнестойкий 1х2х0,5", "м", "10"],
                 "canonical": {"NПП": "3.1.1", "НаименованиеИТехХар": "Кабель огнестойкий 1х2х0,5",
                               "ЕдИзм": "м", "КолВо": "10"}},
            ]}])
    finally:
        connection.close()

    books = _build(db, [file_id], tmp_path / "kits", monkeypatch)
    book = next(item for item in books if item["doc_type"] == "СО")
    workbook = openpyxl.load_workbook(book["path"])
    try:
        sheet = workbook["Сводная"]
        assert [cell.value for cell in sheet[1]] == ["Пункт", "Названия строк", "СуммаСО"]
        # раздел -> комплект со своей строкой -> пункт комплекта
        assert sheet["B2"].value == "Кабельная продукция"
        assert (sheet["A3"].value, sheet["B3"].value, sheet["C3"].value) == (
            "3.1", "ОКЛ «Спецкаблайн» в составе:", 1)
        assert (sheet["A4"].value, sheet["C4"].value) == ("3.1.1", 10)
        assert sheet["B5"].value == "Итог по разделу Кабельная продукция"
        assert sheet["B6"].value == "Общий итог"
        assert [sheet.row_dimensions[number].outline_level for number in range(2, 7)] == [
            0, 1, 2, 0, 0]
    finally:
        workbook.close()


def test_report_books_have_report_sheets_and_no_queries(kit, tmp_path, monkeypatch):
    """Книги комплекта — 4 листа (ВОР/СО со сводной) и 7 (ВОР+СО), без слоя Power Query."""
    db, ids = kit
    books = _build(db, ids, tmp_path / "kits", monkeypatch)
    by_type = {book["doc_type"]: book for book in books}
    assert list(by_type) == ["ВОР", "СО", "ВОР+СО"]
    assert _sheet_names(by_type["ВОР"]["path"]) == ["Метаданные", "Данные", "Сводная", "Ошибки"]
    assert _sheet_names(by_type["СО"]["path"]) == ["Метаданные", "Данные", "Сводная", "Ошибки"]
    assert _sheet_names(by_type["ВОР+СО"]["path"]) == [
        "Метаданные", "Данные", "Сводная", "Пересечение", "Только_в_СО",
        "Только_в_ВОР", "Сводка", "Ошибки"]
    for book in books:
        with zipfile.ZipFile(book["path"]) as archive:
            names = archive.namelist()
        assert [name for name in names if name.startswith("xl/queryTables/")] == []
        assert [name for name in names if name.startswith("customXml/")] == []
        assert "xl/connections.xml" not in names
    folder = kit_rows.kit_folder_name(KIT_CODE, 0, "2026-05-20")
    assert by_type["ВОР"]["path"].endswith(folder + "\\ВОР_20260520_120000.xlsx")


def test_data_sheet_writes_values_and_formats(kit, tmp_path, monkeypatch):
    """Модель отдаёт дату серийником и числа числами: в книге — дата и числа."""
    db, ids = kit
    columns = ["ИдСтроки", "ДатаИзм", "КолВо", "ДопКолВО", "НаименованиеРабот"]
    row = ["7_table_1|2", DATE_SERIAL, 5, "32 шт.", "Монтаж прибора"]
    monkeypatch.setattr(kit_rows, "pq_build",
                        lambda kind, connection, file_ids: (list(columns), [list(row)]))

    books = _build(db, ids, tmp_path / "kits", monkeypatch)
    vor = next(book for book in books if book["doc_type"] == "ВОР")
    book = openpyxl.load_workbook(vor["path"])
    try:
        sheet = book["Данные"]
        assert [cell.value for cell in sheet[1]] == columns
        assert sheet["B2"].value == dt.datetime(2026, 5, 20)
        assert sheet["B2"].number_format == core_workbook.DATE_FORMAT
        assert sheet["C2"].value == 5 and sheet["C2"].number_format == "#,##0"
        assert sheet["D2"].value == "32 шт." and sheet["D2"].number_format == "General"
        assert sheet.tables["ДанныеОтчета"].ref == "A1:E2"
    finally:
        book.close()


def test_empty_model_rows_keep_table_valid(kit, tmp_path, monkeypatch):
    """Нет строк модели — лист `Данные` держит одну пустую строку (иначе Excel не откроет)."""
    db, ids = kit
    monkeypatch.setattr(kit_rows, "pq_build",
                        lambda kind, connection, file_ids: (["ИдСтроки", "КолВо"], []))
    books = _build(db, ids, tmp_path / "kits", monkeypatch)
    vor = next(book for book in books if book["doc_type"] == "ВОР")
    book = openpyxl.load_workbook(vor["path"])
    try:
        sheet = book["Данные"]
        assert [cell.value for cell in sheet[1]] == ["ИдСтроки", "КолВо"]
        assert sheet.tables["ДанныеОтчета"].ref == "A1:B2"
        assert vor["rows"] == 0
    finally:
        book.close()


def test_book_contract_keeps_controller_keys(kit, tmp_path, monkeypatch):
    """Словарь книги сохраняет ключи прежней сборки: окно читает `rows` и версии."""
    db, ids = kit
    books = _build(db, ids, tmp_path / "kits", monkeypatch)
    vor = next(book for book in books if book["doc_type"] == "ВОР")
    for key in ("doc_type", "path", "kits", "files", "rows", "data_rows",
                "unresolved_headers", "ambiguous_versions", "algorithm_version",
                "template_version", "kit_id", "kit_folder", "kit", "errors",
                "pivot_rows"):
        assert key in vor, key
    assert vor["template_version"] == versions.PYTHON_BOOK
    assert vor["algorithm_version"] == versions.algorithm_version("ВОР")
    assert vor["kit"]["code"] == KIT_CODE
    link = next(book for book in books if book["doc_type"] == "ВОР+СО")
    assert link["algorithm_version"] == versions.algorithm_version("ВОР+СО")
    assert link["rows_by_type"] == {"ВОР": 1, "СО": 1}
    # штатная пара ВОР/СО одного комплекта не должна выглядеть «неоднозначной версией»
    assert link["ambiguous_versions"] == []
    assert vor["ambiguous_versions"] == []
    assert isinstance(link["pivot_rows"], int)
    book = openpyxl.load_workbook(link["path"], read_only=True)
    try:
        assert next(book["Сводная"].iter_rows(max_row=1, values_only=True))[0] == "Названия строк"
    finally:
        book.close()


def test_is_python_book_separates_new_and_template_books(kit, tmp_path, monkeypatch):
    """Книга со слоем Power Query (или без листов отчёта) готовой не считается."""
    db, ids = kit
    books = _build(db, ids, tmp_path / "kits", monkeypatch)
    assert kit_report.is_python_book(books[0]["path"]) is True

    legacy = tmp_path / "legacy.xlsx"
    book = openpyxl.Workbook()
    book.active.title = "ФайлBinary"
    book.save(legacy)

    assert kit_report.is_python_book(str(legacy)) is False

    broken = tmp_path / "broken.xlsx"
    broken.write_bytes(b"book")
    assert kit_report.is_python_book(str(broken)) is False


def test_controller_builds_reports_and_rebuilds_template_book(kit, tmp_path, monkeypatch):
    """Кнопка «Сформировать отчеты»: книги Python, старые копии шаблонов пересобираются."""
    db, ids = kit
    monkeypatch.setattr(kit_report, "REPORTS_KITS_ROOT", str(tmp_path / "kits"))
    ctl = Controller(db)
    result = ctl.build_reports(ids)
    assert result["status"] == "ok" and len(result["report_ids"]) == 3

    connection = database.init_db(db)
    try:
        reports = documents_store.list_reports(connection)
        assert {report["report_type"] for report in reports} == {"ВОР", "СО", "ВОР+СО"}
        assert {report["template_version"] for report in reports} == {versions.PYTHON_BOOK}
        assert {row["status"] for row in database.list_files(connection)} == {"PROCESSED"}
        legacy = tmp_path / "legacy.xlsx"
        book = openpyxl.Workbook()
        book.active.title = "ФайлBinary"
        book.save(legacy)
        first = next(report for report in reports if report["report_type"] == "ВОР")
        documents_store.update_report(connection, first["id"], file_path=str(legacy))
    finally:
        connection.close()

    assert ctl.build_reports(ids).get("reused") is not True
    again = ctl.build_reports(ids)
    assert again.get("reused") is True and again["skipped_existing"] == 1


def test_link_book_sources_are_vor_and_so_only(tmp_path, monkeypatch):
    """В комплекте с КЖ отчёт ВОР+СО берёт источники только ВОР и СО (ТЗ п. 7.3.2)."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        vor = _add_file(connection, "вор.docx", "ВОР",
                        ["№ п/п", "Наименование работ", "Ед. изм.", "Кол-во"],
                        {"NПП": "1.8", "НаименованиеРабот": "Монтаж прибора",
                         "ЕдИзм": "шт.", "КолВо": "2"})
        so = _add_file(connection, "со.doc", "СО",
                       ["Поз.", "Наименование и техническая характеристика", "Ед. изм.", "Кол-во"],
                       {"NПП": "1.8", "НаименованиеИТехХар": "Прибор",
                        "ЕдИзм": "шт.", "КолВо": "2"})
        kzh_id = _add_file(connection, "кж.doc", "КЖ", list(kzh.KZH_ORDER),
                           dict(zip(kzh.KZH_ORDER, ["КЛ-1", "Щит", "Прибор", "1",
                                                    "ВВГ", "3х2,5", "12,5"])))
    finally:
        connection.close()

    books = _build(db, [vor, so, kzh_id], tmp_path / "kits", monkeypatch)
    link = next(book for book in books if book["doc_type"] == "ВОР+СО")
    assert link["files"] == 2
    workbook = openpyxl.load_workbook(link["path"])
    try:
        meta = list(workbook["Метаданные"].iter_rows(min_row=2, values_only=True))
        # Колонка «Документ» — полный путь, а не имя файла.
        assert [row[2] for row in meta] == [f"/x/{KIT_CODE}/ИЗМ0/вор.docx",
                                           f"/x/{KIT_CODE}/ИЗМ0/со.doc"]
    finally:
        workbook.close()


