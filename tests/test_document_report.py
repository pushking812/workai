"""Книга отчёта по документу: листы `Метаданные`, `Данные`, `Ошибки` (этап 2)."""

from __future__ import annotations

import json

from core import database, document_report, documents_store

KIT_PATH = r"C:\РД\ЕСТ-ПМ-80825-Р-1-СДС\ВОР.docx"


def _tables():
    return [{
        "table_no": 1,
        "headers": ["№ п/п", "Наименование работ"],
        "canonical_headers": ["NПП", "НаименованиеРабот"],
        "rows": [
            {"row_index": 1, "row_no_original": "1", "cells": ["1", "Работа"],
             "canonical": {"NПП": "1", "НаименованиеРабот": "Работа"}},
            {"row_index": 2, "cells": [], "canonical": {}, "is_empty": True},
        ],
    }]


def _setup(tmp_path, with_data=True):
    con = database.init_db(str(tmp_path / "t.db"))
    file_id = database.add_file(con, "b" * 64, KIT_PATH, "ВОР.docx", {
        "doc_code": "ЕСТ-ПМ-80825-Р-1-СДС.ВОР", "revision": "0", "doc_type": "ВОР",
        "revision_date_source": "stamp", "stamp_date": "2026-09-17",
    })
    documents_store.link_file_to_kit(con, file_id)
    if with_data:
        documents_store.save_document_tables(con, file_id, _tables())
        database.update_file_meta(con, "b" * 64, {"mapping_unresolved": ["Хвост"]})
        database.update_file_status(
            con, file_id, "SAVED", error_message="не сопоставлены заголовки: Хвост"
        )
    return con, file_id


def test_report_sheets_rows_and_path(tmp_path):
    import openpyxl

    con, file_id = _setup(tmp_path)
    result = document_report.build_document_report(con, file_id, root=str(tmp_path / "reports"))
    assert result["status"] == "ok"
    assert result["tables"] == 1 and result["rows"] == 2
    assert "ЕСТ-ПМ-80825-Р-1-СДС" in result["path"]

    workbook = openpyxl.load_workbook(result["path"])
    assert workbook.sheetnames == ["Метаданные", "Данные", "Ошибки"]

    meta_rows = list(workbook["Метаданные"].iter_rows(values_only=True))
    assert meta_rows[0] == ("Раздел", "Поле", "Значение")
    meta = {(row[0], row[1]): row[2] for row in meta_rows[1:]}
    assert meta[("Документ", "Файл")] == "ВОР.docx"
    assert meta[("Документ", "Статус")] == "SAVED"
    assert meta[("Штамп", "Шифр документа")] == "ЕСТ-ПМ-80825-Р-1-СДС.ВОР"
    assert meta[("Штамп", "Дата изменения по штампу")] == "2026-09-17"
    assert meta[("Комплект", "Шифр комплекта")] == "ЕСТ-ПМ-80825-Р-1-СДС"
    assert meta[("Обработка", "Строк")] == "2"
    assert meta[("Метаданные JSON", "mapping_unresolved")] == '["Хвост"]'
    assert any(section == "Таблицы" for section, _ in meta)
    assert any(section == "Лист «Данные»" for section, _ in meta)

    data_rows = list(workbook["Данные"].iter_rows(values_only=True))
    assert data_rows[0][:3] == ("Строка", "№ п/п", "Пусто")
    assert data_rows[0][3:5] == ("№ п/п", "Наименование работ")
    assert data_rows[1][3:5] == ("NПП", "НаименованиеРабот")
    assert data_rows[2][0] == 1 and data_rows[2][4] == "Работа"
    assert data_rows[3][2] == "да"  # пустая строка сохранена

    errors = list(workbook["Ошибки"].iter_rows(values_only=True))
    assert any("Хвост" in (row[2] or "") for row in errors)
    workbook.close()


def test_report_requires_saved_data(tmp_path):
    con, file_id = _setup(tmp_path, with_data=False)
    result = document_report.build_document_report(con, file_id, root=str(tmp_path / "reports"))
    assert result["status"] == "error"
    assert "нет сохранённых данных" in result["message"]


def test_report_without_errors_says_no_issues(tmp_path):
    import openpyxl

    con, file_id = _setup(tmp_path)
    connection = con
    connection.execute("UPDATE files SET error_message = NULL WHERE id = ?", (file_id,))
    connection.execute("UPDATE files SET meta_json = ? WHERE id = ?", (json.dumps({}), file_id))
    connection.commit()
    result = document_report.build_document_report(con, file_id, root=str(tmp_path / "reports"))
    workbook = openpyxl.load_workbook(result["path"])
    errors = list(workbook["Ошибки"].iter_rows(values_only=True))
    assert errors[-1][2] == "Замечаний нет"
    workbook.close()
