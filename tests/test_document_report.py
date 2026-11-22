"""Книга отчёта по документу: листы `Метаданные`, `Данные`, `Ошибки` (этап 2).

Структура листа `Данные` проверяется не по константам реализации, а по шапке
документа: набор и порядок колонок должны совпадать с исходным документом,
единственная служебная колонка — `Строка`.
"""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from core import database, document_report, documents_store

ROOT = Path(__file__).resolve().parents[1]
KIT_PATH = r"C:\РД\ЕСТ-ПМ-80825-Р-1-СДС\ВОР.docx"



def _tables(headers=None, canonical=None, rows=None):
    headers = headers or ["№ п/п", "Наименование работ"]
    canonical = canonical or ["NПП", "НаименованиеРабот"]
    rows = rows if rows is not None else [
        {"row_index": 1, "row_no_original": "1", "cells": ["1", "Работа"],
         "canonical": {"NПП": "1", "НаименованиеРабот": "Работа"}},
        {"row_index": 2, "cells": [], "canonical": {}, "is_empty": True},
    ]
    return [{
        "table_no": 1,
        "headers": headers,
        "canonical_headers": canonical,
        "rows": rows,
    }]


def _setup(tmp_path, with_data=True, headers=None, canonical=None, rows=None):
    con = database.init_db(str(tmp_path / "t.db"))
    file_id = database.add_file(con, "b" * 64, KIT_PATH, "ВОР.docx", {
        "doc_code": "ЕСТ-ПМ-80825-Р-1-СДС.ВОР", "revision": "0", "doc_type": "ВОР",
        "revision_date_source": "stamp", "stamp_date": "2026-09-17",
    })
    documents_store.link_file_to_kit(con, file_id)
    if with_data:
        documents_store.save_document_tables(con, file_id, _tables(headers, canonical, rows))
        database.update_file_meta(con, "b" * 64, {"mapping_unresolved": ["Хвост"]})
        database.update_file_status(
            con, file_id, "SAVED", error_message="не сопоставлены заголовки: Хвост"
        )
    return con, file_id


def _sheet_rows(report_path, sheet="Данные"):
    import openpyxl

    workbook = openpyxl.load_workbook(report_path, read_only=True)
    try:
        return [tuple(row) for row in workbook[sheet].iter_rows(values_only=True)]
    finally:
        workbook.close()



def test_dropped_columns_are_visible_in_report(tmp_path):
    """Отброшенные при разборе колонки видны в отчёте: лист `Ошибки` и «Метаданные»."""
    con, file_id = _setup(tmp_path)
    tables = _tables()
    tables[0]["dropped"] = [
        {"header": "Проложен|Марка", "reason": "заготовка по факту, не используется"},
    ]
    documents_store.save_document_tables(con, file_id, tables)
    result = document_report.build_document_report(con, file_id, root=str(tmp_path / "reports"))
    errors = _sheet_rows(result["path"], "Ошибки")
    assert any("не сохранено: Проложен|Марка" in str(row[2]) for row in errors)
    meta = {(row[0], row[1]): row[2] for row in _sheet_rows(result["path"], "Метаданные")[1:]}
    assert meta[("Обработка", "Отброшено колонок")] == "1"
    assert "отброшено: Проложен|Марка" in meta[("Таблицы", "Таблица 1")]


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
    assert data_rows[0] == ("Строка", "№ п/п", "Наименование работ")
    assert data_rows[1][1:] == ("NПП", "НаименованиеРабот")
    assert data_rows[1][0] in ("", None)
    assert data_rows[2] == (1, "1", "Работа")
    assert data_rows[3][0] == 2 and all(value in ("", None) for value in data_rows[3][1:])

    errors = list(workbook["Ошибки"].iter_rows(values_only=True))
    assert any("Хвост" in (row[2] or "") for row in errors)
    workbook.close()


def test_report_requires_saved_data(tmp_path):
    con, file_id = _setup(tmp_path, with_data=False)
    result = document_report.build_document_report(con, file_id, root=str(tmp_path / "reports"))
    assert result["status"] == "error"
    assert "нет сохранённых данных" in result["message"]


def test_columns_equal_document_headers(tmp_path):
    """Инвариант: колонки отчёта = одна служебная «Строка» + шапка документа, без добавок."""
    con, file_id = _setup(tmp_path)
    table = documents_store.load_tables(con, file_id)[0]
    result = document_report.build_document_report(con, file_id, root=str(tmp_path / "reports"))
    rows = _sheet_rows(result["path"])

    assert list(rows[0]) == ["Строка"] + list(table["headers"])
    assert len(rows[0]) == len(table["headers"]) + 1
    assert list(rows[1])[1:] == list(table["canonical_headers"])
    assert len(rows[1]) == len(table["canonical_headers"]) + 1


def test_no_service_number_column_when_document_has_poz(tmp_path):
    """Регресс: «Поз.» уже номер пункта — колонки «№ п/п» в отчёте быть не должно."""
    headers = ["Поз.", "Наименование и техническая характеристика"]
    canonical = ["NПП", "НаименованиеИТехХар"]
    con, file_id = _setup(tmp_path, headers=headers, canonical=canonical, rows=[
        {"row_index": 1, "row_no_original": "1", "cells": ["1", "Щит"],
         "canonical": {"NПП": "1", "НаименованиеИТехХар": "Щит"}},
    ])
    result = document_report.build_document_report(con, file_id, root=str(tmp_path / "reports"))
    rows = _sheet_rows(result["path"])

    assert rows[0] == ("Строка", "Поз.", "Наименование и техническая характеристика")
    assert "№ п/п" not in rows[0]
    assert list(rows[1]).count("NПП") == 1
    assert rows[2] == (1, "1", "Щит")


def test_row_values_keep_document_order_and_empty_rows(tmp_path):
    """Значения строк идут в порядке документа, пустые строки сохраняются."""
    headers = ["Поз.", "Наименование"]
    canonical = ["NПП", "НаименованиеРабот"]
    cells = [["1", "Первая"], [], ["3", "Третья"]]
    rows_in = [
        {"row_index": index, "cells": row, "canonical": {},
         "is_empty": not any(row)}
        for index, row in enumerate(cells, start=1)
    ]
    con, file_id = _setup(tmp_path, headers=headers, canonical=canonical, rows=rows_in)
    result = document_report.build_document_report(con, file_id, root=str(tmp_path / "reports"))
    rows = _sheet_rows(result["path"])

    assert [row[0] for row in rows[2:]] == [1, 2, 3]
    for sheet_row, values in zip(rows[2:], cells):
        padded = (values + ["", ""])[:2]
        assert list(sheet_row[1:]) == [value or None for value in padded]


def test_real_document_report_columns_match_parser(tmp_path):
    """Колонки отчёта по реальному документу совпадают с шапкой, которую вернул парсер."""
    from core.documents_import import table_payload
    from core.parsers.docx_parser import extract_tables_from_docx
    from core.parsers.header_profiles import parse_table
    from core.parsers.numbering_fix import numbering_fixed

    documents = sorted((ROOT / "РД").rglob("*.docx"))
    if not documents:
        pytest.skip("в РД/ нет документов")

    parsed = None
    for path in documents[:40]:
        try:
            with numbering_fixed(str(path)) as readable:
                tables = extract_tables_from_docx(readable)
        except Exception:  # noqa: BLE001 — битые файлы пропускаем
            continue
        for table in tables:
            if not table:
                continue
            candidate = parse_table(table)
            if any(header.strip() for header in candidate.headers) and candidate.rows:
                parsed = candidate
                break
        if parsed is not None:
            break
    if parsed is None:
        pytest.skip("не найден документ с таблицей и шапкой")

    con = database.init_db(str(tmp_path / "real.db"))
    file_id = database.add_file(con, "k" * 64, str(documents[0]), "doc.docx", {"doc_type": "ВОР"})
    payload, _ = table_payload(con, parsed, 1)
    documents_store.save_document_tables(con, file_id, [payload])

    result = document_report.build_document_report(con, file_id, root=str(tmp_path / "reports"))
    assert result["status"] == "ok"
    rows = _sheet_rows(result["path"])
    assert list(rows[0]) == ["Строка"] + list(payload["headers"])
    assert [value or "" for value in list(rows[1])[1:]] == list(payload["canonical_headers"])
    assert len(rows) == 2 + len(payload["rows"])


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
