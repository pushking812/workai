"""Отчёт по документу (этап 2 переработки): xlsx с листами `Метаданные`, `Данные`, `Ошибки`.

Книга строится из БД (`files`, `document_tables`, `document_rows`), исходный
документ не читается. Строки листа `Данные` идут в том же порядке, что в
документе, включая пустые: это нужно для сверки с оригиналом.
"""

from __future__ import annotations

import json
import os
from typing import Any

from core import database, documents_store

REPORTS_ROOT = os.path.join("data", "reports")
SHEET_META = "Метаданные"
SHEET_DATA = "Данные"
SHEET_ERRORS = "Ошибки"
NO_KIT = "без-комплекта"


def _safe_name(name: str) -> str:
    cleaned = "".join(ch if ch not in '\\/:*?"<>|' else "_" for ch in (name or "")).strip()
    return cleaned or NO_KIT


def report_path(connection: Any, file_id: int, root: str = REPORTS_ROOT) -> str:
    """Путь книги отчёта: `<root>/<шифр комплекта>/<id>_<хэш8>.xlsx`."""
    document = database.get_file_by_id(connection, int(file_id))
    if document is None:
        raise LookupError(f"файл {file_id} не найден в базе")
    kit = documents_store.get_kit(connection, document.get("kit_id"))
    hash8 = (document.get("hash") or "")[:8]
    return os.path.join(root, _safe_name((kit or {}).get("code") or NO_KIT),
                        f"{int(file_id)}_{hash8 or 'nohash'}.xlsx")


def _meta(document: dict[str, Any], kit: dict[str, Any] | None,
          tables: list[dict[str, Any]]) -> list[tuple[str, str]]:
    meta = {}
    try:
        meta = json.loads(document.get("meta_json") or "{}")
    except ValueError:
        meta = {}
    kit_label = ""
    if kit:
        kit_label = f"{kit.get('code')}, изм. {kit.get('revision')}, {kit.get('kit_date') or 'без даты'}"
    return [
        ("Поле", "Значение"),
        ("Файл", document.get("filename") or ""),
        ("Путь", document.get("path") or ""),
        ("Хэш", document.get("hash") or ""),
        ("Тип документа", document.get("doc_type") or ""),
        ("Шифр документа", document.get("doc_code") or ""),
        ("Шифр проекта", document.get("project_code") or ""),
        ("Раздел", document.get("section_code") or ""),
        ("Номер изменения", str(document.get("revision") or "")),
        ("Дата изменения", document.get("revision_date") or ""),
        ("Откуда дата", str(meta.get("revision_date_source") or "")),
        ("Статус", document.get("status") or ""),
        ("Комплект", kit_label),
        ("Схема шапки", document.get("schema_hash") or ""),
        ("Таблиц", str(len(tables))),
        ("Строк", str(sum(table.get("rows_count") or 0 for table in tables))),
        ("Ошибка обработки", document.get("error_message") or ""),
        ("Создан", str(document.get("created_at") or "")),
    ]


def _errors(document: dict[str, Any], tables: list[dict[str, Any]],
            rows: list[dict[str, Any]]) -> list[list[str]]:
    meta = {}
    try:
        meta = json.loads(document.get("meta_json") or "{}")
    except ValueError:
        meta = {}
    lines = [["Раздел", "Строка", "Замечание"]]
    if document.get("error_message"):
        lines.append(["Обработка", "", str(document["error_message"])])
    for header in meta.get("mapping_unresolved") or []:
        lines.append(["Шапка", "", f"заголовок без канонической роли: {header}"])
    for value in meta.get("number_issues") or []:
        lines.append(["Нумерация", "", f"сомнительный № п/п: {value}"])
    for row in rows:
        if row.get("number_issue"):
            lines.append(["Строка", str(row["row_index"]),
                          f"№ п/п как в документе: {row['number_issue']}"])
    if len(lines) == 1:
        lines.append(["", "", "Замечаний нет"])
    return lines


def build_document_report(
    connection: Any, file_id: int, path: str | None = None, root: str = REPORTS_ROOT
) -> dict[str, Any]:
    """Собирает книгу отчёта по сохранённым данным документа.

    Возвращает `{'status': 'ok', 'path', 'tables', 'rows'}` или
    `{'status': 'error', 'message'}`. Существующий файл перезаписывается.
    """
    import openpyxl

    document = database.get_file_by_id(connection, int(file_id))
    if document is None:
        return {"status": "error", "message": f"файл {file_id} не найден в базе"}
    tables = documents_store.load_tables(connection, int(file_id))
    if not tables:
        return {"status": "error", "message": "у документа нет сохранённых данных"}

    kit = documents_store.get_kit(connection, document.get("kit_id"))
    target = path or report_path(connection, int(file_id), root)
    folder = os.path.dirname(target)
    if folder:
        os.makedirs(folder, exist_ok=True)

    workbook = openpyxl.Workbook()
    meta_sheet = workbook.active
    meta_sheet.title = SHEET_META
    for name, value in _meta(document, kit, tables):
        meta_sheet.append([name, value])
    meta_sheet.column_dimensions["A"].width = 22
    meta_sheet.column_dimensions["B"].width = 90
    meta_sheet["A1"].font = openpyxl.styles.Font(bold=True)
    meta_sheet["B1"].font = openpyxl.styles.Font(bold=True)

    data_sheet = workbook.create_sheet(SHEET_DATA)
    table = tables[0]
    rows = documents_store.load_rows(connection, table["id"])
    headers = list(table["headers"])
    canonical = list(table["canonical_headers"])
    data_sheet.append(["Строка", "№ п/п", "Пусто"] + headers)
    data_sheet.append(["", "", ""] + canonical)
    for row in rows:
        cells = list(row["cells"]) + [""] * max(0, len(headers) - len(row["cells"]))
        data_sheet.append([
            row["row_index"],
            row.get("row_no_original") or "",
            "да" if row.get("is_empty") else "",
        ] + cells[:len(headers)])
    data_sheet.freeze_panes = "D3"
    data_sheet.column_dimensions["A"].width = 8
    data_sheet.column_dimensions["B"].width = 10
    data_sheet.column_dimensions["C"].width = 7
    data_sheet.row_dimensions[2].font = openpyxl.styles.Font(italic=True)

    errors_sheet = workbook.create_sheet(SHEET_ERRORS)
    for line in _errors(document, tables, rows):
        errors_sheet.append(line)
    errors_sheet.column_dimensions["A"].width = 18
    errors_sheet.column_dimensions["B"].width = 8
    errors_sheet.column_dimensions["C"].width = 100
    errors_sheet["A1"].font = openpyxl.styles.Font(bold=True)

    workbook.save(target)
    workbook.close()
    return {
        "status": "ok",
        "path": target,
        "tables": len(tables),
        "rows": len(rows),
        "sheets": [SHEET_META, SHEET_DATA, SHEET_ERRORS],
    }
