"""Отчёт по документу (этап 2 переработки): xlsx с листами `Метаданные`, `Данные`, `Ошибки`.

Книга строится из БД (`files`, `document_tables`, `document_rows`), исходный
документ не читается. Строки листа `Данные` идут в том же порядке, что в
документе, включая пустые: это нужно для сверки с оригиналом.
"""

from __future__ import annotations

import datetime as dt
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


def _fmt(value: Any) -> str:
    """Значение для ячейки: None -> '', списки и словари -> JSON, bool -> да/нет."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "да" if value else "нет"
    if isinstance(value, (list, dict, tuple)):
        return json.dumps(value, ensure_ascii=False) if value else ""
    return str(value)


def _file_stat(path: str) -> tuple[str, str]:
    """Размер и дата изменения файла на диске (пусто, если файла нет)."""
    try:
        stat = os.stat(path)
    except OSError:
        return "", ""
    size = f"{stat.st_size:,}".replace(",", " ")
    changed = dt.datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M")
    return size, changed


def _meta(connection: Any, document: dict[str, Any], kit: dict[str, Any] | None,
          tables: list[dict[str, Any]]) -> list[tuple[str, str, str]]:
    """Все метаданные документа: что есть в `files`, `meta_json`, комплекте и схеме."""
    try:
        meta = json.loads(document.get("meta_json") or "{}")
    except ValueError:
        meta = {}
    size, changed = _file_stat(document.get("path") or "")
    schema = None
    if document.get("schema_hash"):
        schema = database.get_schema(connection, document["schema_hash"])
    rows: list[tuple[str, str, str]] = [("Раздел", "Поле", "Значение")]

    def add(section: str, name: str, value: Any) -> None:
        rows.append((section, name, _fmt(value)))

    add("Документ", "Запись в базе", document.get("id"))
    add("Документ", "Файл", document.get("filename"))
    add("Документ", "Путь", document.get("path"))
    add("Документ", "Размер, байт", size)
    add("Документ", "Изменён на диске", changed)
    add("Документ", "Хэш SHA-256", document.get("hash"))
    add("Документ", "Тип документа", document.get("doc_type"))
    add("Документ", "Статус", document.get("status"))
    add("Документ", "Актуальная версия", document.get("is_current"))
    add("Документ", "Группа вариантов", document.get("variant_group"))
    add("Документ", "Добавлен в базу", document.get("created_at"))

    add("Штамп", "Шифр документа", document.get("doc_code"))
    add("Штамп", "Шифр проекта", document.get("project_code"))
    add("Штамп", "Раздел", document.get("section_code"))
    add("Штамп", "Номер изменения", document.get("revision"))
    add("Штамп", "Дата изменения", document.get("revision_date"))
    add("Штамп", "Откуда дата", meta.get("revision_date_source"))
    add("Штамп", "Дата изменения по штампу", meta.get("stamp_date"))
    add("Штамп", "Статус штампа", document.get("stamp_status"))
    add("Штамп", "Лист", document.get("sheet"))
    add("Штамп", "Всего листов", document.get("sheets_total"))
    add("Штамп", "Сырые данные штампа", document.get("stamp_raw"))

    if kit:
        add("Комплект", "Шифр комплекта", kit.get("code"))
        add("Комплект", "Номер изменения", kit.get("revision"))
        add("Комплект", "Дата комплекта", kit.get("kit_date"))
        add("Комплект", "Папка комплекта", kit.get("folder"))
        add("Комплект", "Запись комплекта", kit.get("id"))

    add("Обработка", "Схема шапки", document.get("schema_hash"))
    add("Обработка", "Таблиц", len(tables))
    add("Обработка", "Строк", sum(table.get("rows_count") or 0 for table in tables))
    add("Обработка", "Отброшено колонок",
        sum(len(table.get("dropped") or []) for table in tables))
    add("Обработка", "Ошибка обработки", document.get("error_message"))

    if schema:
        add("Схема шапки", "Сырые заголовки", schema.get("raw_headers"))
        add("Схема шапки", "Нормализованные заголовки", schema.get("normalized_headers"))
        mapping = schema.get("mapping") or {}
        add("Схема шапки", "Сопоставлено ролей", f"{len(mapping)} из {len(schema.get('normalized_headers') or [])}")
        add("Схема шапки", "Сопоставление", mapping)

    for table in tables:
        headers = ", ".join(header for header in table.get("headers") or [] if header)
        dropped = ", ".join(
            f"{item.get('header')} ({item.get('reason')})" for item in table.get("dropped") or []
        )
        add("Таблицы", f"Таблица {table.get('table_no')}",
            f"строк {table.get('rows_count')}; шапка: {headers or '—'}"
            + (f"; отброшено: {dropped}" if dropped else ""))

    if meta:
        for key, value in meta.items():
            add("Метаданные JSON", key, value)

    add("Лист «Данные»", "Строка 1 шапки", "как в документе (оригинальные заголовки)")
    add("Лист «Данные»", "Строка 2 шапки", "канонические роли, по ним строятся связи")
    add("Лист «Данные»", "Колонка A", "номер строки в документе, включая пустые строки")
    return rows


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
    for table in tables:
        for item in table.get("dropped") or []:
            lines.append(["Шапка", "", f"не сохранено: {item.get('header')} — {item.get('reason')}"])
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
    for section, name, value in _meta(connection, document, kit, tables):
        meta_sheet.append([section, name, value])
    meta_sheet.column_dimensions["A"].width = 18
    meta_sheet.column_dimensions["B"].width = 26
    meta_sheet.column_dimensions["C"].width = 95
    for cell in meta_sheet[1]:
        cell.font = openpyxl.styles.Font(bold=True)
    meta_sheet.freeze_panes = "A2"

    data_sheet = workbook.create_sheet(SHEET_DATA)
    table = tables[0]
    rows = documents_store.load_rows(connection, table["id"])
    headers = list(table["headers"])
    canonical = list(table["canonical_headers"])
    # Колонка A — только номер строки в документе (нужен для пустых строк).
    # Дальше — колонки строго как в документе: служебных «№ п/п»/«Пусто» нет,
    # иначе номер пункта дублировался (в шапке уже есть «Поз.» или «№ п/п»).
    data_sheet.append(["Строка"] + headers)
    data_sheet.append([""] + canonical)
    for row in rows:
        cells = list(row["cells"]) + [""] * max(0, len(headers) - len(row["cells"]))
        data_sheet.append([row["row_index"]] + cells[:len(headers)])
    data_sheet.freeze_panes = "B3"
    data_sheet.column_dimensions["A"].width = 8
    for cell in data_sheet[2]:
        cell.font = openpyxl.styles.Font(italic=True)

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
