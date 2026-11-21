"""Объединённые отчёты (ТЗ §7): книги по типам из отчётов разных комплектов.

Тип выбирать не нужно: берутся выделенные отчёты (любых типов и комплектов),
группируются по `report_type`, на каждый тип собирается отдельная книга.
Листы: `Метаданные`, `Данные`, `Ошибки`; в таблицах колонка `Источник`
(ссылка на отчёт, из которого пришла строка).
"""

from __future__ import annotations

import datetime as dt
import json
import os
import re
from typing import Any

from core import database, documents_store

MERGED_ROOT = os.path.join("data", "reports", "_merged")
SHEET_META = "Метаданные"
SHEET_DATA = "Данные"
SHEET_ERRORS = "Ошибки"


def _safe(name: Any) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\s]+', "_", str(name or "")).strip("_")
    return cleaned or "отчет"


def _kit_label(connection: Any, report: dict[str, Any]) -> str:
    kit = documents_store.get_kit(connection, report.get("kit_id")) or {}
    parts = [kit.get("code") or ""]
    if kit:
        parts.append(f"изм. {kit.get('revision')}")
        if kit.get("kit_date"):
            parts.append(str(kit["kit_date"])[:10])
    return ", ".join(part for part in parts if part)


def _collect(connection: Any, report: dict[str, Any], report_type: str) -> dict[str, Any]:
    """Метаданные, строки и ошибки одного отчёта."""
    source = "Отчет %s" % report["id"]
    kit_label = _kit_label(connection, report)
    meta_rows: list[list[str]] = []
    data_rows: list[tuple[str, str, str, dict[str, str], bool]] = []
    error_rows: list[list[str]] = []
    for file_id in report.get("source_document_ids") or []:
        document = database.get_file_by_id(connection, int(file_id))
        if document is None:
            continue
        filename = document.get("filename") or ""
        meta_rows.append([source, report_type, kit_label, report.get("file_path") or "",
                          filename, str(report.get("created_at") or "")])
        document_data = documents_store.load_document(connection, int(file_id))
        for row in document_data.get("rows") or []:
            data_rows.append((source, str(file_id), filename, row.get("canonical") or {},
                              bool(row.get("is_empty"))))
        if document.get("error_message"):
            error_rows.append([source, filename, str(document["error_message"])])
        try:
            meta = json.loads(document.get("meta_json") or "{}")
        except ValueError:
            meta = {}
        for header in meta.get("mapping_unresolved") or []:
            error_rows.append([source, filename, "заголовок без роли: %s" % header])
        for issue in meta.get("number_issues") or []:
            error_rows.append([source, filename, "сомнительный № п/п: %s" % issue])
    return {"meta": meta_rows, "data": data_rows, "errors": error_rows}


def merge_reports(
    connection: Any, report_ids: list[int], root: str = MERGED_ROOT, now: dt.datetime | None = None
) -> dict[str, Any]:
    """Собирает объединённые книги: одна на каждый тип среди выделенных отчётов."""
    reports = []
    for report_id in dict.fromkeys(int(i) for i in report_ids or []):
        report = documents_store.get_report(connection, report_id)
        if report is not None:
            reports.append(report)
    if not reports:
        return {"status": "error", "message": "Отчёты не выбраны или не найдены"}

    by_type: dict[str, list[dict[str, Any]]] = {}
    for report in reports:
        by_type.setdefault(report.get("report_type") or "Отчет", []).append(report)

    stamp = (now or dt.datetime.now()).strftime("%Y%m%d_%H%M%S")
    os.makedirs(root, exist_ok=True)
    books: list[dict[str, Any]] = []
    for report_type, items in sorted(by_type.items()):
        path = os.path.join(root, "%s_%s.xlsx" % (_safe(report_type), stamp))
        rows = _build_book(connection, path, report_type, items)
        books.append({"path": path, "report_type": report_type,
                      "reports": len(items), "rows": rows})
    return {"status": "ok", "books": books}


def _build_book(connection: Any, path: str, report_type: str,
                reports: list[dict[str, Any]]) -> int:
    """Книга одного типа: метаданные, данные с колонкой `Источник`, ошибки."""
    import openpyxl

    meta_rows: list[list[str]] = [["Источник", "Тип отчёта", "Комплект",
                                   "Файл отчёта", "Документ", "Дата"]]
    error_rows: list[list[str]] = [["Источник", "Документ", "Замечание"]]
    columns: list[str] = []
    data: list[tuple[str, str, str, dict[str, str], bool]] = []
    for report in reports:
        collected = _collect(connection, report, report_type)
        meta_rows.extend(collected["meta"])
        error_rows.extend(collected["errors"])
        for item in collected["data"]:
            for name in item[3]:
                if name not in columns:
                    columns.append(name)
            data.append(item)

    workbook = openpyxl.Workbook()
    meta_sheet = workbook.active
    meta_sheet.title = SHEET_META
    for line in meta_rows:
        meta_sheet.append(line)

    data_sheet = workbook.create_sheet(SHEET_DATA)
    data_sheet.append(["Источник", "Документ", "Файл", "Пусто"] + columns)
    for source, file_id, filename, canonical, is_empty in data:
        data_sheet.append([source, file_id, filename, "да" if is_empty else ""]
                          + [canonical.get(name, "") for name in columns])
    data_sheet.freeze_panes = "A2"

    errors_sheet = workbook.create_sheet(SHEET_ERRORS)
    for line in error_rows if len(error_rows) > 1 else [["", "", "Замечаний нет"]]:
        errors_sheet.append(line)

    for sheet in (meta_sheet, data_sheet, errors_sheet):
        for cell in sheet[1]:
            cell.font = openpyxl.styles.Font(bold=True)
    workbook.save(path)
    workbook.close()
    return len(data)

