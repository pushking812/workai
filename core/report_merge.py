"""Объединённые отчёты (ТЗ §7): книги по типам из отчётов разных комплектов.

Тип выбирать не нужно: берутся выделенные отчёты (любых типов и комплектов),
группируются по `report_type`, на каждый тип собирается отдельная книга.
Листы: `Метаданные`, `Данные`, `Ошибки`; в таблицах колонка `Источник`
(ссылка на отчёт, из которого пришла строка).

Для отчётов `ВОР+СО` лист `Данные` — объединённая таблица связи: 34 колонки
`core.pq_model.link_table` (эталон запроса `Связь_ВОР_СО`) плюс `Источник`
(ТЗ п. 7.3.2). Лист `Сводная` считает Python (`core/pivot.py`) по этим же строкам:
модель данных, сводная таблица и Excel при сборке не нужны. Строки идут
проект → работа → материал → строка СО, группировка — Excel «Структура».
"""

from __future__ import annotations

import datetime as dt
import json
import os
import re
from typing import Any

from core import database, documents_store, pivot
from core.pq_model import link_table

MERGED_ROOT = os.path.join("data", "reports", "_merged")
SHEET_META = "Метаданные"
SHEET_DATA = "Данные"
SHEET_PIVOT = "Сводная"
SHEET_ERRORS = "Ошибки"
# Тип отчёта, у которого данные — таблица связи, а лист `Сводная` повторяет сводную книги ВОР+СО.
LINKED_TYPE = "ВОР+СО"
# Имя таблицы-списка листа `Данные`: её читает M-запрос сводной (`scripts/merged_pivot.ps1`).
# Имя не совпадает с именем листа: Excel не даёт таблице имя, занятое листом.
DATA_TABLE = "ДанныеОбъединённые"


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


def _collect(connection: Any, report: dict[str, Any], report_type: str,
             with_rows: bool = True) -> dict[str, Any]:
    """Метаданные, строки документов и ошибки одного отчёта.

    `with_rows=False` — строки документов не нужны: у отчёта `ВОР+СО` лист
    `Данные` собирается из таблицы связи (`_link_rows`).
    """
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
        if with_rows:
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


def _link_rows(connection: Any, report: dict[str, Any]) -> tuple[list[str], list[list[Any]]]:
    """Строки `Связь_ВОР_СО` одного отчёта с ведущей колонкой `Источник`.

    Связь считается по документам своего отчёта: отчёты одного типа лежат в разных
    комплектах (ТЗ п. 7.2), поэтому строки комплектов не перемешиваются.
    """
    ids = [int(i) for i in report.get("source_document_ids") or []]
    columns, rows = link_table.build(connection, ids)
    source = "Отчет %s" % report["id"]
    return ["Источник"] + list(columns), [[source] + list(row) for row in rows]


def merge_reports(
    connection: Any, report_ids: list[int], root: str | None = None, now: dt.datetime | None = None
) -> dict[str, Any]:
    """Собирает объединённые книги: одна на каждый тип среди выделенных отчётов."""
    root = root or MERGED_ROOT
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
                      "reports": len(items), "rows": rows,
                      "pivot": report_type == LINKED_TYPE})
    return {"status": "ok", "books": books}


def _add_data_table(sheet: Any, column_count: int, row_count: int) -> None:
    """Таблица-список листа `Данные` — её читает M-запрос сводной (ТЗ п. 7.4)."""
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo

    ref = "A1:%s%d" % (get_column_letter(column_count), row_count + 1)
    table = Table(displayName=DATA_TABLE, ref=ref)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    sheet.add_table(table)


def _build_book(connection: Any, path: str, report_type: str,
                reports: list[dict[str, Any]]) -> int:
    """Книга одного типа: метаданные, данные с колонкой `Источник`, ошибки.

    Для отчёта `ВОР+СО` лист `Данные` — объединённая таблица связи (`_link_rows`),
    а лист `Сводная` считает `core.pivot` по этим же строкам (без пивота и Excel).
    """
    import openpyxl

    linked = report_type == LINKED_TYPE
    meta_rows: list[list[str]] = [["Источник", "Тип отчёта", "Комплект",
                                   "Файл отчёта", "Документ", "Дата"]]
    error_rows: list[list[str]] = [["Источник", "Документ", "Замечание"]]
    columns: list[str] = ["Источник"] if linked else []
    data: list[tuple[str, str, str, dict[str, str], bool]] = []
    link_rows: list[list[Any]] = []
    for report in reports:
        collected = _collect(connection, report, report_type, with_rows=not linked)
        meta_rows.extend(collected["meta"])
        error_rows.extend(collected["errors"])
        if linked:
            header, rows = _link_rows(connection, report)
            columns = header
            link_rows.extend(rows)
            continue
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
    if linked:
        data_sheet.append(columns)
        # таблица из одной шапки ломает книгу в Excel (0x800A03EC) — держим пустую строку
        for row in link_rows or [[""] * len(columns)]:
            data_sheet.append(row)
        _add_data_table(data_sheet, len(columns), max(len(link_rows), 1))
    else:
        data_sheet.append(["Источник", "Документ", "Файл", "Пусто"] + columns)
        for source, file_id, filename, canonical, is_empty in data:
            data_sheet.append([source, file_id, filename, "да" if is_empty else ""]
                              + [canonical.get(name, "") for name in columns])
    data_sheet.freeze_panes = "A2"

    sheets = [meta_sheet, data_sheet]
    if linked:
        pivot_sheet = workbook.create_sheet(SHEET_PIVOT)
        pivot.write_openpyxl_sheet(pivot_sheet, pivot.build(link_rows, columns))
        sheets.append(pivot_sheet)
    errors_sheet = workbook.create_sheet(SHEET_ERRORS)
    for line in error_rows if len(error_rows) > 1 else [["", "", "Замечаний нет"]]:
        errors_sheet.append(line)
    sheets.append(errors_sheet)

    for sheet in sheets:
        for cell in sheet[1]:
            cell.font = openpyxl.styles.Font(bold=True)
    workbook.save(path)
    workbook.close()
    return len(link_rows) if linked else len(data)

