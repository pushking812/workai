"""Объединённые отчёты (ТЗ §7): книги по типам из отчётов разных комплектов.

Тип выбирать не нужно: берутся выделенные отчёты (любых типов и комплектов),
группируются по `report_type`, на каждый тип собирается отдельная книга.
Листы: `Метаданные`, `Данные`, `Сводная`, `Ошибки`; в таблицах колонка `Источник`
(ссылка на отчёт, из которого пришла строка). Состав листов одинаков для всех
типов (ТЗ §7): сводную считает Python (`core/pivot.py`), модель данных, сводная
таблица и Excel при сборке не нужны.

Для отчётов `ВОР+СО` лист `Данные` — объединённая таблица связи: 34 колонки
`core.pq_model.link_table` (эталон запроса `Связь_ВОР_СО`) плюс `Источник`
(ТЗ п. 7.3.2). Строки сводной идут комплект → работа → материал → строка СО,
группировка — Excel «Структура»; комплекты одного шифра разделяются (ключ
`core.pivot.KIT_KEY`). Для `ВОР` и `СО` сводная одного уровня: работы ВОР
(`СуммаВОР`) и материалы СО (`СуммаСО`). Даты и количества пишутся значениями,
не текстом: `DD.MM.YYYY`, `#,##0.############` (целым — `#,##0`), локаль только ru_RU.
"""

from __future__ import annotations

import datetime as dt
import json
import os
import re
from typing import Any

from core import database, documents_store, pivot, workbook
from core.doc_types import SPEC, VOR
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
# Типы с одноуровневой сводной: колонка суммы в листе `Сводная` и колонка строки.
PIVOT_COLUMNS: dict[str, int] = {VOR: 1, SPEC: 2}
PIVOT_NAME: dict[str, str] = {VOR: "НаименованиеРабот", SPEC: "НаименованиеИТехХар"}
AMOUNT_COLUMN = "КолВо"
# Столбцы листа `Данные`, которые пишутся значениями, а не текстом.
DATE_COLUMNS = frozenset({"ДатаИзм"})
NUMBER_COLUMNS = frozenset({"КолВо", "ДопКолВО", "Масса1ЕдКг", "СО_КолВо", "СО_Справочно"})


def _typed(name: str, value: Any) -> Any:
    """Значение ячейки листа `Данные`: дата и количества — значениями, не текстом."""
    if name in DATE_COLUMNS:
        day = pivot.as_date(value)
        return day if day is not None else value
    if name in NUMBER_COLUMNS:
        number = pivot.as_number(value)
        return number if number is not None else value
    return value


def _format(name: str, value: Any) -> str | None:
    """Код формата ячейки листа `Данные`: дата `DD.MM.YYYY`, количества — числом.

    Целым — `INTEGER_FORMAT`: с дробным кодом Excel оставляет запятую («10,»).
    """
    if name in DATE_COLUMNS:
        return workbook.DATE_FORMAT
    if name in NUMBER_COLUMNS:
        number = pivot.as_number(value)
        if number is None:
            return None
        return (workbook.INTEGER_FORMAT if float(number).is_integer()
                else workbook.NUMBER_FORMAT)
    return None


def _apply_formats(sheet: Any, header: list[str], rows: int) -> None:
    """Форматы листа `Данные`: дата `DD.MM.YYYY`, количества числом (ru_RU)."""
    for index, name in enumerate(header, 1):
        for number in range(2, rows + 2):
            cell = sheet.cell(row=number, column=index)
            if cell.value is None:
                continue
            code = _format(name, cell.value)
            if code:
                cell.number_format = code


def _safe(name: Any) -> str:
    """Имя файла из типа отчёта: без символов, запрещённых в именах файлов."""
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
    return {"meta": meta_rows, "data": data_rows, "errors": error_rows,
            "kit": kit_label}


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
                      "pivot": True})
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
    """Книга одного типа: метаданные, данные с `Источник`, сводная, ошибки.

    Для `ВОР+СО` лист `Данные` — объединённая таблица связи (`_link_rows`), сводная
    считается по её строкам (`core.pivot.build`, ключ — комплект). Для `ВОР` и `СО`
    лист `Данные` — строки документов, сводная одного уровня (`core.pivot.build_flat`).
    Даты и количества пишутся значениями: `DD.MM.YYYY`, `#,##0.############`
    (целым — `#,##0`), локаль только ru_RU.
    """
    import openpyxl

    linked = report_type == LINKED_TYPE
    meta_rows: list[list[str]] = [["Источник", "Тип отчёта", "Комплект",
                                   "Файл отчёта", "Документ", "Дата"]]
    error_rows: list[list[str]] = [["Источник", "Документ", "Замечание"]]
    columns: list[str] = ["Источник"] if linked else []
    data: list[tuple[str, str, str, dict[str, str], bool]] = []
    link_rows: list[list[Any]] = []
    records: list[dict[str, Any]] = []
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
            name_column = PIVOT_NAME.get(report_type)
            name = item[3].get(name_column) if name_column else None
            amount = item[3].get(AMOUNT_COLUMN)
            # строки разделов и пустые строки документа в сводную не идут
            if name and amount not in (None, ""):
                records.append({"Группа": collected["kit"], "Строка": name, "Объём": amount})

    book = openpyxl.Workbook()
    meta_sheet = book.active
    meta_sheet.title = SHEET_META
    for line in meta_rows:
        meta_sheet.append(line)

    data_sheet = book.create_sheet(SHEET_DATA)
    if linked:
        data_sheet.append(columns)
        for row in link_rows or [[""] * len(columns)]:
            data_sheet.append([row[0]] + [_typed(name, value)
                                          for name, value in zip(columns[1:], row[1:])])
        _add_data_table(data_sheet, len(columns), max(len(link_rows), 1))
        _apply_formats(data_sheet, columns, max(len(link_rows), 1))
    else:
        header = ["Источник", "Документ", "Файл", "Пусто"] + columns
        data_sheet.append(header)
        if data:
            for source, file_id, filename, canonical, is_empty in data:
                data_sheet.append([source, file_id, filename, "да" if is_empty else ""]
                                  + [_typed(name, canonical.get(name, "")) for name in columns])
        else:
            data_sheet.append([""] * len(header))
        _add_data_table(data_sheet, len(header), max(len(data), 1))
        _apply_formats(data_sheet, header, max(len(data), 1))
    data_sheet.freeze_panes = "A2"

    pivot_sheet = book.create_sheet(SHEET_PIVOT)
    if linked:
        items = [dict(zip(columns[1:], row[1:])) for row in link_rows]
        pivot.write_openpyxl_sheet(pivot_sheet,
                                   pivot.build(items, key_columns=pivot.KIT_KEY))
    else:
        pivot.write_openpyxl_rows(
            pivot_sheet,
            pivot.sheet_rows_flat(pivot.build_flat(records), PIVOT_COLUMNS.get(report_type, 1)))

    sheets = [meta_sheet, data_sheet, pivot_sheet]
    errors_sheet = book.create_sheet(SHEET_ERRORS)
    for line in error_rows if len(error_rows) > 1 else [["", "", "Замечаний нет"]]:
        errors_sheet.append(line)
    sheets.append(errors_sheet)

    for sheet in sheets:
        for cell in sheet[1]:
            cell.font = openpyxl.styles.Font(bold=True)
    book.save(path)
    book.close()
    return len(link_rows) if linked else len(data)
