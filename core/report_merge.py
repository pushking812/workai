"""Объединённые отчёты (ТЗ §7): книги по типам из отчётов разных комплектов.

Тип выбирать не нужно: берутся выделенные отчёты (любых типов и комплектов),
группируются по `report_type`, на каждый тип собирается отдельная книга.
Листы: `Метаданные`, `Данные`, `Сводная`, `Ошибки`; в таблицах колонка `Источник`
(ссылка на отчёт, из которого пришла строка).

`Ошибки` повторяет лист книги комплекта того же типа: у ВОР и СО — замечания
документов, у КЖ — они же плюс повторы обозначений кабеля, у `ВОР+СО` —
диагностика связи модели (`core.pq_model.sheets.ERROR_COLUMNS`: дубли номеров,
спорные пары, «ВОР без доли»), у `КЖ+СО` — пары, где объёмы или марка не совпали
(`core.cable_link.error_rows`).

`Данные` — вывод модели Python, то есть результат обработки, как лист `ФайлBinary`
в шаблонах Power Query: у ВОР и СО строки `core.pq_model` с вычисляемыми полями
(`Раздел`, `ДопКолВО`, `ЛистыРД`, `NППРДСО`, `Проверка`), у КЖ — канонический
состав журнала (`core.kzh`), у `ВОР+СО` — таблица связи `Связь_ВОР_СО`
(`core.pq_model.link_table.BOOK_COLUMNS`: 34 колонки эталона + тип, код и
поставщик СО; ТЗ п. 7.3.2). Модель читает все таблицы
документа (`core.pq_model.common.document_rows`), а не только первую. Модель типа
выбирает `core.kit_rows.model_table`, поэтому объединённая книга и книга
комплекта показывают одни и те же обработанные данные. Типы без модели (СВОР и
прочие) остаются строками документа с колонками `Документ | Файл | Пусто`.

Сводную считает Python (`core/pivot.py`) по тем же строкам листа `Данные`:
у `ВОР+СО` строки сводной идут комплект → работа → материал → строка СО
(группировка — Excel «Структура»; ключ `core.pivot.KIT_KEY`, чтобы комплекты
одного шифра не сливались), у `ВОР` и `СО` сводная одного уровня: работы ВОР
(`СуммаВОР`) и материалы СО (`СуммаСО`). Даты и количества пишутся значениями,
не текстом: `DD.MM.YYYY`, `#,##0.############` (целым — `#,##0`), локаль только
ru_RU.
"""

from __future__ import annotations

import datetime as dt
import os
from typing import Any

from core import cable_link, database, documents_store, kit_rows, pivot, report_book
from core.doc_types import CABLE_LOG, SPEC, VOR
from core.pq_model import build as pq_build
from core.pq_model import link_table
from core.pq_model import sheets as model_sheets

MERGED_ROOT = os.path.join("data", "reports", "_merged")
# Листы и оформление — общие с книгами комплекта (`core.report_book`).
SHEET_META = report_book.SHEET_META
SHEET_DATA = report_book.SHEET_DATA
SHEET_PIVOT = report_book.SHEET_PIVOT
SHEET_ERRORS = report_book.SHEET_ERRORS
# Тип отчёта, у которого данные — таблица связи, а лист `Сводная` повторяет сводную книги ВОР+СО.
LINKED_TYPE = "ВОР+СО"
# Связь кабельного журнала со спецификацией: данные — пары `core.cable_link`.
CABLE_LINKED_TYPE = "КЖ+СО"
# Типы, которые в объединённую книгу не входят: `КЖ-ПОМ` — срез журнала по
# справочнику помещений, а у объединённой книги общего справочника нет
# (решения 05.12). Тип возвращается в ключе `skipped` (`merge_reports`).
UNMERGED_TYPES: dict[str, str] = {
    kit_rows.ROOM_TYPE: "объединённая книга КЖ-ПОМ не собирается"}
# Имя таблицы-списка листа `Данные`: её читает M-запрос сводной (`scripts/merged_pivot.ps1`).
# Имя не совпадает с именем листа: Excel не даёт таблице имя, занятое листом.
DATA_TABLE = "ДанныеОбъединённые"
# Вид сводной у ВОР и СО: колонка суммы, колонка строки, номер пункта и комплект.
PIVOT_SUM: dict[str, str] = {VOR: "СуммаВОР", SPEC: "СуммаСО"}
PIVOT_NAME: dict[str, str] = {VOR: "НаименованиеРабот", SPEC: "НаименованиеИТехХар"}
AMOUNT_COLUMN = "КолВо"
PIVOT_NUMBER = "NПП"
PIVOT_SECTION = "Раздел"
# Шапки листов `Метаданные` и `Ошибки`: дополняются строками отчётов.
META_HEADER = ("Источник", "Тип отчёта", "Комплект", "Файл отчёта", "Документ", "Дата")
# `Ошибки` объединённой книги — шапка книги комплекта того же типа плюс ведущая
# колонка `Источник`: у ВОР/СО/КЖ и прочих типов — замечания документов, у `ВОР+СО` —
# диагностика связи модели (`core.pq_model.sheets.ERROR_COLUMNS`), у `КЖ+СО` — пары,
# где объёмы или марка не совпали (`core.cable_link.ERROR_HEADER`).
DOCUMENT_ERRORS_HEADER = ("Источник", "Документ", "Замечание")
MODEL_ERRORS_HEADER = ("Источник",) + tuple(model_sheets.ERROR_BOOK_COLUMNS)
CABLE_ERRORS_HEADER = ("Источник",) + tuple(cable_link.ERROR_HEADER)
# Колонки листа `Данные` для типов без модели (`_document_rows`).
DOCUMENT_COLUMNS = ("Документ", "Файл", "Пусто")


def _kit_label(connection: Any, report: dict[str, Any]) -> str:
    kit = documents_store.get_kit(connection, report.get("kit_id")) or {}
    parts = [kit.get("code") or ""]
    if kit:
        parts.append(f"изм. {kit.get('revision')}")
        if kit.get("kit_date"):
            parts.append(str(kit["kit_date"])[:10])
    return ", ".join(part for part in parts if part)


def _collect(connection: Any, report: dict[str, Any], report_type: str) -> dict[str, Any]:
    """Метаданные, ошибки и метка комплекта одного отчёта.

    Строки листа `Данные` собирает `_report_rows`: у отчёта `ВОР+СО` это таблица
    связи, у остальных — вывод модели Python по документам этого отчёта.
    """
    source = "Отчет %s" % report["id"]
    kit_label = _kit_label(connection, report)
    meta_rows: list[list[str]] = []
    error_rows: list[list[str]] = []
    for file_id in report.get("source_document_ids") or []:
        document = database.get_file_by_id(connection, int(file_id))
        if document is None:
            continue
        meta_rows.append([source, report_type, kit_label, report.get("file_path") or "",
                          document.get("path") or "",
                          str(report.get("created_at") or "")]
                         + kit_rows.stamp_row(document))
        for name, message in kit_rows.document_errors(connection, [int(file_id)]):
            error_rows.append([source, name, message])
    return {"meta": meta_rows, "errors": error_rows, "kit": kit_label}


def _link_rows(connection: Any, report: dict[str, Any]) -> tuple[list[str], list[list[Any]]]:
    """Строки `Связь_ВОР_СО` одного отчёта с ведущей колонкой `Источник`.

    Связь считается по документам своего отчёта: отчёты одного типа лежат в разных
    комплектах (ТЗ п. 7.2), поэтому строки комплектов не перемешиваются.
    """
    ids = [int(i) for i in report.get("source_document_ids") or []]
    columns, rows = link_table.build_book(connection, ids)
    source = "Отчет %s" % report["id"]
    return ["Источник"] + list(columns), [[source] + list(row) for row in rows]


def _document_rows(connection: Any, report: dict[str, Any]) -> tuple[list[str], list[list[Any]]]:
    """Строки документа для типов без модели (СВОР и прочие).

    Модели обработки у таких типов нет (СВОР отложен), поэтому лист `Данные` —
    сохранённые строки документа из **всех** его таблиц (`documents_store.load_tables`,
    а не только первой). Колонки — `Документ | Файл | Пусто` плюс канонические
    имена, объединённые по документам отчёта в порядке появления.
    """
    columns: list[str] = list(DOCUMENT_COLUMNS)
    items: list[tuple[list[Any], dict[str, Any]]] = []
    for file_id in report.get("source_document_ids") or []:
        document = database.get_file_by_id(connection, int(file_id))
        if document is None:
            continue
        filename = document.get("filename") or ""
        for table in documents_store.load_tables(connection, int(file_id)):
            for row in documents_store.load_rows(connection, table["id"]):
                canonical = row.get("canonical") or {}
                for name in canonical:
                    if name not in columns:
                        columns.append(name)
                items.append(([filename, str(file_id), "да" if row.get("is_empty") else ""],
                              canonical))
    names = columns[len(DOCUMENT_COLUMNS):]
    return columns, [prefix + [canonical.get(name, "") for name in names]
                     for prefix, canonical in items]


def _report_rows(connection: Any, report: dict[str, Any],
                 report_type: str) -> tuple[list[str], list[list[Any]]]:
    """Колонки и строки листа `Данные` одного отчёта (без колонки `Источник`).

    ВОР, СО и КЖ — вывод модели Python (`kit_rows.model_table`): вычисляемые
    столбцы и строки всех таблиц документа, как лист `ФайлBinary` шаблонов PQ.
    Типы без модели — сохранённые строки документа (`_document_rows`).
    """
    ids = [int(i) for i in report.get("source_document_ids") or []]
    columns, rows = kit_rows.model_table(connection, report_type, ids)
    if columns:
        return columns, rows
    return _document_rows(connection, report)


def _cable_link_sheet(connection: Any, report: dict[str, Any]) -> dict[str, Any]:
    """Связь КЖ–СО одного отчёта: плоская таблица строк и пары с суммами.

    Источники отчёта `КЖ+СО` — журналы и спецификации комплекта; документы
    делятся по типу из БД. Связь считает `core.cable_link.sheet` по сохранённым
    данным, поэтому объединённая книга и книга комплекта показывают одно и то же:
    `columns`/`rows` — лист `Данные` (строка КЖ — строка СО, ведущая колонка
    `Источник`), `pair_columns`/`pair_rows` — лист `Итоговая`, `records` — записи
    пар для сводной и сводки статусов.
    """
    kzh_ids: list[int] = []
    so_ids: list[int] = []
    for file_id in report.get("source_document_ids") or []:
        document = database.get_file_by_id(connection, int(file_id)) or {}
        target = kzh_ids if document.get("doc_type") == CABLE_LOG else so_ids
        target.append(int(file_id))
    link_info = cable_link.sheet(connection, kzh_ids, so_ids)
    source = "Отчет %s" % report["id"]
    return {
        "columns": ["Источник"] + list(link_info["columns"]),
        "rows": [[source] + list(row) for row in link_info["rows"]],
        "pair_columns": ["Источник"] + list(cable_link.LINK_COLUMNS),
        "pair_rows": [[source] + [record.get(name) for name in cable_link.LINK_COLUMNS]
                      for record in link_info["records"]],
        "records": link_info["records"],
        "kzh_columns": link_info.get("kzh_columns") or [],
        "kzh_rows": link_info.get("kzh_rows") or [],
    }


def _model_error_rows(connection: Any, report: dict[str, Any]) -> list[list[Any]]:
    """Строки листа `Ошибки` отчёта `ВОР+СО` — диагностика связи модели.

    Колонки — `sheets.ERROR_COLUMNS` (`Ошибки.pq`): дубли номеров, спорные пары,
    строки ВОР без пары, связь без даты и по наименованию. Считает
    `core.pq_model` по документам отчёта, поэтому объединённая книга и книга
    комплекта показывают одни и те же замечания.
    """
    ids = [int(i) for i in report.get("source_document_ids") or []]
    columns, rows = pq_build("errors_ranked", connection, ids)
    return [[report_book.model_value(name, value) for name, value in zip(columns, row)]
            for row in rows]


def _journal_repeats(columns: list[str], rows: list[list[Any]]) -> list[tuple[str, str, str]]:
    """Повторы обозначений кабеля в журнале: `(документ, обозначение, текст)`.

    Берётся из `core.kzh.duplicate_notes` — те же повторы, что на `Ошибки` книг
    `КЖ` и `КЖ+СО` комплекта; порядок колонок каждая книга задаёт сама
    (у `КЖ` первым идёт документ, у `КЖ+СО` — обозначение).
    """
    from core import kzh

    return kzh.duplicate_notes(columns, rows)


def merge_reports(
    connection: Any, report_ids: list[int], root: str | None = None, now: dt.datetime | None = None
) -> dict[str, Any]:
    """Собирает объединённые книги: одна на каждый тип среди выделенных отчётов.

    Типы из `UNMERGED_TYPES` (`КЖ-ПОМ`) не собираются и возвращаются в `skipped`
    с причиной; остальные — по книге на тип.
    """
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
    skipped: list[dict[str, str]] = []
    for report_type, items in sorted(by_type.items()):
        if report_type in UNMERGED_TYPES:
            skipped.append({"report_type": report_type,
                            "message": UNMERGED_TYPES[report_type]})
            continue
        path = os.path.join(root, "%s_%s.xlsx" % (report_book.safe(report_type), stamp))
        rows = _build_book(connection, path, report_type, items)
        books.append({"path": path, "report_type": report_type,
                      "reports": len(items), "rows": rows,
                      "pivot": True})
    result: dict[str, Any] = {"status": "ok", "books": books}
    if skipped:
        result["skipped"] = skipped
    return result


def _build_book(connection: Any, path: str, report_type: str,
                reports: list[dict[str, Any]]) -> int:
    """Книга одного типа: метаданные, данные с `Источник`, сводная, ошибки.

    `Данные` — вывод модели Python (`_report_rows`): то, что в шаблонах PQ лежит на
    листе `ФайлBinary`, у `ВОР+СО` — таблица связи `Связь_ВОР_СО`, у `КЖ+СО` —
    плоская связь «строка журнала — строка спецификации» (`core.cable_link`).
    Сводная считается по тем же строкам листа: у `ВОР+СО` связь (`core.pivot.build`,
    ключ — комплект), у `КЖ+СО` — марка и сечение кабеля, у `ВОР` и `СО` один
    уровень (`core.pivot.build_flat`). Даты и количества пишутся значениями:
    `DD.MM.YYYY`, `#,##0.############` (целым — `#,##0`), локаль только ru_RU.

    У `КЖ+СО` кроме сводной есть `Итоговая` (пары с суммами по марке и сечению,
    `core.cable_link.LINK_COLUMNS`) и листы отладки `Пересечение`, `Только_в_СО`,
    `Только_в_КЖ` — те же строки `Данные`, отобранные по статусу и режиму пары
    (`core.cable_link.SHEETS`).
    """
    import openpyxl

    linked = report_type == LINKED_TYPE
    cable_linked = report_type == CABLE_LINKED_TYPE
    # Типы, где `Данные` — модель: у них значения уже типизированы (дата — серийник).
    model_based = not linked and not cable_linked and (
        report_type in kit_rows.MODEL_BY_TYPE or report_type == CABLE_LOG)
    # После колонок книги — штамп документа целиком, как в книге комплекта.
    meta_rows: list[list[str]] = [list(META_HEADER) + list(kit_rows.STAMP_HEADER)]
    errors_header = (MODEL_ERRORS_HEADER if linked else
                     CABLE_ERRORS_HEADER if cable_linked else DOCUMENT_ERRORS_HEADER)
    error_rows: list[list[Any]] = []
    columns: list[str] = ["Источник"]
    items: list[tuple[str, dict[str, Any]]] = []
    # Комплект каждой строки `items` и журналы КЖ — уровни сводной КЖ (по этапам).
    kits_of_items: list[str] = []
    journal_ids: list[int] = []
    link_columns: list[str] = []
    link_rows: list[list[Any]] = []
    records: list[dict[str, Any]] = []
    # Связь КЖ–СО: плоские строки для `Данные`, пары для `Итоговой`.
    cable_columns: list[str] = []
    cable_rows: list[list[Any]] = []
    cable_pair_columns: list[str] = []
    cable_pair_rows: list[list[Any]] = []
    cable_records: list[dict[str, Any]] = []
    name_column = PIVOT_NAME.get(report_type)
    for report in reports:
        collected = _collect(connection, report, report_type)
        meta_rows.extend(collected["meta"])
        source = "Отчет %s" % report["id"]
        if linked:
            # `Ошибки` ВОР+СО — диагностика модели, как в книге комплекта.
            error_rows.extend([[source] + list(row)
                               for row in _model_error_rows(connection, report)])
            link_columns, rows = _link_rows(connection, report)
            link_rows.extend(rows)
            continue
        if cable_linked:
            link_info = _cable_link_sheet(connection, report)
            # `Ошибки` КЖ+СО — пары с расхождением и повторы обозначений журнала
            # (обозначение первым: шапка `cable_link.ERROR_HEADER`).
            repeats = [[code, "%s: %s" % (document, text)]
                       for document, code, text in _journal_repeats(
                           link_info["kzh_columns"], link_info["kzh_rows"])]
            error_rows.extend([[source] + list(row) for row in cable_link.error_rows(
                link_info["records"], repeats)])
            cable_columns = link_info["columns"]
            cable_rows.extend(link_info["rows"])
            cable_pair_columns = link_info["pair_columns"]
            cable_pair_rows.extend(link_info["pair_rows"])
            cable_records.extend(link_info["records"])
            continue
        # Типы с замечаниями документов: ВОР, СО, КЖ и прочие.
        error_rows.extend([[source] + list(row) for row in collected["errors"]])
        header, rows = _report_rows(connection, report, report_type)
        if report_type == CABLE_LOG:
            # Повторы обозначений кабеля — как на `Ошибки` книги КЖ: документ первым.
            error_rows.extend([[source, document, "%s: %s" % (code, text)]
                               for document, code, text in _journal_repeats(header, rows)])
        for name in header:
            if name not in columns:
                columns.append(name)
        if report_type == CABLE_LOG:
            journal_ids.extend(int(i) for i in report.get("source_document_ids") or [])
        for row in rows:
            values = dict(zip(header, row))
            items.append((source, values))
            kits_of_items.append(collected["kit"] or source)
            name = values.get(name_column) if name_column else None
            amount = values.get(AMOUNT_COLUMN)
            # строки разделов и пустые строки документа в сводную не идут
            if name and amount not in (None, ""):
                records.append({"Комплект": collected["kit"],
                                "Раздел": values.get(PIVOT_SECTION) or "",
                                "Пункт": values.get(PIVOT_NUMBER) or "",
                                "Строка": name, "Объём": amount})

    book = openpyxl.Workbook()
    meta_sheet = book.active
    meta_sheet.title = SHEET_META
    for line in meta_rows:
        meta_sheet.append(line)

    data_sheet = book.create_sheet(SHEET_DATA)
    if linked or cable_linked:
        sheet_columns = link_columns if linked else cable_columns
        sheet_rows = link_rows if linked else cable_rows
        value_of = report_book.typed if linked else report_book.model_value
        data_sheet.append(sheet_columns)
        for row in sheet_rows:
            data_sheet.append([row[0]] + [value_of(name, value)
                                          for name, value in zip(sheet_columns[1:], row[1:])])
        if not sheet_rows:
            data_sheet.append([""] * len(sheet_columns))
        report_book.add_data_table(data_sheet, len(sheet_columns), max(len(sheet_rows), 1),
                                   DATA_TABLE)
        data_formats = report_book.apply_formats if linked else report_book.apply_model_formats
        data_formats(data_sheet, sheet_columns, max(len(sheet_rows), 1))
        report_book.apply_section_levels(data_sheet, sheet_columns, max(len(sheet_rows), 1))
        data_count = len(sheet_rows)
    else:
        value_of = report_book.model_value if model_based else report_book.typed
        data_sheet.append(columns)
        for source, values in items:
            data_sheet.append([source] + [value_of(name, values.get(name))
                                          for name in columns[1:]])
        if not items:
            data_sheet.append([""] * len(columns))
        report_book.add_data_table(data_sheet, len(columns), max(len(items), 1), DATA_TABLE)
        format_rows = (report_book.apply_model_formats if model_based
                       else report_book.apply_formats)
        format_rows(data_sheet, columns, max(len(items), 1))
        report_book.apply_section_levels(data_sheet, columns, max(len(items), 1))
        data_count = len(items)
    data_sheet.freeze_panes = "A2"

    # У `КЖ+СО` перед сводной идёт `Итоговая` с парами (порядок листов книги).
    sheets = [meta_sheet, data_sheet]
    if cable_linked:
        # Пары с суммами — отдельный лист `Итоговая`; `Данные` — строки документов.
        summary_sheet = book.create_sheet(cable_link.SUMMARY_SHEET)
        summary_sheet.append(cable_pair_columns)
        for row in cable_pair_rows:
            summary_sheet.append([row[0]] + [report_book.model_value(name, value)
                                             for name, value in
                                             zip(cable_pair_columns[1:], row[1:])])
        if not cable_pair_rows:
            summary_sheet.append([None] * len(cable_pair_columns))
        report_book.add_data_table(summary_sheet, len(cable_pair_columns),
                                   max(len(cable_pair_rows), 1), cable_link.SUMMARY_TABLE)
        report_book.apply_model_formats(summary_sheet, cable_pair_columns,
                                        max(len(cable_pair_rows), 1))
        summary_sheet.freeze_panes = "A2"
        sheets.append(summary_sheet)

    pivot_sheet = book.create_sheet(SHEET_PIVOT)
    sheets.append(pivot_sheet)
    if linked:
        link_items = [dict(zip(link_columns[1:], row[1:])) for row in link_rows]
        pivot.write_openpyxl_sheet(pivot_sheet,
                                   pivot.build(link_items, key_columns=pivot.KIT_KEY))
    elif cable_linked:
        cable_link.write_pivot_sheet(pivot_sheet, cable_link.pivot_groups(cable_records))
    elif report_type == CABLE_LOG:
        from core import kzh as kzh_model

        # У КЖ сводная своя: [комплект ->] [журнал ->] раздел -> тип кабеля -> марка и
        # жильность. Комплекты (этапы) не складываются: каждый — своя ветка.
        kzh_model.write_pivot_sheet(pivot_sheet, kzh_model.pivot_groups(
            [dict(values, **{kzh_model.PIVOT_KIT: kit})
             for (_source, values), kit in zip(items, kits_of_items)],
            titles=kzh_model.journal_titles(connection, journal_ids)))
    elif report_type in PIVOT_SUM:
        # У ВОР и СО сводная того же вида, что у книг комплекта: комплект ->
        # раздел -> пункты, колонка `Пункт` и исходный порядок строк.
        headers = (pivot.NUMBER_HEADER, pivot.ROW_HEADER, PIVOT_SUM[report_type])
        pivot.write_sections(
            pivot_sheet, pivot.build_sections(records, kit_key="Комплект"), headers)
    else:
        # Прочие типы без модели (СВОР и т. п.): одноуровневая сводная.
        pivot.write_openpyxl_rows(
            pivot_sheet, pivot.sheet_rows_flat(pivot.build_flat(records), 1))

    if cable_linked:
        # Листы отладки — выборки строк `Данные` по статусу и режиму пары.
        for title, select, table in cable_link.SHEETS:
            sheet = book.create_sheet(title)
            selected = getattr(cable_link, select)(cable_rows, cable_columns)
            sheet.append(cable_columns)
            for row in selected:
                sheet.append([row[0]] + [report_book.model_value(name, value)
                                         for name, value in zip(cable_columns[1:], row[1:])])
            if not selected:
                sheet.append([None] * len(cable_columns))
            report_book.add_data_table(sheet, len(cable_columns), max(len(selected), 1), table)
            report_book.apply_model_formats(sheet, cable_columns, max(len(selected), 1))
            report_book.apply_section_levels(sheet, cable_columns, max(len(selected), 1))
            sheet.freeze_panes = "A2"
            sheets.append(sheet)
    errors_sheet = book.create_sheet(SHEET_ERRORS)
    errors_sheet.append(list(errors_header))
    for row in error_rows:
        errors_sheet.append(row)
    if not error_rows:
        errors_sheet.append([""] * (len(errors_header) - 1) + [report_book.NO_ERRORS])
    if linked:
        # Даты и количества диагностики модели — значениями, как в книге комплекта.
        report_book.apply_model_formats(errors_sheet, list(errors_header),
                                        max(len(error_rows), 1))
    if linked or cable_linked:
        errors_sheet.freeze_panes = "A2"
    sheets.append(errors_sheet)

    for sheet in sheets:
        report_book.bold_header(sheet)
        report_book.wrap_line_breaks(sheet)
    book.save(path)
    book.close()
    return data_count
