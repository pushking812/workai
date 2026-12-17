"""Одиночные отчёты комплекта: книги на тип документа и общая `ВОР+СО` (ТЗ §6).

Книги собираются openpyxl с нуля — шаблон Power Query не копируется, поэтому ни
запросов, ни соединений, ни M-кода в отчёте нет. Состав и вид листов — как у
объединённых отчётов (`core.report_merge`): `Метаданные`, `Данные`, `Ошибки`;
у `ВОР+СО` ещё `Сводная` и листы диагностики связи `Пересечение`,
`Только_в_СО`, `Только_в_ВОР`; у `КЖ+СО` — `Итоговая` (пары с суммами по марке и
сечению), `Сводная` и те же листы диагностики `Пересечение`, `Только_в_СО`,
`Только_в_КЖ`.

`Данные` — вывод модели Python (`core.pq_model`, сверен с запросами,
`docs/pq_parity.md`): `vor` и `so` — таблица `ФайлBinary` шаблонов, `link` —
таблица `Связь_ВОР_СО` (34 колонки эталона + тип, код и поставщик СО). У кабельного журнала (`КЖ`) `Данные` —
канонический состав `core.kzh` (7 колонок журнала, без прохода через трубу и
бирок). Сводная считается по строкам связи (`core.pivot`), даты и числа
пишутся значениями (локаль ru_RU).

Книги лежат в `data/reports/kits/<шифр>_Изм<N>_<дата>/`; `data/queries` — папка
стенда сверки (`core.query_builder`), где книги остаются копиями шаблонов.
"""

from __future__ import annotations

import datetime as dt
import json
import os
import zipfile
from typing import Any

from core import (cable_link, database, documents_store, etap, kit_rows, pivot, report_book,
                  rooms_book, route_rooms, versions)
from core.doc_types import CABLE_LOG, SPEC, VOR
from core.pq_model import build as pq_build, link_table

REPORTS_KITS_ROOT = os.path.join("data", "reports", "kits")
# Имя таблицы-списка листа `Данные`: Excel не даёт таблице имя, занятое листом.
DATA_TABLE = "ДанныеОтчета"
# Таблица-список листа `Сводка` книги `ВОР+СО`.
SUMMARY_TABLE = "СводкаДанные"
# Листы диагностики связи `ВОР+СО`: лист -> вид модели -> имя таблицы-списка.
LINK_SHEETS: tuple[tuple[str, str, str], ...] = (
    ("Пересечение", "crossing", "ПересечениеДанные"),
    ("Только_в_СО", "only_so", "ТолькоВСОДанные"),
    ("Только_в_ВОР", "only_vor", "ТолькоВВОРДанные"),
)
# Связь кабельного журнала со спецификацией — отдельная книга `КЖ+СО` (core.cable_link):
# её лист `Ошибки` перечисляет пары, где объёмы или марка не совпали. Листы книги
# (`Данные`, `Итоговая`, отладочные) описаны в `core.cable_link.SHEETS`.
CABLE_LINK_ERRORS_HEADER = cable_link.ERROR_HEADER
# Шапки книги комплекта: те же, что у объединённых, но без колонки `Источник`.
META_HEADER = ("Комплект", "Тип отчёта", "Документ", "Файл отчёта", "Дата")
ERRORS_HEADER = ("Документ", "Замечание")
# Сводная книги комплекта (`core.pivot`): тип -> колонка наименования строки.
PIVOT_NAME: dict[str, str] = {VOR: "НаименованиеРабот", SPEC: "НаименованиеИТехХар"}
# Тип -> заголовок колонки суммы в сводной: у ВОР объём работ, у СО — материалов.
PIVOT_SUM: dict[str, str] = {VOR: "СуммаВОР", SPEC: "СуммаСО"}
PIVOT_AMOUNT = "КолВо"
PIVOT_SECTION = "Раздел"
# Колонка номера пункта и уровня комплекта (только у СО).
PIVOT_NUMBER = "NПП"
PIVOT_KIT = "Комплект"


class KitReportError(Exception):
    """Книгу комплекта собрать нельзя: нет документов с моделью отчёта и т. п."""


def book_name(doc_type: str, stamp: str) -> str:
    """Имя книги в папке комплекта: `<тип>_<штамп>.xlsx` (как у книг стенда)."""
    return "%s_%s.xlsx" % (doc_type, stamp)


def report_folder(root: str, group: dict[str, Any]) -> str:
    """Папка книг комплекта: `<шифр>_Изм<N>_<дата>`."""
    return os.path.join(root, kit_rows.kit_folder_name(
        group.get("code"), group.get("revision"), group.get("date")))


def kit_label(group: dict[str, Any]) -> str:
    """Метка комплекта для листа `Метаданные`: шифр, номер изменения и дата."""
    parts = [group.get("code") or ""]
    if group:
        parts.append("изм. %s" % group.get("revision"))
        if group.get("date"):
            parts.append(str(group["date"])[:10])
    return ", ".join(part for part in parts if part)


def is_python_book(path: str) -> bool:
    """Книга собрана этим модулем: листы отчёта есть, слоя Power Query нет."""
    try:
        with zipfile.ZipFile(path) as archive:
            names = archive.namelist()
            if any(name.startswith("xl/queryTables/") or name == "xl/connections.xml"
                   for name in names):
                return False
            work = archive.read("xl/workbook.xml").decode("utf-8")
    except (OSError, KeyError, zipfile.BadZipFile):
        return False
    return all('name="%s"' % sheet in work
               for sheet in (report_book.SHEET_META, report_book.SHEET_DATA,
                             report_book.SHEET_ERRORS))


def room_book_available(db_path: str | None = None) -> bool:
    """Книга `КЖ-ПОМ` возможна: есть файл справочника помещений.

    Без справочника отчёт в план не попадает — иначе `_plan_reports_ready`
    навсегда считал бы комплект с КЖ неготовым (решения 05.12).
    """
    return os.path.isfile(database.reference_db_path(db_path))


def _model(connection: Any, kind: str, file_ids: list[int],
           **options: Any) -> tuple[list[str], list[list[Any]]]:
    """Колонки и строки таблицы модели Python (`core.pq_model.build`).

    `options` передаются в модель как есть: лист `Ошибки` книги `ВОР+СО` получает
    строки СО предыдущего изменения (`so_history`) для причины группового сдвига.
    """
    columns, rows = pq_build(kind, connection, list(file_ids), **options)
    return list(columns), [list(row) if not isinstance(row, dict) else
                           [row.get(name) for name in columns] for row in rows]


def _type_rows(connection: Any, doc_type: str,
               file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    """Колонки и строки книги типа документа — вывод модели (`core.kit_rows`).

    У ВОР и СО строки — модель `ФайлBinary` (`core.pq_model`), у КЖ — канонический
    состав журнала (`core.kzh`) без прохода через трубу и бирок (они остаются
    только в сохранённых данных документа). Выбор модели общий с объединёнными
    отчётами, поэтому живёт в `core.kit_rows.model_table`.
    """
    return kit_rows.model_table(connection, doc_type, file_ids)


def _write_data(sheet: Any, columns: list[str], rows: list[list[Any]],
                table: str) -> int:
    """Лист `Данные`: шапка, значения, таблица-список и форматы; возвращает строки.

    Модель отдаёт дату серийным номером Excel (как запросы PQ), а количества —
    числами: даты пишутся датами `DD.MM.YYYY`, числа — числами. Пустой лист
    держит одну пустую строку: таблицу из одной шапки Excel не открывает.
    """
    header = list(columns)
    sheet.append(header)
    for row in rows:
        sheet.append([report_book.model_value(name, value)
                      for name, value in zip(header, row)])
    if not rows:
        sheet.append([None] * len(header))
    report_book.add_data_table(sheet, len(header), max(len(rows), 1), table)
    report_book.apply_model_formats(sheet, header, max(len(rows), 1))
    report_book.apply_section_levels(sheet, header, max(len(rows), 1))
    sheet.freeze_panes = "A2"
    return len(rows)


def _write_meta(sheet: Any, connection: Any, group: dict[str, Any], doc_type: str,
                file_ids: list[int], path: str, created: str) -> None:
    """Лист `Метаданные`: комплект, тип отчёта, документы-источники и файл книги.

    После колонок книги — штамп документа целиком (`kit_rows.STAMP_HEADER`: шифр,
    изменение, наименование документа, титул, объект, стадия, листы, организация).
    """
    label = kit_label(group)
    book_path = os.path.abspath(path)
    sheet.append(list(META_HEADER) + list(kit_rows.STAMP_HEADER))
    for file_id in file_ids:
        document = database.get_file_by_id(connection, int(file_id)) or {}
        sheet.append([label, doc_type, document.get("path") or "", book_path, created]
                     + kit_rows.stamp_row(document))


def _write_errors(sheet: Any, connection: Any, file_ids: list[int],
                  extra: list[list[str]] | None = None) -> int:
    """Лист `Ошибки` книг ВОР, СО и КЖ: замечания по документам.

    `extra` — замечания по модели книги (у КЖ: повторяющиеся обозначения кабеля),
    строки `[документ, замечание]`. Возвращает число строк.
    """
    rows = kit_rows.document_errors(connection, file_ids) + [list(row) for row in extra or []]
    sheet.append(list(ERRORS_HEADER))
    for row in rows:
        sheet.append(row)
    if not rows:
        sheet.append(["", report_book.NO_ERRORS])
    return len(rows)


def _write_model_errors(sheet: Any, connection: Any, file_ids: list[int],
                        so_history: list[dict[str, Any]] | None = None) -> int:
    """Лист `Ошибки` книги `ВОР+СО`: диагностика связи модели (12 колонок и `Важность`).

    `so_history` — строки СО предыдущего изменения: причина группового сдвига ссылок.
    """
    columns, rows = _model(connection, "errors_ranked", file_ids, so_history=so_history)
    sheet.append(columns)
    for row in rows:
        sheet.append([report_book.model_value(name, value)
                      for name, value in zip(columns, row)])
    if not rows:
        sheet.append([None] * len(columns))
    report_book.apply_model_formats(sheet, columns, max(len(rows), 1))
    sheet.freeze_panes = "A2"
    return len(rows)


def _unresolved_headers(connection: Any, file_ids: list[int]) -> list[str]:
    """Заголовки без канонической роли по документам книги (предупреждение в окне)."""
    names: list[str] = []
    for file_id in dict.fromkeys(int(i) for i in file_ids or []):
        document = database.get_file_by_id(connection, int(file_id)) or {}
        try:
            meta = json.loads(document.get("meta_json") or "{}")
        except ValueError:
            meta = {}
        for header in meta.get("mapping_unresolved") or []:
            if header not in names:
                names.append(header)
    return names


def _book(connection: Any, group: dict[str, Any], doc_type: str, path: str, rows: int,
          source_ids: list[int], check_ids: list[int] | None = None,
          **extra: Any) -> dict[str, Any]:
    """Словарь книги для `Controller` — те же ключи, что у книг стенда.

    `check_ids` — документы для проверки версий и заголовков без роли (по умолчанию
    все источники книги). У книг `ВОР+СО` и `КЖ+СО` источники разных типов,
    поэтому проверка не делается: штатная пара документов комплекта выглядела бы
    неоднозначной.
    """
    ids = [int(i) for i in source_ids]
    checked = ids if check_ids is None else [int(i) for i in check_ids]
    book = {
        "doc_type": doc_type,
        "path": os.path.abspath(path),
        "kits": [{"code": group.get("code"), "revision": group.get("revision"),
                  "date": group.get("date")}],
        "files": len(set(ids)),
        "rows": rows,
        "data_rows": kit_rows.document_rows(connection, ids),
        "unresolved_headers": _unresolved_headers(connection, checked),
        "ambiguous_versions": kit_rows.find_ambiguous_versions(
            kit_rows.version_rows(connection, checked)),
        "algorithm_version": versions.algorithm_version(doc_type),
        "template_version": versions.PYTHON_BOOK,
        "kit_id": group.get("kit_id"),
        "kit_folder": os.path.dirname(os.path.abspath(path)),
        "kit": {"code": group.get("code"), "revision": group.get("revision"),
                "date": group.get("date")},
    }
    book.update(extra)
    return book


def _pivot_records(columns: list[str], rows: list[list[Any]], doc_type: str) -> list[dict[str, Any]]:
    """Строки сводной книги типа: раздел, пункт, наименование и объём.

    Строки без наименования и без объёма (разделы документа, подписи «Итог»)
    в сводную не идут — как в объединённых книгах. `Пункт` — номер позиции
    (`NПП`); у СО ещё `Комплект`, чтобы пункты комплекта раскрывались уровнем.
    """
    name_column = PIVOT_NAME[doc_type]
    records = []
    for row in rows:
        values = dict(zip(columns, row))
        name = values.get(name_column)
        amount = values.get(PIVOT_AMOUNT)
        if name and amount not in (None, ""):
            records.append({"Раздел": values.get(PIVOT_SECTION) or "",
                            "Пункт": values.get(PIVOT_NUMBER) or "",
                            "Комплект": values.get(PIVOT_KIT) or "",
                            "Строка": name, "Объём": amount})
    return records


def _build_type_book(connection: Any, group: dict[str, Any], doc_type: str,
                     path: str, created: str) -> dict[str, Any]:
    """Книга одного типа документа: `Метаданные`, `Данные`, `Сводная`, `Ошибки`.

    Сводная есть у каждого типа (`core.pivot`): у ВОР — работы, у СО — материалы,
    уровень раздела берётся из колонки `Раздел` (если она заполнена), итоги — по
    разделам и «Общий итог»; у КЖ своя сводная (`core.kzh`: раздел → тип кабеля →
    марка и жильность). У КЖ строки — канонический состав журнала.
    """
    import openpyxl

    ids = [int(i) for i in group["ids_by_type"].get(doc_type) or []]
    columns, rows = _type_rows(connection, doc_type, ids)
    # Повторяющиеся обозначения кабеля: у каждой позиции есть `Код позиции`,
    # а здесь — пояснение, какие позиции делят одно обозначение.
    duplicates: list[list[str]] = []
    if doc_type == CABLE_LOG:
        from core import kzh as kzh_model

        duplicates = [[document, "%s: %s" % (code, text)]
                      for document, code, text in kzh_model.duplicate_notes(columns, rows)]

    book = openpyxl.Workbook()
    meta_sheet = book.active
    meta_sheet.title = report_book.SHEET_META
    _write_meta(meta_sheet, connection, group, doc_type, ids, path, created)
    data_sheet = book.create_sheet(report_book.SHEET_DATA)
    _write_data(data_sheet, columns, rows, DATA_TABLE)
    sheets = [meta_sheet, data_sheet]
    pivot_rows = 0
    if doc_type in PIVOT_NAME:
        pivot_sheet = book.create_sheet(report_book.SHEET_PIVOT)
        records = _pivot_records(columns, rows, doc_type)
        # `Пункт` пишется, если у модели типа есть колонка `NПП` (ВОР и СО).
        headers = ((pivot.NUMBER_HEADER,) if PIVOT_NUMBER in columns else ()) + (
            pivot.ROW_HEADER, PIVOT_SUM[doc_type])
        pivot_rows = pivot.write_sections(
            pivot_sheet,
            pivot.build_sections(records, kit_key=PIVOT_KIT if doc_type == SPEC else None,
                                 kit_in_path=doc_type == SPEC),
            headers)
        sheets.append(pivot_sheet)
    elif doc_type == CABLE_LOG:
        from core import kzh as kzh_model

        pivot_sheet = book.create_sheet(kzh_model.PIVOT_SHEET)
        # Несколько журналов в комплекте — уровень на журнал (наименование из штампа).
        pivot_rows = kzh_model.write_pivot_sheet(
            pivot_sheet, kzh_model.pivot_groups(
                rows, columns, titles=kzh_model.journal_titles(connection, ids)))
        sheets.append(pivot_sheet)
    errors_sheet = book.create_sheet(report_book.SHEET_ERRORS)
    errors = _write_errors(errors_sheet, connection, ids, duplicates)
    sheets.append(errors_sheet)
    for sheet in sheets:
        report_book.bold_header(sheet)
        report_book.wrap_line_breaks(sheet)
    book.save(path)
    book.close()
    return _book(connection, group, doc_type, path, len(rows), ids,
                 errors=errors, pivot_rows=pivot_rows)


def _build_link_book(connection: Any, group: dict[str, Any], path: str,
                     created: str) -> dict[str, Any]:
    """Книга `ВОР+СО`: `Метаданные`, `Данные` (связь), `Сводная` и диагностика связи.

    `Данные` — таблица связи `Связь_ВОР_СО` под именем `Данные` (34 колонки эталона
    и `СО_ТипМаркаОбозначение`, `СО_КодПродукции`, `СО_Поставщик` — `link_table.BOOK_COLUMNS`),
    сводная считается по её строкам с ключом комплекта, поэтому два комплекта
    одного шифра не сливаются в одну ветку.

    Источники книги — только ВОР и СО: КЖ и прочие документы комплекта в отчёт
    `ВОР+СО` не входят (ТЗ п. 7.3.2), поэтому их нет и в листе `Метаданные`.
    Для причины группового сдвига ссылок берётся СО предыдущего изменения
    (`documents_store.previous_revision_files`); у объединённых книг такого
    сравнения нет — там текст замечания остаётся нейтральным.
    """
    import openpyxl

    ids = sorted(int(i) for i in (group["ids_by_type"].get(VOR, [])
                                  + group["ids_by_type"].get(SPEC, [])))
    link_type = kit_rows.LINKED_TYPE
    history_ids = documents_store.previous_revision_files(
        connection, group.get("code"), group.get("revision"), SPEC)
    history_rows = link_table.documents(connection, history_ids)[1] if history_ids else []
    columns, rows = _model(connection, "link_book", ids)

    book = openpyxl.Workbook()
    meta_sheet = book.active
    meta_sheet.title = report_book.SHEET_META
    _write_meta(meta_sheet, connection, group, link_type, ids, path, created)
    data_sheet = book.create_sheet(report_book.SHEET_DATA)
    _write_data(data_sheet, columns, rows, DATA_TABLE)
    pivot_sheet = book.create_sheet(report_book.SHEET_PIVOT)
    pivot_rows = pivot.write_openpyxl_sheet(
        pivot_sheet, pivot.build(rows, columns, key_columns=pivot.KIT_KEY))
    sheets = [meta_sheet, data_sheet]
    for title, kind, table in LINK_SHEETS:
        columns_of, rows_of = _model(connection, kind, ids)
        sheet = book.create_sheet(title)
        _write_data(sheet, columns_of, rows_of, table)
        sheets.append(sheet)
    summary_columns, summary_rows = _model(connection, "summary", ids)
    summary_sheet = book.create_sheet(report_book.SHEET_SUMMARY)
    _write_data(summary_sheet, summary_columns, summary_rows, SUMMARY_TABLE)
    summary_sheet.column_dimensions["A"].width = 14
    summary_sheet.column_dimensions["B"].width = 46
    summary_sheet.column_dimensions["C"].width = 110
    sheets.append(summary_sheet)
    errors_sheet = book.create_sheet(report_book.SHEET_ERRORS)
    errors = _write_model_errors(errors_sheet, connection, ids, so_history=history_rows)
    sheets.append(errors_sheet)
    for sheet in sheets:
        report_book.bold_header(sheet)
        report_book.wrap_line_breaks(sheet)
    book.save(path)
    book.close()
    return _book(connection, group, link_type, path, len(rows), ids, check_ids=[],
                 rows_by_type={doc_type: kit_rows.document_tables(
                     connection, group["ids_by_type"].get(doc_type) or [])
                     for doc_type in (VOR, SPEC)},
                 errors=errors, pivot_rows=pivot_rows)


def _build_cable_link_book(connection: Any, group: dict[str, Any], path: str,
                           created: str) -> dict[str, Any]:
    """Книга `КЖ+СО`: связь журнала и спецификации по строкам, суммам и отладке.

    Связь считает `core.cable_link.sheet`: КЖ — канонический состав журнала, СО —
    модель `ФайлBinary` (вид `so`); ключ — марка и сечение, объёмы суммируются,
    допуск 0,5%. Листы: `Данные` — плоская таблица «строка КЖ — строка СО»
    (`cable_link.DATA_TAIL`), по ней видно, из каких строк документов сложилась
    пара; `Итоговая` — пары с суммами по марке и сечению (`LINK_COLUMNS`);
    `Сводная` — марка → сечение → метры журнала и СО; `Пересечение`,
    `Только_в_СО`, `Только_в_КЖ` — те же строки `Данные`, отобранные по статусу и
    режиму пары; `Ошибки` — пары, где объёмы или марка не совпали.

    Источники книги — только КЖ и СО комплекта; итог связи уходит в `links`
    (`book["links"]`, `link_type = "КЖ-СО"`).
    """
    import openpyxl

    from core import kzh

    kzh_ids = sorted(int(i) for i in group["ids_by_type"].get(CABLE_LOG) or [])
    so_ids = sorted(int(i) for i in group["ids_by_type"].get(SPEC) or [])
    link_info = cable_link.sheet(connection, kzh_ids, so_ids)
    records = link_info["records"]
    columns = list(link_info["columns"])
    rows = link_info["rows"]
    source_ids = sorted(kzh_ids + so_ids)
    doc_type = kit_rows.CABLE_LINKED_TYPE

    book = openpyxl.Workbook()
    meta_sheet = book.active
    meta_sheet.title = report_book.SHEET_META
    _write_meta(meta_sheet, connection, group, doc_type, source_ids, path, created)
    data_sheet = book.create_sheet(report_book.SHEET_DATA)
    _write_data(data_sheet, columns, rows, DATA_TABLE)
    summary_sheet = book.create_sheet(cable_link.SUMMARY_SHEET)
    _write_data(summary_sheet, list(cable_link.LINK_COLUMNS),
                [[record.get(name) for name in cable_link.LINK_COLUMNS] for record in records],
                cable_link.SUMMARY_TABLE)
    pivot_sheet = book.create_sheet(report_book.SHEET_PIVOT)
    pivot_rows = cable_link.write_pivot_sheet(
        pivot_sheet, cable_link.pivot_groups(records))
    sheets = [meta_sheet, data_sheet, summary_sheet, pivot_sheet]
    for title, select, table in cable_link.SHEETS:
        sheet = book.create_sheet(title)
        _write_data(sheet, columns, getattr(cable_link, select)(rows, columns), table)
        sheets.append(sheet)
    errors_sheet = book.create_sheet(report_book.SHEET_ERRORS)
    duplicates = [[code, "%s: %s" % (document, text)]
                  for document, code, text in kzh.duplicate_notes(
                      link_info.get("kzh_columns") or [], link_info.get("kzh_rows") or [])]
    errors = _write_cable_link_errors(errors_sheet, records, duplicates)
    sheets.append(errors_sheet)
    for sheet in sheets:
        report_book.bold_header(sheet)
        report_book.wrap_line_breaks(sheet)
    book.save(path)
    book.close()
    return _book(connection, group, doc_type, path, len(rows), source_ids, check_ids=[],
                 errors=errors, pivot_rows=pivot_rows,
                 links={"source_ids": kzh_ids, "target_ids": so_ids,
                        "summary": cable_link.summary(records)})


def _write_cable_link_errors(sheet: Any, records: list[dict[str, Any]],
                             extra: list[list[str]] | None = None) -> int:
    """Лист `Ошибки` книги `КЖ+СО`: пары со статусом, отличным от `объёмы совпали`.

    `extra` — замечания по журналу (повторяющиеся обозначения кабеля),
    строки `[обозначение, замечание]`. Строки собирает `core.cable_link.error_rows`:
    те же строки пишет объединённая книга (`core.report_merge`), поэтому вид листа
    в книге комплекта и в объединённой совпадает.
    """
    rows = cable_link.error_rows(records, extra)
    sheet.append(list(CABLE_LINK_ERRORS_HEADER))
    for row in rows:
        sheet.append(row)
    if not rows:
        sheet.append(["", report_book.NO_ERRORS])
    sheet.freeze_panes = "A2"
    return len(rows)


def _build_room_book(connection: Any, group: dict[str, Any], path: str,
                     created: str, db_path: str | None = None) -> dict[str, Any]:
    """Книга `КЖ-ПОМ`: `Метаданные`, `Данные`, `Сведение`, `Ошибки`.

    Строки `Данные` — канонический состав журнала (`core.kzh`) плюс помещение и
    статус обоих концов трассы: коды ищутся в справочнике `data/reference.db`
    (`core.route_rooms`), кандидаты «неоднозначно» видны на листе `Ошибки`.
    `Сведение` и `Ошибки` собирает `core.rooms_book`; объединённой книги у типа
    нет (решения 05.12, `docs/backlog.md`). Лист `Сводная` не пишется — его роль
    у `Сведения`. Этап строительства берётся из шифра комплекта (`core.etap`):
    на этажах Э3/Э4/Э5 Здания ЕДЦМ планировка этапов разная, поэтому документ
    ищет помещение своего этапа (помещения без метки — общие).
    """
    import openpyxl

    kzh_ids = sorted(int(i) for i in group["ids_by_type"].get(CABLE_LOG) or [])
    columns, rows = _type_rows(connection, CABLE_LOG, kzh_ids)
    reference = database.init_ref(db_path, seed=False)
    try:
        index = route_rooms.RoomIndex.from_connection(
            reference, stage=etap.from_code(group.get("code")))
    finally:
        reference.close()
    columns, data = rooms_book.data_rows(columns, rows, index)
    summary_rows = rooms_book.summary(columns, data)
    error_rows = rooms_book.errors(columns, rows, index)

    book = openpyxl.Workbook()
    meta_sheet = book.active
    meta_sheet.title = report_book.SHEET_META
    _write_meta(meta_sheet, connection, group, kit_rows.ROOM_TYPE, kzh_ids, path, created)
    data_sheet = book.create_sheet(report_book.SHEET_DATA)
    _write_data(data_sheet, columns, data, rooms_book.DATA_TABLE)
    summary_sheet = book.create_sheet(rooms_book.SUMMARY_SHEET)
    _write_data(summary_sheet, list(rooms_book.SUMMARY_COLUMNS), summary_rows,
                rooms_book.SUMMARY_TABLE)
    errors_sheet = book.create_sheet(report_book.SHEET_ERRORS)
    errors_sheet.append(list(rooms_book.ERROR_HEADER))
    for row in error_rows:
        errors_sheet.append(row)
    if not error_rows:
        errors_sheet.append([None] * (len(rooms_book.ERROR_HEADER) - 1)
                            + [report_book.NO_ERRORS])
    errors_sheet.freeze_panes = "A2"
    for sheet in (meta_sheet, data_sheet, summary_sheet, errors_sheet):
        report_book.bold_header(sheet)
        report_book.wrap_line_breaks(sheet)
    book.save(path)
    book.close()
    return _book(connection, group, kit_rows.ROOM_TYPE, path, len(data), kzh_ids,
                 summary_rows=len(summary_rows), errors=len(error_rows))


def build_kit_reports(
    groups: list[dict[str, Any]],
    out_dir: str | None = None,
    db_path: str | None = None,
    now: dt.datetime | None = None,
) -> list[dict[str, Any]]:
    """Книги комплектов: папка на комплект, книга на тип, `ВОР+СО`, `КЖ+СО` и `КЖ-ПОМ`.

    Заменяет сборку копий шаблонов Power Query в приложении: книги пишет Python,
    запросов и M-кода в них нет. Возвращает список словарей с теми же ключами,
    что и `core.query_builder.build_kit_books` (им пользуется стенд сверки).
    """
    root = out_dir or REPORTS_KITS_ROOT
    created_at = now or dt.datetime.now()
    stamp = created_at.strftime("%Y%m%d_%H%M%S")
    created = created_at.strftime("%Y-%m-%d %H:%M:%S")
    books: list[dict[str, Any]] = []
    connection = database.init_db(db_path)
    try:
        for group in groups:
            types = [name for name in kit_rows.BOOK_ORDER if group["ids_by_type"].get(name)]
            if not types:
                raise KitReportError("в комплекте %s нет документов с моделью отчёта"
                                     % (group.get("code") or "без шифра"))
            folder = report_folder(root, group)
            os.makedirs(folder, exist_ok=True)
            for doc_type in types:
                if doc_type == kit_rows.LINKED_TYPE:
                    continue
                books.append(_build_type_book(
                    connection, group, doc_type,
                    os.path.join(folder, book_name(doc_type, stamp)), created))
            if {VOR, SPEC} <= set(types):
                books.append(_build_link_book(
                    connection, group,
                    os.path.join(folder, book_name(kit_rows.LINKED_TYPE, stamp)), created))
            if {CABLE_LOG, SPEC} <= set(types):
                books.append(_build_cable_link_book(
                    connection, group,
                    os.path.join(folder, book_name(kit_rows.CABLE_LINKED_TYPE, stamp)),
                    created))
            if CABLE_LOG in types and room_book_available(db_path):
                # Книга `КЖ-ПОМ` — только при наличии справочника помещений: без
                # него отчёт в плане не значится и «не готово» не зациклится.
                books.append(_build_room_book(
                    connection, group,
                    os.path.join(folder, book_name(kit_rows.ROOM_TYPE, stamp)),
                    created, db_path))
    finally:
        connection.close()
    return books
