"""Комплекты документов и имена книг отчётов — общий слой обоих сборщиков.

Группировка документов по комплекту (шифр, номер изменения, дата), папка книг
`<шифр>_Изм<N>_<дата>` и поиск неоднозначных версий нужны и продуктовой сборке
(`core.kit_report`), и стенду сверки Power Query (`core.query_builder`), поэтому
живут здесь, а не в одном из сборщиков.
"""

from __future__ import annotations

import json
import re
from typing import Any, Callable

from core import database, documents_store, kits
from core.doc_types import CABLE_LOG, SPEC, VOR
from core.pq_model import build as pq_build

# Отчёт «связь ВОР и СО»: своего типа документа у него нет.
LINKED_TYPE = "ВОР+СО"
# Отчёт «связь кабельного журнала со спецификацией»: тоже без своего типа документа.
CABLE_LINKED_TYPE = "КЖ+СО"
# Книга «журнал КЖ × справочник помещений»: своего типа документа нет, собирается
# по журналам комплекта и `data/reference.db` (решения 05.12, `core.rooms_book`).
ROOM_TYPE = "КЖ-ПОМ"
# Тип отчёта -> вид таблицы модели Python (`core.pq_model.build`).
MODEL_BY_TYPE: dict[str, str] = {VOR: "vor", SPEC: "so", LINKED_TYPE: "link"}
# Типы, для которых продукт собирает книги: модель Python или собственный
# сборщик строк (`core.kzh` для кабельного журнала).
SUPPORTED_TYPES = (VOR, SPEC, CABLE_LOG)
# Порядок книг в папке комплекта: сначала книги типов, затем общие.
BOOK_ORDER = (VOR, SPEC, CABLE_LOG, LINKED_TYPE, CABLE_LINKED_TYPE, ROOM_TYPE)


def safe_folder(name: Any) -> str:
    """Часть имени папки/книги без символов, запрещённых в именах файлов.

    Пробелы и точки внутри имени сохраняются (так названы папки комплектов в
    `data/queries` и в эталоне golden-тестов).
    """
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", str(name or "")).strip(" .")
    return cleaned or "без-шифра"


def kit_folder_name(code: Any, revision: Any = 0, kit_date: Any = "") -> str:
    """Папка книг комплекта: `<шифр>_Изм<N>_<дата>` (ТЗ на переработку, этап 4)."""
    try:
        number = int(str(revision).strip() or 0)
    except ValueError:
        number = 0
    parts = [safe_folder(code), f"Изм{number}"]
    date = str(kit_date or "")[:10]
    if date:
        parts.append(safe_folder(date))
    return "_".join(parts)


def project_doc_code(row: dict[str, Any]) -> str:
    """Шифр без типа документа: `…-СС.ВОР` -> `…-СС` (как в шаблоне PQ)."""
    code = row.get("doc_code") or ""
    doc_type = row.get("doc_type") or ""
    suffix = "." + doc_type
    if doc_type and code.upper().endswith(suffix.upper()):
        code = code[: -len(suffix)]
    return code


def find_ambiguous_versions(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Файлы с одинаковой версией (шифр, номер изменения, дата изменения).

    По такой тройке ВОР связывается с СО; если у неё больше одного файла, связь
    неоднозначна: пользователь должен выбрать нужный файл или убрать лишний.
    """
    groups: dict[tuple, dict[int, str]] = {}
    for r in rows:
        key = (r.get("project_doc_code") or "", str(r.get("revision") or ""),
               str(r.get("revision_date") or "")[:10])
        groups.setdefault(key, {})[r["file_id"]] = r.get("filename") or ""
    return [
        {"doc_code": k[0], "revision": k[1], "revision_date": k[2],
         "files": [{"id": i, "filename": n} for i, n in files.items()]}
        for k, files in groups.items() if len(files) > 1
    ]


def version_rows(connection: Any, file_ids: list[int]) -> list[dict[str, Any]]:
    """Строки для проверки версий: файл и его версия (шифр, изм., дата комплекта).

    Шифр, номер и дата изменения берутся у комплекта, если документ лежит в папке
    шифра: так ВОР и СО одной папки дают один ключ связи, даже если даты штампов
    у документов разные (дата комплекта — мода дат папки).
    """
    rows: list[dict[str, Any]] = []
    for file_id in dict.fromkeys(int(i) for i in file_ids or []):
        document = database.get_file_by_id(connection, file_id)
        if document is None:
            continue
        kit = documents_store.get_kit(connection, document.get("kit_id")) or {}
        info = kits.kit_info(document, kit_date=kit.get("kit_date"))
        in_folder = bool(kits.folder_kit(document.get("path") or ""))
        rows.append({
            "file_id": int(file_id),
            "filename": document.get("filename") or "",
            "project_doc_code": info.get("kit_code") or project_doc_code(document),
            "revision": info.get("kit_revision") if in_folder else document.get("revision"),
            "revision_date": kit.get("kit_date") or info.get("kit_date")
            or document.get("revision_date"),
        })
    return rows


def document_rows(connection: Any, file_ids: list[int]) -> int:
    """Строк в таблицах документов — сколько данных отчёт берёт из БД."""
    return sum(
        int(table.get("rows_count") or 0)
        for file_id in dict.fromkeys(int(i) for i in file_ids or [])
        for table in documents_store.load_tables(connection, int(file_id))
    )


def document_tables(connection: Any, file_ids: list[int]) -> int:
    """Таблиц в документах: столько строк было в прежнем списке книг на тип."""
    return sum(
        len(documents_store.load_tables(connection, int(file_id)))
        for file_id in dict.fromkeys(int(i) for i in file_ids or [])
    )


def document_errors(connection: Any, file_ids: list[int]) -> list[list[str]]:
    """Замечания по документам: ошибка обработки, заголовки без роли, нумерация.

    Строки `[документ, замечание]` — их пишут книги отчётов (`core.report_book`
    даёт шапку и «Замечаний нет»). Порядок: ошибка обработки, затем заголовки без
    канонической роли, затем сомнительные номера пунктов.
    """
    rows: list[list[str]] = []
    for file_id in dict.fromkeys(int(i) for i in file_ids or []):
        document = database.get_file_by_id(connection, int(file_id))
        if document is None:
            continue
        name = document.get("filename") or ""
        if document.get("error_message"):
            rows.append([name, str(document["error_message"])])
        try:
            meta = json.loads(document.get("meta_json") or "{}")
        except ValueError:
            meta = {}
        for header in meta.get("mapping_unresolved") or []:
            rows.append([name, "заголовок без роли: %s" % header])
        for issue in meta.get("number_issues") or []:
            rows.append([name, "сомнительный № п/п: %s" % issue])
        for split in meta.get("position_splits") or []:
            rows.append([name, "несколько позиций кабеля: %s" % split])
    return rows


def model_table(connection: Any, doc_type: str,
                file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    """Колонки и строки листа `Данные`: вывод модели Python для типа документа.

    `Данные` книг отчётов — не строки документа, а результат обработки, как листы
    `ФайлBinary` и `Связь_ВОР_СО` в шаблонах Power Query: у ВОР и СО это таблицы
    `core.pq_model` (разметка разделов, разбор `КолВо`, ключи связи), у КЖ —
    канонический состав журнала (`core.kzh`). Строки берутся из всех таблиц
    документа, а не только из первой (`core.pq_model.common.document_rows`).
    Для типов без модели (СВОР и прочие) — пустые списки: сборщик сам решает,
    что писать на лист.
    """
    if doc_type == CABLE_LOG:
        from core import kzh  # локальный импорт: `column_rules` берёт роли из `kzh`

        return kzh.build(connection, list(file_ids or []))
    kind = MODEL_BY_TYPE.get(doc_type)
    if kind is None:
        return [], []
    columns, rows = pq_build(kind, connection, list(file_ids or []))
    return list(columns), [list(row) if not isinstance(row, dict) else
                           [row.get(name) for name in columns] for row in rows]


def collect_groups(
    connection: Any,
    file_ids: list[int],
    supported: Any = None,
    row_builder: Callable[[Any, dict[str, Any]], list[dict[str, Any]]] | None = None,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Выделенные документы по комплектам.

    Возвращает список `{'kit_id', 'code', 'revision', 'date', 'by_type',
    'ids_by_type', 'file_ids'}` и пропуски (нет данных в БД). `supported` — типы
    документов, которые умеет сборщик (по умолчанию — `SUPPORTED_TYPES`);
    документы прочих типов пропускаются молча. `row_builder(connection, row)` —
    строки списка для книг стенда (`core.query_builder.list_rows`).
    """
    supported = set(SUPPORTED_TYPES) if supported is None else set(supported)
    groups: dict[tuple, dict[str, Any]] = {}
    skipped: list[dict[str, Any]] = []
    for file_id in dict.fromkeys(int(i) for i in file_ids or []):
        row = database.get_file_by_id(connection, int(file_id))
        if row is None:
            continue
        if row.get("doc_type") not in supported:
            continue
        if not documents_store.load_tables(connection, int(file_id)):
            skipped.append({"id": int(file_id), "filename": row.get("filename"),
                            "reason": "нет сохранённых данных"})
            continue
        info = kits.kit_info(row)
        kit_id = row.get("kit_id")
        if kit_id is None:
            # Отчёт регистрируется по комплекту: без `kit_id` он попал бы в NULL.
            kit_id = documents_store.link_file_to_kit(connection, int(file_id))
            row = database.get_file_by_id(connection, int(file_id)) or row
        kit = documents_store.get_kit(connection, kit_id) or {}
        key = (info.get("kit_code") or "", int(info.get("kit_revision") or 0))
        group = groups.setdefault(key, {
            "kit_id": kit_id,
            "code": key[0], "revision": key[1],
            "date": str(kit.get("kit_date") or info.get("kit_date") or ""),
            "by_type": {}, "ids_by_type": {}, "file_ids": [],
        })
        if group["kit_id"] is None:
            group["kit_id"] = kit_id
        group["file_ids"].append(int(file_id))
        group["ids_by_type"].setdefault(row["doc_type"], []).append(int(file_id))
        items = row_builder(connection, row) if row_builder is not None else []
        group["by_type"].setdefault(row["doc_type"], []).extend(items)
    return list(groups.values()), skipped
