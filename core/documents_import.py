"""Разбор docx и сохранение данных документа в БД (этап 2 переработки).

Документ разбирается тем же парсером, что и раньше
(`extract_tables_with_lines` + `parse_table`), но результат пишется в
`document_tables` / `document_rows`:
сохраняются и строки «как в документе» (с пустыми), и значения по
каноническим ролям. Несопоставленные заголовки не блокируют сохранение —
они попадают в `meta_json.mapping_unresolved` и на лист `Ошибки` отчёта.
Туда же уходят строки журнала с несколькими позициями кабеля, которые не
удалось разбить (`meta_json.position_splits`).
"""

from __future__ import annotations

import os
import time
from typing import Any

from core import database, doc_types, documents_store, header_dictionary
from core.doc_converter import read_doc_stamp_source
from core.parsers.docx_parser import extract_tables_with_lines
from core.parsers.header_profiles import ParsedTable, parse_table
from core.parsers.numbering_fix import numbering_fixed
from core.transformer.fuzzy_matcher import find_best_match
from core.transformer.schema_analyzer import analyze_and_save_schema, normalize_header

NUMBER_ROLE = "NПП"
# Разделитель значений одной роли: `|` занят уровнями шапки, `#` — кодом позиции.
ROLE_SEPARATOR = " / "
# Кэш .doc -> .docx: тот же каталог, что у консольного разбора папки.
CONVERTED_DIR = os.path.join("data", "converted")


def canonical_columns(headers: list[str]) -> tuple[list[str], list[str]]:
    """Канонические имена по колонкам и список несопоставленных заголовков.

    Сначала точный поиск по справочнику синонимов, затем нечёткое сопоставление
    (если уверенность достаточная). Пустой заголовок остаётся без роли.
    """
    canonical: list[str] = []
    unresolved: list[str] = []
    for header in headers or []:
        text = str(header or "").strip()
        if not text:
            canonical.append("")
            continue
        name = header_dictionary.canonical_for(text)
        if not name:
            match = find_best_match(text)
            if not match.get("requires_manual_review"):
                name = match.get("suggested_canonical")
        canonical.append(name or "")
        if not name:
            unresolved.append(text)
    return canonical, unresolved


def join_roles(canonical: list[str], values: list[str]) -> dict[str, str]:
    """Значения по ролям: несколько колонок одной роли склеиваются через ` / `.

    Подколонки нестандартной шапки КЖ («Трасса|Начало|Стойка», `…|ПатчПанель`,
    `…|Порт`) получают одну роль, поэтому их значения идут в одну ячейку в порядке
    колонок документа. Пустые и повторяющиеся значения пропускаются: в книге
    колонка остаётся одной, как у стандартной шапки, а видно всё, что в документе.
    """
    parts: dict[str, list[str]] = {}
    for name, value in zip(canonical, values):
        text = str(value if value is not None else "").strip()
        if not name or not text:
            continue
        items = parts.setdefault(name, [])
        if text not in items:
            items.append(text)
    return {name: ROLE_SEPARATOR.join(items) for name, items in parts.items()}


def _number_column(canonical: list[str]) -> int | None:
    for index, name in enumerate(canonical):
        if name == NUMBER_ROLE:
            return index
    return None


def table_payload(
    parsed: ParsedTable,
    table_no: int,
    fallback_headers: list[str] | None = None,
    *,
    merge_roles: bool = False,
) -> tuple[dict[str, Any], list[str]]:
    """Таблица в формате `documents_store.save_document_tables` и несопоставленные заголовки.

    `merge_roles` — значения нескольких колонок одной роли склеиваются (`join_roles`).
    Так приводится к стандартной шапка КЖ с подколонками трассы; у остальных типов
    колонка с ролью одна, и прежнее поведение (побеждает последняя непустая) остаётся.
    """
    headers = list(parsed.headers) or list(fallback_headers or [])
    canonical, unresolved = canonical_columns(headers)
    number_column = _number_column(canonical)
    issues = {str(value).strip() for value in parsed.number_issues or []}
    rows: list[dict[str, Any]] = []
    for index, cells in enumerate(parsed.rows or [], start=1):
        values = [str(cell if cell is not None else "") for cell in cells]
        if number_column is not None and number_column < len(values):
            row_no = values[number_column]
        else:
            row_no = values[0] if values else ""
        is_empty = not any(value.strip() for value in values)
        if merge_roles:
            canonical_row = join_roles(canonical, values)
        else:
            canonical_row = {
                name: value
                for name, value in zip(canonical, values)
                if name and value.strip()
            }
        rows.append({
            "row_index": index,
            "row_no_original": row_no.strip() or None,
            "cells": values,
            "canonical": canonical_row,
            "is_empty": is_empty,
            "number_issue": row_no.strip() if row_no.strip() in issues else None,
        })
    payload = {
        "table_no": table_no,
        "headers": headers,
        "canonical_headers": canonical,
        "stage_codes": parsed.stage_codes or None,
        # Что парсер отбросил и почему — нужно для явного показа в окне и отчёте.
        "dropped": [{"header": name, "reason": reason} for name, reason in parsed.dropped or []],
        # Строки с несколькими позициями кабеля, которые разбить не удалось.
        "position_splits": list(parsed.position_splits or []),
        "rows": rows,
    }
    return payload, unresolved


# Сетевой диск (`X:` → `\\share\...`) иногда кратко не отвечает: Windows
# отдаёт «Не найден сетевой путь» на файл, который через секунду читается.
# Такие ошибки повторяются с паузами, остальные — сразу в error_message.
NETWORK_WINERRORS = frozenset({
    51,    # удалённый компьютер недоступен
    53,    # не найден сетевой путь
    59,    # непредвиденная сетевая ошибка
    64,    # сетевое имя больше недоступно
    67,    # не найдено сетевое имя
    121,   # превышен таймаут семафора
    1231,  # сетевое размещение недоступно
})
NETWORK_RETRY_DELAYS = (1.0, 3.0)
_sleep = time.sleep


def _is_network_error(exc: BaseException) -> bool:
    return isinstance(exc, OSError) and getattr(exc, "winerror", None) in NETWORK_WINERRORS


def _read_tables(path: str) -> tuple[list, list]:
    """Таблицы документа с повтором при кратком сбое сетевого диска."""
    for delay in (*NETWORK_RETRY_DELAYS, None):
        try:
            # `.doc` сначала конвертируется в `.docx` (кэш в `data/converted`).
            source = read_doc_stamp_source(path, CONVERTED_DIR) if path else path
            with numbering_fixed(source) as readable_path:
                return extract_tables_with_lines(readable_path)
        except OSError as exc:
            if delay is None or not _is_network_error(exc):
                raise
            _sleep(delay)
    raise AssertionError("unreachable")


def store_document(document: dict[str, Any], connection: Any) -> dict[str, Any]:
    """Разбирает документ и пишет его таблицы в БД.

    Возвращает `tables`, `rows`, `unresolved`, `message`. Если разобрать не
    удалось, `rows == 0` — вызывающий код считает это ошибкой.
    """
    file_id = int(document["id"])
    path = document.get("path") or ""
    file_hash = document.get("hash") or ""
    # Подколонки трассы есть только в кабельных журналах: у ВОР и СО колонка с
    # ролью одна, и склейка не нужна (там же лежит вывод, сверяемый с PQ).
    merge_roles = document.get("doc_type") == doc_types.CABLE_LOG
    try:
        tables, lines = _read_tables(path)
    except Exception as exc:  # noqa: BLE001 — сообщение уходит в error_message
        if _is_network_error(exc):
            return {"tables": 0, "rows": 0, "unresolved": [],
                    "message": ("сетевой диск не ответил за %d попытки (%s); файл не изменён, "
                                "сохраните документ ещё раз" % (len(NETWORK_RETRY_DELAYS) + 1, exc))}
        return {"tables": 0, "rows": 0, "unresolved": [],
                "message": f"не удалось прочитать документ: {exc}"}

    payload: list[dict[str, Any]] = []
    unresolved: list[str] = []
    first_headers: list[str] | None = None
    first_parsed: ParsedTable | None = None
    schema_hash: str | None = None
    mapping_saved = False
    for number, table in enumerate(tables):
        if not table:
            continue
        parsed = parse_table(table, like=first_parsed,
                             cell_lines=lines[number] if number < len(lines) else None)
        if any(parsed.headers):
            if first_headers is None:
                first_headers, first_parsed = list(parsed.headers), parsed
            elif list(parsed.headers) != first_headers:
                # Следующая таблица с другой шапкой не относится к данным документа.
                continue
        elif first_headers is None:
            continue
        if schema_hash is None and any(parsed.headers):
            schema_hash = analyze_and_save_schema(connection, parsed.headers, file_hash)
        item, missing = table_payload(parsed, len(payload) + 1, first_headers,
                                      merge_roles=merge_roles)
        if not item["rows"]:
            continue
        if schema_hash and not mapping_saved:
            # Сопоставление «нормализованный заголовок -> каноническая роль» нужно
            # книге запросов и повторным сохранениям того же шаблона документа.
            mapping = {
                normalize_header(header): name
                for header, name in zip(item["headers"], item["canonical_headers"])
                if name and normalize_header(header)
            }
            if mapping:
                database.set_schema_mapping(connection, schema_hash, mapping)
            mapping_saved = True
        payload.append(item)
        unresolved.extend(missing)

    if not payload:
        return {"tables": 0, "rows": 0, "unresolved": [], "message": "таблицы не извлечены"}

    documents_store.save_document_tables(connection, file_id, payload)

    meta: dict[str, Any] = {}
    stage_codes = next((item["stage_codes"] for item in payload if item.get("stage_codes")), None)
    if stage_codes:
        meta["stage_codes"] = stage_codes
    number_issues = sorted({
        row["number_issue"]
        for item in payload
        for row in item["rows"]
        if row.get("number_issue")
    })
    if number_issues:
        meta["number_issues"] = number_issues[:20]
    position_splits = list(dict.fromkeys(
        note for item in payload for note in item.get("position_splits") or []
    ))
    # Ключ пишется всегда: `update_file_meta` заменяет значение, иначе замечания
    # о нерозобранных строках остались бы после исправленного повторного разбора.
    meta["position_splits"] = position_splits[:20]
    unique_unresolved = list(dict.fromkeys(unresolved))
    if unique_unresolved:
        meta["mapping_unresolved"] = unique_unresolved
    if meta:
        database.update_file_meta(connection, file_hash, meta)

    message = None
    if unique_unresolved:
        message = "не сопоставлены заголовки: " + "; ".join(unique_unresolved)
    return {
        "tables": len(payload),
        "rows": sum(len(item["rows"]) for item in payload),
        "unresolved": unique_unresolved,
        "message": message,
    }
