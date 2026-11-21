"""Разбор docx и сохранение данных документа в БД (этап 2 переработки).

Документ разбирается тем же парсером, что и раньше (`extract_tables_from_docx`
+ `parse_table`), но результат пишется в `document_tables` / `document_rows`:
сохраняются и строки «как в документе» (с пустыми), и значения по
каноническим ролям. Несопоставленные заголовки не блокируют сохранение —
они попадают в `meta_json.mapping_unresolved` и на лист `Ошибки` отчёта.
"""

from __future__ import annotations

import os
from typing import Any

from core import database, documents_store
from core.doc_converter import read_doc_stamp_source
from core.parsers.docx_parser import extract_tables_from_docx
from core.parsers.header_profiles import ParsedTable, parse_table
from core.parsers.numbering_fix import numbering_fixed
from core.transformer.fuzzy_matcher import find_best_match
from core.transformer.schema_analyzer import analyze_and_save_schema, normalize_header

NUMBER_ROLE = "NПП"
# Кэш .doc -> .docx: тот же каталог, что у консольного разбора папки.
CONVERTED_DIR = os.path.join("data", "converted")


def canonical_columns(connection: Any, headers: list[str]) -> tuple[list[str], list[str]]:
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
        name = database.get_canonical_for_synonym(connection, text)
        if not name:
            match = find_best_match(connection, text)
            if not match.get("requires_manual_review"):
                name = match.get("suggested_canonical")
        canonical.append(name or "")
        if not name:
            unresolved.append(text)
    return canonical, unresolved


def _number_column(canonical: list[str]) -> int | None:
    for index, name in enumerate(canonical):
        if name == NUMBER_ROLE:
            return index
    return None


def table_payload(
    connection: Any,
    parsed: ParsedTable,
    table_no: int,
    fallback_headers: list[str] | None = None,
) -> tuple[dict[str, Any], list[str]]:
    """Таблица в формате `documents_store.save_document_tables` и несопоставленные заголовки."""
    headers = list(parsed.headers) or list(fallback_headers or [])
    canonical, unresolved = canonical_columns(connection, headers)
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
        "rows": rows,
    }
    return payload, unresolved


def ensure_csv(document: dict[str, Any], connection: Any, exports_dir: str) -> str:
    """CSV для книги запросов; если файлов нет, они собираются из данных БД.

    Переходное решение до этапа 4 (книга будет читать БД напрямую). Формат
    совпадает с `save_table_to_csv`: utf-8-sig, разделитель `;`, шапка первой
    строкой (у таблицы-продолжения без шапки шапка не пишется).
    """
    from core.parsers.docx_parser import save_table_to_csv

    current = str(document.get("csv_path") or "")
    existing = [path.strip() for path in current.split(";") if path.strip()]
    if existing and all(os.path.isfile(path) for path in existing):
        return current
    tables = documents_store.load_tables(connection, int(document["id"]))
    if not tables:
        return current
    file_hash = (document.get("hash") or "nohash")[:16]
    paths: list[str] = []
    for table in tables:
        rows = documents_store.load_rows(connection, table["id"])
        target = os.path.join(exports_dir, "%s_table_%d.csv" % (file_hash, table["table_no"]))
        values = [
            [str(cell if cell is not None else "") for cell in row["cells"]]
            for row in rows
        ]
        save_table_to_csv(values, target, headers=list(table["headers"]) or None)
        paths.append(target)
    joined = ";".join(paths)
    connection.execute("UPDATE files SET csv_path = ? WHERE id = ?", (joined, int(document["id"])))
    connection.commit()
    return joined


def store_document(document: dict[str, Any], connection: Any) -> dict[str, Any]:
    """Разбирает документ и пишет его таблицы в БД.

    Возвращает `tables`, `rows`, `unresolved`, `message`. Если разобрать не
    удалось, `rows == 0` — вызывающий код считает это ошибкой.
    """
    file_id = int(document["id"])
    path = document.get("path") or ""
    file_hash = document.get("hash") or ""
    try:
        # `.doc` сначала конвертируется в `.docx` (кэш в `data/converted`).
        source = read_doc_stamp_source(path, CONVERTED_DIR) if path else path
        with numbering_fixed(source) as readable_path:
            tables = extract_tables_from_docx(readable_path)
    except Exception as exc:  # noqa: BLE001 — сообщение уходит в error_message
        return {"tables": 0, "rows": 0, "unresolved": [],
                "message": f"не удалось прочитать документ: {exc}"}

    payload: list[dict[str, Any]] = []
    unresolved: list[str] = []
    first_headers: list[str] | None = None
    first_parsed: ParsedTable | None = None
    schema_hash: str | None = None
    mapping_saved = False
    for table in tables:
        if not table:
            continue
        parsed = parse_table(table, like=first_parsed)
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
        item, missing = table_payload(connection, parsed, len(payload) + 1, first_headers)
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
