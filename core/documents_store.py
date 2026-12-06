"""Данные документа и отчёты в БД (схема v9, ТЗ на переработку workai).

Строка документа хранится в двух видах: `cells` — как в документе (порядок и
пустые строки сохраняются), `canonical` — значения по каноническим ролям.
Отчёт — запись в `reports` плюс файл на диске; источники дублируются в
`report_sources`, чтобы удаление документа не оставляло «сирот».

Модуль не парсит документы: он только сохраняет и читает уже разобранные данные.
"""

from __future__ import annotations

import json
from typing import Any, Iterable

from core import database, kits

REPORT_TYPES = ("ВОР", "СО", "ВОР+СО", "КЖ", "КЖ+СО", "СВОР")


def _dumps(value: Any) -> str:
    return json.dumps(value, ensure_ascii=False)


def _loads(text: str | None, default: Any) -> Any:
    try:
        return json.loads(text) if text else default
    except ValueError:
        return default


def _ids_key(ids: Iterable[int]) -> list[int]:
    """Ключ набора документов: уникальные целые по возрастанию."""
    return sorted({int(i) for i in ids or []})


# --- комплекты ---------------------------------------------------------------


def get_kit(connection: Any, kit_id: int | None) -> dict[str, Any] | None:
    if kit_id is None:
        return None
    row = connection.execute("SELECT * FROM kits WHERE id = ?", (int(kit_id),)).fetchone()
    return dict(row) if row is not None else None


def get_or_create_kit(
    connection: Any,
    code: str,
    revision: int = 0,
    folder: str = "",
    kit_date: str = "",
) -> int:
    """id комплекта (шифр + номер изменения + папка); создаёт запись при отсутствии.

    Дата комплекта — производное поле (`refresh_kit_date`): в ключ она не входит,
    поэтому документы одной папки с разными датами штампов дают один комплект.
    """
    values = ((code or "").strip(), int(revision or 0), folder or "")
    row = connection.execute(
        "SELECT id FROM kits WHERE code = ? AND revision = ? AND folder = ?", values
    ).fetchone()
    if row is not None:
        return int(row["id"])
    cursor = connection.execute(
        "INSERT INTO kits (code, revision, folder, kit_date) VALUES (?, ?, ?, ?)",
        (*values, str(kit_date or "")[:10]),
    )
    connection.commit()
    return int(cursor.lastrowid)


def refresh_kit_date(connection: Any, kit_id: int) -> str:
    """Пересчитывает дату комплекта: мода дат его документов (при равенстве — поздняя)."""
    rows = [dict(row) for row in connection.execute(
        "SELECT path, revision_date, meta_json FROM files WHERE kit_id = ?", (int(kit_id),)
    )]
    date = kits.kit_date_for(rows)
    connection.execute("UPDATE kits SET kit_date = ? WHERE id = ?", (date, int(kit_id)))
    connection.commit()
    return date


def refresh_kit_dates(connection: Any) -> int:
    """Пересчитывает даты всех комплектов. Возвращает число изменённых."""
    changed = 0
    for row in connection.execute("SELECT id, kit_date FROM kits ORDER BY id").fetchall():
        date = refresh_kit_date(connection, int(row["id"]))
        if str(row["kit_date"] or "") != date:
            changed += 1
    return changed


def list_kits(connection: Any) -> list[dict[str, Any]]:
    """Комплекты с числом документов."""
    rows = connection.execute(
        "SELECT k.*, (SELECT COUNT(*) FROM files f WHERE f.kit_id = k.id) AS files_count"
        " FROM kits k ORDER BY k.code, k.revision, k.kit_date"
    ).fetchall()
    return [dict(row) for row in rows]


def previous_revision_files(connection: Any, code: str | None, revision: int | None,
                            doc_type: str) -> list[int]:
    """Документы типа `doc_type` в комплектах того же шифра с изменением на единицу меньше.

    Нужны для сравнения с предыдущей редакцией: лист `Ошибки` книги `ВОР+СО`
    (причина группового сдвига ссылок, `core.pq_model.sheets._shift_cause`).
    Шифр сравнивается `kits.cipher_key`: регистр, пробелы и латинские двойники
    русских букв не важны. Комплектов с такой парой может быть несколько
    (разные папки) — берутся документы всех.
    """
    if not code or int(revision or 0) <= 0:
        return []
    target = kits.cipher_key(code)
    kit_ids = [int(row["id"]) for row in connection.execute(
        "SELECT id, code FROM kits WHERE revision = ?", (int(revision) - 1,))
        if kits.cipher_key(row["code"]) == target]
    if not kit_ids:
        return []
    marks = ", ".join("?" for _ in kit_ids)
    rows = connection.execute(
        f"SELECT id FROM files WHERE kit_id IN ({marks}) AND doc_type = ? ORDER BY id",
        (*kit_ids, doc_type),
    ).fetchall()
    return [int(row["id"]) for row in rows]


def set_file_kit(connection: Any, file_id: int, kit_id: int) -> None:
    connection.execute("UPDATE files SET kit_id = ? WHERE id = ?", (int(kit_id), int(file_id)))
    connection.commit()


def link_file_to_kit(connection: Any, file_id: int) -> int | None:
    """Привязывает документ к комплекту папки (создаёт комплект при необходимости).

    Возвращает id комплекта или None, если шифр определить не удалось.
    """
    row = database.get_file_by_id(connection, int(file_id))
    if row is None:
        return None
    info = kits.kit_info(row)
    code = info.get("kit_code") or ""
    if not code:
        return None
    kit_id = get_or_create_kit(
        connection, code, int(info.get("kit_revision") or 0), info.get("kit_folder") or ""
    )
    if row.get("kit_id") != kit_id:
        set_file_kit(connection, int(row["id"]), kit_id)
    refresh_kit_date(connection, kit_id)
    return kit_id


def sync_kits(connection: Any) -> int:
    """Проставляет `files.kit_id` по шифру и изменению из пути и пересчитывает даты.

    Нужна для записей, сохранённых до версии 9, и для документов, у которых
    комплект определился позже. Возвращает число обновлённых файлов.
    """
    updated = 0
    for row in database.list_files(connection):
        info = kits.kit_info(row)
        if not info.get("kit_code"):
            continue
        kit_id = link_file_to_kit(connection, int(row["id"]))
        if kit_id is not None and row.get("kit_id") != kit_id:
            updated += 1
    refresh_kit_dates(connection)
    return updated


# --- таблицы и строки документа ---------------------------------------------


def save_document_tables(connection: Any, file_id: int, tables: Iterable[dict[str, Any]]) -> list[int]:
    """Перезаписывает все таблицы документа. Возвращает id таблиц.

    Таблица — словарь: `table_no`, `headers`, `canonical_headers`, `stage_codes`,
    `dropped` (список `{header, reason}` — что отброшено при разборе),
    `rows` (список словарей `row_index`, `row_no_original`, `cells`, `canonical`,
    `is_empty`, `number_issue`).

    Замечания разбора, у которых нет колонки в БД (`position_splits` — строки с
    несколькими позициями кабеля, которые не удалось разбить), пишет в
    `meta_json` файла `core.documents_import.store_document`.
    """
    file_id = int(file_id)
    old_tables = [int(row["id"]) for row in connection.execute(
        "SELECT id FROM document_tables WHERE file_id = ?", (file_id,)
    )]
    for table_id in old_tables:
        # Каскад внешних ключей в SQLite по умолчанию выключен — чистим строки явно.
        connection.execute("DELETE FROM document_rows WHERE table_id = ?", (table_id,))
    connection.execute("DELETE FROM document_tables WHERE file_id = ?", (file_id,))
    saved: list[int] = []
    for number, table in enumerate(tables or [], start=1):
        table_no = int(table.get("table_no") or number)
        stage_codes = table.get("stage_codes")
        cursor = connection.execute(
            "INSERT INTO document_tables"
            " (file_id, table_no, headers_json, canonical_headers_json, stage_codes_json, dropped_json)"
            " VALUES (?, ?, ?, ?, ?, ?)",
            (
                file_id,
                table_no,
                _dumps(table.get("headers") or []),
                _dumps(table.get("canonical_headers") or []),
                _dumps(stage_codes) if stage_codes is not None else None,
                _dumps(table.get("dropped") or []),
            ),
        )
        table_id = int(cursor.lastrowid)
        rows = list(table.get("rows") or [])
        if rows:
            connection.executemany(
                "INSERT INTO document_rows"
                " (table_id, row_index, row_no_original, cells_json, canonical_json,"
                "  is_empty, number_issue) VALUES (?, ?, ?, ?, ?, ?, ?)",
                [
                    (
                        table_id,
                        int(row.get("row_index") or index),
                        row.get("row_no_original"),
                        _dumps(row.get("cells") or []),
                        _dumps(row.get("canonical") or {}),
                        1 if row.get("is_empty") else 0,
                        row.get("number_issue"),
                    )
                    for index, row in enumerate(rows, start=1)
                ],
            )
        saved.append(table_id)
    connection.commit()
    return saved


def load_tables(connection: Any, file_id: int) -> list[dict[str, Any]]:
    """Таблицы документа без строк (для списка и метаданных)."""
    rows = connection.execute(
        "SELECT t.*, (SELECT COUNT(*) FROM document_rows r WHERE r.table_id = t.id) AS rows_count"
        " FROM document_tables t WHERE t.file_id = ? ORDER BY t.table_no",
        (int(file_id),),
    ).fetchall()
    return [
        {
            "id": int(row["id"]),
            "file_id": int(row["file_id"]),
            "table_no": int(row["table_no"]),
            "headers": _loads(row["headers_json"], []),
            "canonical_headers": _loads(row["canonical_headers_json"], []),
            "stage_codes": _loads(row["stage_codes_json"], None),
            "dropped": _loads(row["dropped_json"], []),
            "rows_count": int(row["rows_count"]),
        }
        for row in rows
    ]


def load_rows(connection: Any, table_id: int) -> list[dict[str, Any]]:
    """Строки таблицы по порядку, включая пустые (нумерация как в документе)."""
    rows = connection.execute(
        "SELECT * FROM document_rows WHERE table_id = ? ORDER BY row_index", (int(table_id),)
    ).fetchall()
    return [
        {
            "row_index": int(row["row_index"]),
            "row_no_original": row["row_no_original"],
            "cells": _loads(row["cells_json"], []),
            "canonical": _loads(row["canonical_json"], {}),
            "is_empty": bool(row["is_empty"]),
            "number_issue": row["number_issue"],
        }
        for row in rows
    ]


def load_document(connection: Any, file_id: int, table_no: int | None = None) -> dict[str, Any]:
    """Первая (или указанная) таблица документа со строками. Пустой словарь, если данных нет."""
    tables = load_tables(connection, int(file_id))
    if table_no is not None:
        tables = [table for table in tables if table["table_no"] == int(table_no)]
    if not tables:
        return {}
    table = tables[0]
    return {**table, "rows": load_rows(connection, table["id"])}


# --- связи и решения пользователя -------------------------------------------


def add_link(
    connection: Any,
    source_doc_id: int,
    target_doc_id: int,
    link_type: str,
    key_data: dict[str, Any] | None = None,
) -> int:
    cursor = connection.execute(
        "INSERT INTO links (source_doc_id, target_doc_id, link_type, key_data)"
        " VALUES (?, ?, ?, ?)",
        (int(source_doc_id), int(target_doc_id), link_type, _dumps(key_data) if key_data else None),
    )
    connection.commit()
    return int(cursor.lastrowid)


def list_links(
    connection: Any,
    source_doc_id: int | None = None,
    link_type: str | None = None,
) -> list[dict[str, Any]]:
    query = "SELECT * FROM links"
    conditions: list[str] = []
    params: list[Any] = []
    if source_doc_id is not None:
        conditions.append("source_doc_id = ?")
        params.append(int(source_doc_id))
    if link_type:
        conditions.append("link_type = ?")
        params.append(link_type)
    if conditions:
        query += " WHERE " + " AND ".join(conditions)
    result = []
    for row in connection.execute(query + " ORDER BY id", tuple(params)):
        item = dict(row)
        item["key_data"] = _loads(item.get("key_data"), None)
        result.append(item)
    return result


def clear_links(connection: Any, source_doc_ids: Iterable[int], link_type: str) -> int:
    """Удаляет связи этого типа у документов-источников (перед пересборкой).

    Пересборка отчёта считает связи заново, поэтому прежние записи `links`
    заменяются: иначе после каждого «Сформировать отчеты» копились бы дубли.
    """
    ids = [int(i) for i in dict.fromkeys(source_doc_ids or [])]
    if not ids:
        return 0
    placeholders = ", ".join("?" for _ in ids)
    cursor = connection.execute(
        "DELETE FROM links WHERE link_type = ? AND source_doc_id IN (%s)" % placeholders,
        (link_type, *ids),
    )
    connection.commit()
    return int(cursor.rowcount or 0)


def add_resolution(
    connection: Any, kind: str, payload: dict[str, Any] | None = None, file_id: int | None = None
) -> int:
    cursor = connection.execute(
        "INSERT INTO resolutions (file_id, kind, payload) VALUES (?, ?, ?)",
        (int(file_id) if file_id is not None else None, kind, _dumps(payload) if payload else None),
    )
    connection.commit()
    return int(cursor.lastrowid)


def list_resolutions(connection: Any, file_id: int | None = None) -> list[dict[str, Any]]:
    query = "SELECT * FROM resolutions"
    params: tuple[Any, ...] = ()
    if file_id is not None:
        query += " WHERE file_id IS ?"
        params = (int(file_id),)
    result = []
    for row in connection.execute(query + " ORDER BY id", params):
        item = dict(row)
        item["payload"] = _loads(item.get("payload"), None)
        result.append(item)
    return result


def delete_document_data(connection: Any, file_id: int) -> dict[str, int]:
    """Удаляет данные обработки документа: таблицы, строки, связи, источники отчётов.

    Используется при удалении сохранённых данных и в тяжёлом force-режиме.
    """
    file_id = int(file_id)
    table_ids = [
        int(row["id"])
        for row in connection.execute(
            "SELECT id FROM document_tables WHERE file_id = ?", (file_id,)
        )
    ]
    rows_deleted = 0
    for table_id in table_ids:
        rows_deleted += connection.execute(
            "DELETE FROM document_rows WHERE table_id = ?", (table_id,)
        ).rowcount
    tables_deleted = connection.execute(
        "DELETE FROM document_tables WHERE file_id = ?", (file_id,)
    ).rowcount
    links_deleted = connection.execute(
        "DELETE FROM links WHERE source_doc_id = ? OR target_doc_id = ?", (file_id, file_id)
    ).rowcount
    sources_deleted = connection.execute(
        "DELETE FROM report_sources WHERE file_id = ?", (file_id,)
    ).rowcount
    connection.commit()
    return {
        "tables": tables_deleted,
        "rows": rows_deleted,
        "links": links_deleted,
        "report_sources": sources_deleted,
    }



# --- отчёты ------------------------------------------------------------------


def _report_row(row: Any) -> dict[str, Any]:
    data = dict(row)
    data["source_document_ids"] = _loads(data.get("source_document_ids"), [])
    data["source_hashes"] = _loads(data.get("source_hashes"), [])
    return data


def _sync_report_sources(connection: Any, report_id: int, file_ids: list[int]) -> None:
    connection.execute("DELETE FROM report_sources WHERE report_id = ?", (int(report_id),))
    for file_id in file_ids:
        connection.execute(
            "INSERT OR IGNORE INTO report_sources (report_id, file_id) VALUES (?, ?)",
            (int(report_id), int(file_id)),
        )


def add_report(
    connection: Any,
    report_type: str,
    source_document_ids: Iterable[int],
    kit_id: int | None = None,
    source_hashes: Iterable[str] | None = None,
    file_path: str | None = None,
    algorithm_version: str | None = None,
    template_version: str | None = None,
) -> int:
    """Регистрирует отчёт; при совпадении ключа обновляет путь и версии.

    Ключ существования — `(kit_id, report_type, source_document_ids)` (ТЗ п. 6.8).
    """
    ids = _ids_key(source_document_ids)
    key = _dumps(ids)
    row = connection.execute(
        "SELECT id FROM reports WHERE kit_id IS ? AND report_type = ? AND source_document_ids = ?",
        (kit_id, report_type, key),
    ).fetchone()
    if row is not None:
        report_id = int(row["id"])
        connection.execute(
            "UPDATE reports SET file_path = COALESCE(?, file_path),"
            " algorithm_version = COALESCE(?, algorithm_version),"
            " template_version = COALESCE(?, template_version),"
            " source_hashes = COALESCE(?, source_hashes) WHERE id = ?",
            (
                file_path,
                algorithm_version,
                template_version,
                _dumps(list(source_hashes)) if source_hashes is not None else None,
                report_id,
            ),
        )
    else:
        cursor = connection.execute(
            "INSERT INTO reports (kit_id, report_type, source_document_ids, source_hashes,"
            " file_path, algorithm_version, template_version) VALUES (?, ?, ?, ?, ?, ?, ?)",
            (
                kit_id,
                report_type,
                key,
                _dumps(list(source_hashes or [])),
                file_path,
                algorithm_version,
                template_version,
            ),
        )
        report_id = int(cursor.lastrowid)
    _sync_report_sources(connection, report_id, ids)
    connection.commit()
    return report_id


def find_report(
    connection: Any,
    kit_id: int | None,
    report_type: str,
    source_document_ids: Iterable[int],
) -> dict[str, Any] | None:
    row = connection.execute(
        "SELECT * FROM reports WHERE kit_id IS ? AND report_type = ? AND source_document_ids = ?",
        (kit_id, report_type, _dumps(_ids_key(source_document_ids))),
    ).fetchone()
    return _report_row(row) if row is not None else None


def get_report(connection: Any, report_id: int) -> dict[str, Any] | None:
    row = connection.execute("SELECT * FROM reports WHERE id = ?", (int(report_id),)).fetchone()
    return _report_row(row) if row is not None else None


def list_reports(
    connection: Any,
    kit_id: int | None = None,
    report_type: str | None = None,
) -> list[dict[str, Any]]:
    """Отчёты комплекта (или все) по типу и дате формирования."""
    query = "SELECT * FROM reports"
    conditions: list[str] = []
    params: list[Any] = []
    if kit_id is not None:
        conditions.append("kit_id IS ?")
        params.append(kit_id)
    if report_type:
        conditions.append("report_type = ?")
        params.append(report_type)
    if conditions:
        query += " WHERE " + " AND ".join(conditions)
    query += " ORDER BY report_type, created_at, id"
    return [_report_row(row) for row in connection.execute(query, tuple(params))]


def update_report(connection: Any, report_id: int, **fields: Any) -> None:
    """Обновляет известные поля отчёта (`file_path`, версии, `kit_id`)."""
    allowed = ("file_path", "algorithm_version", "template_version", "kit_id")
    values = {name: fields[name] for name in allowed if name in fields}
    if not values:
        return
    assignments = ", ".join(f"{name} = ?" for name in values)
    connection.execute(
        f"UPDATE reports SET {assignments} WHERE id = ?", (*values.values(), int(report_id))
    )
    connection.commit()


def delete_report(connection: Any, report_id: int) -> dict[str, Any] | None:
    """Удаляет запись отчёта и его источники. Возвращает удалённую запись.

    Файл на диске удаляет вызывающий код: модуль не работает с файловой системой.
    """
    report = get_report(connection, report_id)
    if report is None:
        return None
    connection.execute("DELETE FROM report_sources WHERE report_id = ?", (int(report_id),))
    connection.execute("DELETE FROM reports WHERE id = ?", (int(report_id),))
    connection.commit()
    return report


def delete_reports_of_type(connection: Any, report_type: str) -> int:
    """Удаляет записи отчётов одного типа; возвращает число удалённых.

    Нужно при смене правил столбцов: книги старого состава не должны оставаться
    в дереве готовыми — при следующем «Сформировать отчеты» они соберутся заново.
    Файлы книг на диске удаляет вызывающий код.
    """
    ids = [
        int(row["id"])
        for row in connection.execute("SELECT id FROM reports WHERE report_type = ?", (report_type,))
    ]
    for report_id in ids:
        connection.execute("DELETE FROM report_sources WHERE report_id = ?", (report_id,))
    connection.execute("DELETE FROM reports WHERE report_type = ?", (report_type,))
    connection.commit()
    return len(ids)


def list_reports_for_file(connection: Any, file_id: int) -> list[dict[str, Any]]:
    """Отчёты, в которых документ — источник (через `report_sources`)."""
    ids = [
        int(row["report_id"])
        for row in connection.execute(
            "SELECT DISTINCT report_id FROM report_sources WHERE file_id = ? ORDER BY report_id",
            (int(file_id),),
        )
    ]
    return [report for report in (get_report(connection, report_id) for report_id in ids) if report]


def delete_reports_for_file(connection: Any, file_id: int) -> list[dict[str, Any]]:
    """Удаляет отчёты, где документ — источник; возвращает удалённые записи.

    Используется в тяжёлом force-режиме: после перечитывания документа его
    отчёты устарели и не должны оставаться в БД без источников (ТЗ п. 3.4).
    Файлы книг на диске удаляет вызывающий код.
    """
    reports = list_reports_for_file(connection, file_id)
    for report in reports:
        delete_report(connection, int(report["id"]))
    return reports

