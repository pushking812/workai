"""Неопределённые столбцы документов по типам и роли, к которым их можно отнести.

Окно «Роли столбцов…» в настройках: слева типы документов, справа заголовки,
которым при сохранении документа не нашлось канонической роли. Набор ролей типа
берётся из справочника (`core.database`), как таблица алиасов в шаблонах Power
Query: ВОР — `SEED_SYNONYMS`, СО — `SEED_SYNONYMS` + `SO_SYNONYMS`,
КЖ — `KZH_ORDER` + `KZH_DROPPED`. У СВОР канонических ролей нет (разбор идёт по
цвету и числам, `core.svor`), поэтому типа в окне нет.

Данные не пересчитываются: столбцы читаются из сохранённых таблиц документа
(`document_tables`), а роль заголовка проверяется по справочнику в момент
открытия окна. Поэтому решение, принятое в окне, убирает столбец из списка
сразу, хотя в книгу отчёта оно попадёт при следующем сохранении документа
(сохранённые `canonical_headers` не переписываются). Назначение роли делает окно
существующими операциями справочника (`set_alias`, `add_canonical`,
`ignore_header`).
"""

from __future__ import annotations

import json
from typing import Any

from core import column_rules, database, doc_types, header_dictionary, kzh
from core.statuses import FileStatus

# Тип документа -> канонические роли, которые у него бывают.
ROLE_SETS: dict[str, tuple[str, ...]] = {
    doc_types.VOR: tuple(database.SEED_SYNONYMS),
    doc_types.SPEC: tuple(dict.fromkeys((*database.SEED_SYNONYMS, *database.SO_SYNONYMS))),
    doc_types.CABLE_LOG: tuple(kzh.KZH_ORDER) + tuple(kzh.KZH_DROPPED),
}

# Статусы, при которых у документа есть сохранённые таблицы.
STORED_STATUSES = (FileStatus.SAVED, FileStatus.PROCESSED)


def roles_for(doc_type: str, extra: list[str] | None = None) -> list[str]:
    """Роли типа: из справочника плюс канонические имена, заведённые пользователем."""
    roles = list(ROLE_SETS.get(doc_type) or ())
    for name in extra or []:
        if name not in roles:
            roles.append(name)
    return roles


def role_type_sets() -> list[dict[str, Any]]:
    """Наборы ролей по типам для фильтра в «Справочнике заголовков…».

    [{doc_type, roles}] в порядке `ROLE_SETS`. Роли пользователя список не
    расширяют: окно показывает их отдельной группой (флаг `user_created`).
    """
    return [{"doc_type": doc_type, "roles": list(roles)} for doc_type, roles in ROLE_SETS.items()]


def unresolved_by_type(connection: Any) -> list[dict[str, Any]]:
    """Правила и столбцы по типам документов для окна «Роли столбцов…».

    Возвращает [{"doc_type", "roles", "book", "book_supported", "unresolved",
    "dropped"}]. `unresolved` — [{header, key, count, files, candidates}]: заголовки
    сохранённых таблиц без роли (подсказки — `header_dictionary.suggest` по ролям
    типа). `dropped` — [{header, reason, count, files}]: что парсер отбросил ещё до
    записи в БД. `book` — роли, которые идут в книгу (`core.column_rules`).
    Порядок типов — как в `ROLE_SETS`, столбцов — по числу документов.
    """
    ignored = header_dictionary.ignored_keys(connection)
    extra = header_dictionary.user_roles(connection)
    marks = ",".join("?" for _ in STORED_STATUSES)
    result: list[dict[str, Any]] = []
    for doc_type in ROLE_SETS:
        roles = roles_for(doc_type, extra)
        items: dict[str, dict[str, Any]] = {}
        dropped: dict[tuple[str, str], dict[str, Any]] = {}
        rows = connection.execute(
            "SELECT f.id AS file_id, f.filename, t.headers_json, t.canonical_headers_json,"
            " t.dropped_json"
            " FROM files f JOIN document_tables t ON t.file_id = f.id"
            f" WHERE f.doc_type = ? AND f.status IN ({marks})"
            " ORDER BY f.id, t.table_no",
            (doc_type, *STORED_STATUSES),
        ).fetchall()
        for row in rows:
            headers = _load(row["headers_json"])
            canonical = _load(row["canonical_headers_json"])
            for header, role in zip(headers, canonical):
                header = str(header or "").strip()
                if not header or role:
                    continue
                key = database.synonym_key(header)
                if not key or key in ignored:
                    continue
                # Роль из справочника, назначенная уже после сохранения документа,
                # действует сразу: столбец уходит из списка.
                if database.get_canonical_for_synonym(connection, key):
                    continue
                item = items.setdefault(header, {"header": header, "key": key, "files": []})
                entry = {"id": row["file_id"], "filename": row["filename"]}
                if entry not in item["files"]:
                    item["files"].append(entry)
            for dropped_item in _load_objects(row["dropped_json"]):
                header = str(dropped_item.get("header") or "").strip()
                if not header:
                    continue
                reason = str(dropped_item.get("reason") or "").strip()
                item = dropped.setdefault((header, reason),
                                          {"header": header, "reason": reason, "files": []})
                entry = {"id": row["file_id"], "filename": row["filename"]}
                if entry not in item["files"]:
                    item["files"].append(entry)
        unresolved = []
        for item in items.values():
            item["count"] = len(item["files"])
            item["candidates"] = header_dictionary.suggest(connection, item["header"], roles)
            unresolved.append(item)
        unresolved.sort(key=lambda item: (-item["count"], item["header"].casefold()))
        dropped_list = []
        for item in dropped.values():
            item["count"] = len(item["files"])
            dropped_list.append(item)
        dropped_list.sort(key=lambda item: (-item["count"], item["header"].casefold(), item["reason"]))
        actions = column_rules.states(connection, doc_type)
        result.append({
            "doc_type": doc_type,
            "roles": roles,
            "book_supported": column_rules.book_supported(doc_type),
            "book": [role for role, action in actions.items() if action == column_rules.BOOK],
            "unresolved": unresolved,
            "dropped": dropped_list,
        })
    return result


def _load_objects(text: Any) -> list[dict[str, Any]]:
    """JSON-список словарей (`dropped_json`: что отброшено при разборе)."""
    if not text:
        return []
    try:
        value = json.loads(text)
    except (TypeError, ValueError):
        return []
    return [item for item in value if isinstance(item, dict)] if isinstance(value, list) else []


def _load(text: Any) -> list[str]:
    """JSON-список заголовков из `document_tables` (пустая строка при ошибке)."""
    if not text:
        return []
    try:
        value = json.loads(text)
    except (TypeError, ValueError):
        return []
    return [str(item or "") for item in value] if isinstance(value, list) else []
