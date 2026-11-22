"""Правила столбцов по типам документов: «в книгу» или «только в БД».

Книга КЖ собирается по этим правилам (`core.kzh.build`), а не по скрытой
константе: по умолчанию роли `kzh.KZH_ORDER` идут в книгу, `kzh.KZH_DROPPED` —
только в данные документа. Правила хранятся в `column_rules` и меняются в окне
«Роли столбцов…»; смена правила удаляет отчёты этого типа, чтобы книги
пересобрались при следующем «Сформировать отчеты» (иначе в дереве остались бы
книги старого состава).

У ВОР и СО состав книги задаёт модель отчёта (`core/pq_model`, `core/report_book`),
поэтому правила для них не поддерживаются: `book_supported` = False.
"""

from __future__ import annotations

from typing import Any

from core import doc_types, kzh

BOOK = "book"      # колонка идёт в книгу отчёта
DB_ONLY = "db"     # колонка сохраняется в данных документа, в книгу не выводится
ACTIONS = (BOOK, DB_ONLY)

# Состав книги по умолчанию: тип -> роли «в книгу» / «только в БД».
DEFAULT_BOOK: dict[str, tuple[str, ...]] = {doc_types.CABLE_LOG: tuple(kzh.KZH_ORDER)}
DEFAULT_DB: dict[str, tuple[str, ...]] = {doc_types.CABLE_LOG: tuple(kzh.KZH_DROPPED)}

_TABLES = (
    "CREATE TABLE IF NOT EXISTS column_rules ("
    "doc_type TEXT NOT NULL, role TEXT NOT NULL, action TEXT NOT NULL,"
    " PRIMARY KEY(doc_type, role))",
)


def ensure_tables(connection: Any) -> None:
    for statement in _TABLES:
        connection.execute(statement)
    connection.commit()


def book_supported(doc_type: str) -> bool:
    """Состав книги задаётся правилами только у книг Python-сборки (КЖ)."""
    return doc_type in DEFAULT_BOOK


def default_states(doc_type: str) -> dict[str, str]:
    """Роли типа по умолчанию: сначала «в книгу», затем «только в БД»."""
    states = {role: BOOK for role in DEFAULT_BOOK.get(doc_type) or ()}
    for role in DEFAULT_DB.get(doc_type) or ():
        states.setdefault(role, DB_ONLY)
    return states


def states(connection: Any, doc_type: str) -> dict[str, str]:
    """Роль -> действие с учётом правил пользователя (порядок — как по умолчанию)."""
    ensure_tables(connection)
    result = default_states(doc_type)
    for row in connection.execute(
        "SELECT role, action FROM column_rules WHERE doc_type = ? ORDER BY rowid", (doc_type,)
    ):
        result[row["role"]] = row["action"]
    return result


def book_columns(connection: Any, doc_type: str = doc_types.CABLE_LOG) -> list[str]:
    """Колонки книги: роли «в книгу» в порядке умалчивания, затем добавленные пользователем."""
    actions = states(connection, doc_type)
    default = list(DEFAULT_BOOK.get(doc_type) or ())
    columns = [role for role in default if actions.get(role, BOOK) == BOOK]
    columns.extend(
        role for role, action in actions.items() if action == BOOK and role not in default
    )
    return columns


def set_rule(connection: Any, doc_type: str, role: str, action: str) -> str:
    """Ставит правило роли и возвращает прежнее действие (ValueError — ошибка ввода)."""
    if action not in ACTIONS:
        raise ValueError(f"неизвестное действие: {action}")
    role = (role or "").strip()
    if not role:
        raise ValueError("пустая роль")
    previous = states(connection, doc_type).get(role)
    connection.execute(
        "INSERT INTO column_rules (doc_type, role, action) VALUES (?, ?, ?)"
        " ON CONFLICT(doc_type, role) DO UPDATE SET action = excluded.action",
        (doc_type, role, action),
    )
    connection.commit()
    return previous or ""


def reset_rules(connection: Any, doc_type: str) -> None:
    """Убирает правила типа: состав книги возвращается к умолчанию."""
    ensure_tables(connection)
    connection.execute("DELETE FROM column_rules WHERE doc_type = ?", (doc_type,))
    connection.commit()
