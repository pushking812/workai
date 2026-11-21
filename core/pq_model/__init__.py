"""Модель таблиц, которые должны совпадать с выводом Power Query (эталон — шаблоны).

Пока реализованы ВОР и СО (`ФайлBinary`). Перенесены шапка, идентификация
строки, роли документа, а для ВОР — разметка разделов и удаление строк-заголовков.
Остальные поля, которые PQ вычисляет шагами запросов (`ДопКолВО`, `ЛистыРД`,
`NППРДСО`, `КлючСО`, часть `Проверки`), пока пустые — это видно в отчёте сверки.
"""

from __future__ import annotations

from typing import Any, Callable

from core.pq_model import so_table, vor_table

BUILDERS: dict[str, Callable[..., tuple[list[str], list[list[Any]]]]] = {
    "vor": vor_table.build,
    "so": so_table.build,
}


def build(kind: str, connection: Any, file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    """Колонки эталона и строки таблицы для указанных документов."""
    try:
        builder = BUILDERS[kind]
    except KeyError:
        raise ValueError(f"неизвестная таблица: {kind} (есть: {', '.join(sorted(BUILDERS))})") from None
    return builder(connection, file_ids)
