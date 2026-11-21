"""Модель таблиц, которые должны совпадать с выводом Power Query (эталон — шаблоны).

Реализованы ВОР и СО (`ФайлBinary`). В ВОР перенесено всё: шапка, идентификация
строки, роли документа, разметка разделов, `КолВо`/`ДопКолВО`,
`ЛистыРД`/`NППРДСО` и условная колонка `Предупреждение`. В СО перенесено всё:
шапка, идентификация строки, роли, `Раздел`, `РазделНПП`, `Комплект`, `Проверка`,
сворачивание повторов `NПП` (`so_table.fold_repeats`) и `КлючСО`.
"""

from __future__ import annotations

from typing import Any, Callable

from core.pq_model import link_table, so_table, vor_table

BUILDERS: dict[str, Callable[..., tuple[list[str], list[list[Any]]]]] = {
    "vor": vor_table.build,
    "so": so_table.build,
    "link": link_table.build,
}


def build(kind: str, connection: Any, file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    """Колонки эталона и строки таблицы для указанных документов."""
    try:
        builder = BUILDERS[kind]
    except KeyError:
        raise ValueError(f"неизвестная таблица: {kind} (есть: {', '.join(sorted(BUILDERS))})") from None
    return builder(connection, file_ids)
