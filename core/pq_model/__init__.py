"""Модель таблиц, которые должны совпадать с выводом Power Query (эталон — шаблоны).

Реализованы ВОР и СО (`ФайлBinary`). В ВОР перенесено всё: шапка, идентификация
строки, роли документа, разметка разделов, `КолВо`/`ДопКолВО`,
`ЛистыРД`/`NППРДСО` и условная колонка `Предупреждение`. В СО перенесено всё:
шапка, идентификация строки, роли, `Раздел`, `РазделНПП`, `Комплект`, `Проверка`,
сворачивание повторов `NПП` (`so_table.fold_repeats`) и `КлючСО`.
Связь `Связь_ВОР_СО` и листы книги ВОР+СО (`Пересечение`, `Только_в_СО`,
`Только_в_ВОР`, `Ошибки`) — в `link_table` и `sheets`.
"""

from __future__ import annotations

from functools import partial
from typing import Any, Callable

from core.pq_model import link_table, sheets, so_table, vor_table

BUILDERS: dict[str, Callable[..., tuple[list[str], list[list[Any]]]]] = {
    "vor": vor_table.build,
    "so": so_table.build,
    "link": link_table.build,
    "link_book": link_table.build_book,
    "crossing": partial(sheets.build, "crossing"),
    "only_so": partial(sheets.build, "only_so"),
    "only_vor": partial(sheets.build, "only_vor"),
    "errors": partial(sheets.build, "errors"),
    "summary": partial(sheets.build, "summary"),
    "errors_ranked": partial(sheets.build, "errors_ranked"),
}


def build(kind: str, connection: Any, file_ids: list[int],
          so_history: list[dict[str, Any]] | None = None) -> tuple[list[str], list[list[Any]]]:
    """Колонки эталона и строки таблицы для указанных документов.

    `so_history` — строки СО предыдущего изменения: принимает только `errors_ranked`
    (причина группового сдвига ссылок, в. 13), остальные таблицы его не знают.
    """
    try:
        builder = BUILDERS[kind]
    except KeyError:
        raise ValueError(f"неизвестная таблица: {kind} (есть: {', '.join(sorted(BUILDERS))})") from None
    if so_history is not None:
        return builder(connection, file_ids, so_history=so_history)
    return builder(connection, file_ids)
