"""Разбиение строки кабельного журнала на позиции.

В журналах одна строка пункта иногда содержит несколько позиций кабеля: ячейки
блока «По проекту» набраны в 2–3 строки и читаются сверху вниз —

    ПвБПнг(А)-HF         5х2,5      87
    ППГнг(А)-HF          5х2,5      130
    ППГнг(А)-HF          3х2,5      84

`core.parsers.docx_parser.cell_parts` отдаёт такую ячейку списком строк, а
`clean_cell_text` склеивает её пробелом. Склейка ломает длину: `'87 130 84'`
превращается в одно «число» 8 713 084 м (`core.pivot.as_number` выбрасывает
пробелы), поэтому строка раскладывается на позиции до всех остальных правок
разбора (`expand_ditto`, `merge_wrapped_names`).

Правила (согласованы с пользователем, 2026-11-26):

* разбиваем только блок «По проекту» — «Марка», «Кол, число и сечение жил»,
  «Длина, м»; трасса, участок и обозначение повторяются в каждой позиции;
* число позиций задаёт длина: в ней должно быть ≥ 2 числовых значений,
  каждое значение — число (`'13'`, `'0,5'`; `'+ 4 м в алюмин. коробке'` — нет);
* марка и жильность: одно значение повторяется во всех позициях, ровно `n` —
  раскладывается по позициям, иное число строк — строка не разбивается;
* `- // -` в многозначной ячейке — строка не разбивается: `expand_ditto`
  подставил бы значение предыдущей строки, а не предыдущей позиции.

Нерозобранные строки попадают в `ParsedTable.position_splits` и на лист
`Ошибки` книг: причина видна пользователю, а не теряется молча.
"""

from __future__ import annotations

from typing import Any, Sequence

from core.numbers import as_length_number
from core.parsers.cells import is_ditto

# Роли блока «По проекту» (хвосты канонических имён парсера).
MARK = "Марка"
SECTION = "КолЧислоИСечЖил"
LENGTH = "ДлинаМ"
_PROJECT = "ПоПроекту|"
# Блоки, из которых колонки не берутся: «Проложен» — заготовка по факту,
# «Проход через» — труба, ящик и лоток (свои длины, не кабель).
_SKIPPED_BLOCKS = ("Проложен", "ПроходЧерез")
ROLES: tuple[str, ...] = (MARK, SECTION, LENGTH)


def cable_roles(headers: Sequence[str]) -> dict[str, int | None]:
    """Индексы колонок блока «По проекту»: марка, жильность, длина.

    Сначала ищется уровень «ПоПроекту» (`КабельПровод|ПоПроекту|Марка`), затем
    любой хвост без блоков «Проложен» и «Проход через» — так же выбирает
    колонки эталон `core.cable_docs._col`.
    """
    return {role: column(headers, role) for role in ROLES}


def column(headers: Sequence[str], suffix: str) -> int | None:
    for index, header in enumerate(headers):
        if header == _PROJECT + suffix or header.endswith("|" + _PROJECT + suffix):
            return index
    for index, header in enumerate(headers):
        if header != suffix and not header.endswith("|" + suffix):
            continue
        if any(block in header for block in _SKIPPED_BLOCKS):
            continue
        return index
    return None


def is_length(value: str) -> bool:
    """Значение длины из строки ячейки — одно число (`'87'`, `'0,5'`)."""
    return as_length_number(value) is not None


def expand_positions(
    table: list[list[str]],
    lines: list[list[list[str]]],
    role_headers: Sequence[str],
    data_start: int,
) -> tuple[list[list[str]], list[str]]:
    """Раскладывает строки с несколькими позициями кабеля на отдельные строки.

    `table` — строки ячеек склеенным текстом, `lines` — те же строки по
    абзацам (`core.parsers.docx_parser.extract_tables_with_lines`), `role_headers`
    — шапка таблицы или шапка первой таблицы документа для продолжений.
    Строки шапки (`data_start`) не трогаются. Возвращает новую таблицу и
    замечания о строках, которые разбить не удалось (с причиной).
    """
    roles = cable_roles(role_headers)
    if any(index is None for index in roles.values()):
        return table, []
    mark_i, section_i, length_i = (int(roles[role]) for role in ROLES)
    result: list[list[str]] = []
    notes: list[str] = []
    for index, row in enumerate(table):
        cells = lines[index] if index < len(lines) else []
        if index < data_start or not cells:
            result.append(row)
            continue
        marks, sections, lengths = _parts(cells, mark_i), _parts(cells, section_i), _parts(cells, length_i)
        if len(lengths) < 2:
            result.append(row)
            continue
        reason = _skip_reason(marks, sections, lengths)
        if reason:
            notes.append("%s: %s" % (_label(row), reason))
            result.append(row)
            continue
        count = len(lengths)
        for position in range(count):
            item = list(row)
            item[mark_i] = marks[position] if len(marks) == count else marks[0]
            item[section_i] = sections[position] if len(sections) == count else sections[0]
            item[length_i] = lengths[position]
            result.append(item)
    return result, notes


def _parts(cells: list[list[str]], index: int) -> list[str]:
    return list(cells[index]) if index < len(cells) else []


def _skip_reason(marks: list[str], sections: list[str], lengths: list[str]) -> str:
    """Причина, по которой строку не разбиваем; пусто — можно разбивать."""
    if not all(is_length(value) for value in lengths):
        return "длина набрана с примечанием — строка не разбита"
    count = len(lengths)
    if len(marks) not in (1, count) or len(sections) not in (1, count):
        return "число строк марки или жильности не совпало с длиной — строка не разбита"
    if any(is_ditto(value) for value in marks + sections):
        return "в позициях стоит «- // -» — строка не разбита"
    return ""


def _label(row: Sequence[Any]) -> str:
    """Подпись строки для замечания: первое заполненное значение (позиция)."""
    for value in row:
        text = str(value or "").strip()
        if text:
            return "строка «%s»" % (text if len(text) <= 40 else text[:39] + "…")
    return "строка без обозначения"
