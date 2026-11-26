"""Числовые значения ячеек: объёмы и длины (одно правило для разбора и отчётов).

`core.pivot` переэкспортирует эти функции (`pivot.as_number`,
`pivot.as_length_number`), поэтому отчёты, книги и парсеры читают числа
одинаково. Отдельный модуль нужен, чтобы `core.parsers` не зависел от модуля
сводных.
"""

from __future__ import annotations

import re
from typing import Any


def as_number(value: Any) -> float | None:
    """Число из значения ссылки: пусто, число или текст с пробелами и запятой."""
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).replace("\xa0", "").replace(" ", "").replace(",", "."))
    except ValueError:
        return None


# Длина — одно число без пробелов: `'1 234 567'` в журнале означает склейку
# нескольких значений (`as_number` снял бы пробелы и получил миллионы метров).
LENGTH_TEXT_RE = re.compile(r"^-?\d+(?:[.,]\d+)?$")


def as_length_number(value: Any) -> float | None:
    """Число длины: одно числовое значение (`'87'`, `'0,5'`, `'1979'`).

    `as_number` выбрасывает все пробелы, поэтому склеенная ячейка журнала
    `'87 130 84'` (несколько позиций кабеля в одной строке) стала бы
    8 713 084 м. Длины читаются этой функцией: пробелы в значении — признак
    склейки, такое значение остаётся текстом и видно в книге и в `Ошибки`.
    """
    if value is None or value == "" or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).replace("\xa0", " ").strip()
    if not LENGTH_TEXT_RE.match(text):
        return None
    return float(text.replace(" ", "").replace(",", "."))
