"""Таблица `ФайлBinary` ВОР (18 колонок) — эталон `PQ/ВОР/шаблон ВОР.xlsx`.

Перенесено: идентификация строки, роли документа, разметка разделов (`Раздел`)
и удаление строк-заголовков разделов (`ВОР_База.pq`, шаг `РазметитьРазделы`).
Не перенесено: `ДопКолВО`, `ЛистыРД`, `NППРДСО` и та часть `Проверки`, которая
считается вместе с `ДопКолВО` (пометки «КолВо не число» и разбитого `КолВо`).
"""

from __future__ import annotations

import itertools
import re
from typing import Any

from core.pq_model import common

COLUMNS = (
    "ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица", "Строка",
    "NПП", "NВЛСР", "НаименованиеРабот", "ЕдИзм", "КолВо", "ДопКолВО", "ЛистыРД", "NППРДСО",
    "ФормулаРасРасОбъРабИРасМат", "Раздел", "Проверка",
)

# Роли, которые берутся из канонической строки документа: имя в книге -> каноническое имя.
ROLES = {
    "NПП": "NПП",
    "NВЛСР": "NЛСР",
    "НаименованиеРабот": "НаименованиеРабот",
    "ЕдИзм": "ЕдИзм",
    "КолВо": "КолВо",
    "ФормулаРасРасОбъРабИРасМат": "ФормулаРасчета",
}

# Поля, которые PQ вычисляет запросом, а Python пока не переносил.
PENDING = ("ДопКолВО", "ЛистыРД", "NППРДСО")

# Служебные колонки разметки разделов (`ВОР_База.pq`, `служебные`): их значения
# не считаются данными строки. Остальные колонки таблицы документа — «прочие».
SERVICE = frozenset({
    "НаименованиеРабот", "NПП", "Таблица", "ИмяФайла", "ИдСтроки",
    "ШифрПроекта", "НомИзмПроекта", "ДатаИзм",
})

MARK_WITHOUT_SUBORDINATES = "номер без данных и без подчинённых: возможно, заголовок раздела"


def build(connection: Any, file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    rows: list[dict[str, Any]] = []
    for file_id in file_ids:
        rows.extend(common.document_rows(connection, int(file_id)))
    rows.sort(key=common.sort_key)
    table: list[list[Any]] = []
    for group in _groups(rows):
        for row, mark in zip(group, mark_sections(group)):
            if mark["Удалить"]:
                continue
            item: list[Any] = [row.get(name) if name in common.IDENTITY else "" for name in COLUMNS]
            for name, canonical in ROLES.items():
                item[COLUMNS.index(name)] = common.role_value(row, canonical)
            item[COLUMNS.index("Раздел")] = mark["Раздел"]
            item[COLUMNS.index("Проверка")] = mark["Проверка"]
            table.append(item)
    return list(COLUMNS), table

def _groups(rows: list[dict[str, Any]]) -> list[list[dict[str, Any]]]:
    """Строки по файлам и таблицам: разметка разделов не перетекает между ними."""
    key = lambda row: (row.get("ИмяФайла") or "", int(row.get("Таблица") or 0))  # noqa: E731
    return [list(group) for _, group in itertools.groupby(rows, key=key)]


def mark_sections(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Разметка разделов и пометки — шаг `РазметитьРазделы` запроса `ВОР_База.pq`.

    Заголовок раздела — строка, где заполнено только `НаименованиеРабот`; она
    удаляется из таблицы, а её текст добавляется уровнем в путь `Раздел`.
    Подряд идущие заголовки образуют путь; новая группа из m заголовков заменяет
    последние m уровней, заголовок ЗАГЛАВНЫМИ начинает путь заново.
    """
    path: list[str] = []
    batch: list[str] = []
    marks: list[dict[str, Any]] = []
    for index, row in enumerate(rows):
        if _is_header(row):
            batch.append(common.role_text(row, "НаименованиеРабот"))
            marks.append({"Раздел": "", "Проверка": "", "Удалить": True})
            continue
        if batch:
            path = _apply_path(path, batch)
            batch = []
        marks.append({"Раздел": " | ".join(path), "Проверка": _checks(rows, index), "Удалить": False})
    return marks


def _checks(rows: list[dict[str, Any]], index: int) -> str:
    """Пометки строки в `Проверка` (пометки по `КолВо` — вместе с `ДопКолВО`)."""
    row = rows[index]
    found: list[str] = []
    if _is_number_without_data(row) and not _has_subordinate(rows, index):
        found.append(MARK_WITHOUT_SUBORDINATES)
    number = common.role_text(row, "NПП")
    if number and re.sub(r"[0-9.]", "", number):
        found.append("NПП не номер: " + number)
    return "; ".join(found)


def _is_header(row: dict[str, Any]) -> bool:
    """Заголовок раздела: есть наименование, нет номера, остальные колонки пусты."""
    return (bool(common.role_text(row, "НаименованиеРабот"))
            and not common.role_text(row, "NПП")
            and _others_blank(row))


def _is_number_without_data(row: dict[str, Any]) -> bool:
    """Строка с номером, но без данных: пункт с составом либо потерянный заголовок."""
    return (bool(common.role_text(row, "НаименованиеРабот"))
            and bool(common.role_text(row, "NПП"))
            and _others_blank(row))


def _others_blank(row: dict[str, Any]) -> bool:
    """«Прочие» колонки пусты или повторяют наименование (заголовок из объединённой ячейки)."""
    headers = row.get("_headers") or []
    name = common.role_text(row, "НаименованиеРабот")
    for index, cell in enumerate(row.get("_cells") or []):
        role = headers[index] if index < len(headers) else ""
        if role in SERVICE:
            continue
        value = common.text(cell)
        if value and value != name:
            return False
    return True


def _apply_path(path: list[str], batch: list[str]) -> list[str]:
    """Новая группа заголовков заменяет последние уровни пути (или начинает его заново)."""
    if not path or _is_upper(batch[0]):
        return list(batch)
    return list(path[: max(0, len(path) - len(batch))]) + list(batch)


def _is_upper(value: str) -> bool:
    """Заголовок ЗАГЛАВНЫМИ буквами (`Text.Upper(s) = s and Text.Lower(s) <> s`)."""
    return value == value.upper() and value != value.lower()


def _has_subordinate(rows: list[dict[str, Any]], index: int) -> bool:
    """У строки есть подчинённый пункт: следующий `NПП` начинается с её номера и точки."""
    if index + 1 >= len(rows):
        return False
    number = common.role_text(rows[index], "NПП").rstrip(".")
    following = common.role_text(rows[index + 1], "NПП")
    return bool(following) and following.startswith(number + ".")

