"""Таблица `ФайлBinary` ВОР (18 колонок) — эталон `PQ/ВОР/шаблон ВОР.xlsx`.

Перенесено: идентификация строки, роли документа, разбор `КолВо`/`ЕдИзм`
(`ДопКолВО`, пометки в `Проверку`), разметка разделов (`Раздел`), удаление
строк-заголовков разделов (`ВОР_База.pq`), `ЛистыРД` и `NППРДСО` из
`СсылкаНаЧерСпе` (`core/pq_model/references.py`). Колонка `Предупреждение`
(`ФайлBinary.pq:51–67`) условная: она добавляется 19-й, только если в `ЛистыРД`
или `NППРДСО` есть недопустимые знаки (`warning`).
"""

from __future__ import annotations

import itertools
import math
import re
from typing import Any

from core.pq_model import common, references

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

# Служебные колонки разметки разделов (`ВОР_База.pq`, `служебные`): их значения
# не считаются данными строки. Остальные колонки таблицы документа — «прочие».
SERVICE = frozenset({
    "НаименованиеРабот", "NПП", "Таблица", "ИмяФайла", "ИдСтроки",
    "ШифрПроекта", "НомИзмПроекта", "ДатаИзм",
})

MARK_WITHOUT_SUBORDINATES = "номер без данных и без подчинённых: возможно, заголовок раздела"
MARK_QUANTITY_SPLIT = "КолВо из нескольких значений «{value}»: взято первое, остальные в ДопКолВО"

# Условная 19-я колонка `ФайлBinary`: остаётся, только если есть сообщения.
WARNING = "Предупреждение"
# Знаки, допустимые в `ЛистыРД`/`NППРДСО` — набор `fnOnlyAllowedChars` из `ФайлBinary.pq`.
ALLOWED_REFERENCE_CHARS = "0123456789,."


def build(connection: Any, file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    rows: list[dict[str, Any]] = []
    for file_id in file_ids:
        rows.extend(common.document_rows(connection, int(file_id)))
    rows.sort(key=common.sort_key)
    table: list[list[Any]] = []
    warnings: list[str] = []
    for group in _groups(rows):
        for row, mark in zip(group, mark_sections(group)):
            if mark["Удалить"]:
                continue
            parsed = _quantity(row)
            sheets = _sheets(row)
            item: list[Any] = [row.get(name) if name in common.IDENTITY else "" for name in COLUMNS]
            for name, canonical in ROLES.items():
                item[COLUMNS.index(name)] = common.role_value(row, canonical)
            item[COLUMNS.index("NПП")] = trim_number(common.role_value(row, "NПП"))
            item[COLUMNS.index("ЕдИзм")] = parsed["ЕдИзм"]
            item[COLUMNS.index("КолВо")] = parsed["КолВо"]
            item[COLUMNS.index("ДопКолВО")] = parsed["ДопКолВО"]
            item[COLUMNS.index("ЛистыРД")] = sheets["ЛистыРД"]
            item[COLUMNS.index("NППРДСО")] = sheets["NППРДСО"]
            item[COLUMNS.index("Раздел")] = mark["Раздел"]
            item[COLUMNS.index("Проверка")] = mark["Проверка"]
            table.append(item)
            warnings.append(warning(sheets))
    columns = list(COLUMNS)
    if any(warnings):
        # шаг `Данные` в `ФайлBinary.pq`: столбец остаётся, только если в нём есть значения
        columns.append(WARNING)
        table = [item + [message] for item, message in zip(table, warnings)]
    return columns, table


def trim_number(value: Any) -> str:
    """`НомераНормализованы` (`ВОР_База.pq:111`): `Text.TrimEnd(Text.Trim(NПП), ".")`."""
    return common.text(value).rstrip(".")


def warning(sheets: dict[str, str]) -> str:
    """`Предупреждение` строки — шаги 51–60 запроса `ФайлBinary.pq`.

    `fnOnlyAllowedChars` по `ЛистыРД` и `NППРДСО`: если в значении есть знаки вне
    `0123456789,.` (в АСПЗ это `2-8.`), пишется «<колонка>: <значение>»; несколько
    сообщений соединяются через ` | `. Пустое значение считается допустимым.
    """
    messages: list[str] = []
    for name in ("ЛистыРД", "NППРДСО"):
        value = common.text(sheets.get(name))
        if any(char not in ALLOWED_REFERENCE_CHARS for char in value):
            messages.append(f"{name}: {value}")
    return " | ".join(messages)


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
    """Пометки строки в `Проверка` — как в шаге `РазметитьРазделы` (`ВОР_База.pq`)."""
    row = rows[index]
    parsed = _quantity(row)
    found: list[str] = []
    if _is_number_without_data(row) and not _has_subordinate(rows, index):
        found.append(MARK_WITHOUT_SUBORDINATES)
    number = common.role_text(row, "NПП")
    if number and re.sub(r"[0-9.]", "", number):
        found.append("NПП не номер: " + number)
    if parsed["КолВоИсх"] and parsed["КолВо"] is None:
        found.append("КолВо не число: " + parsed["КолВоИсх"])
    if parsed["Пометка"]:
        found.append(parsed["Пометка"])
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


def _quantity(row: dict[str, Any]) -> dict[str, Any]:
    """Разбор `КолВо` строки с запоминанием: результат нужен и сборке, и `Проверке`."""
    cached = row.get("_quantity")
    if cached is None:
        cached = quantity(common.role_value(row, "КолВо"), common.role_value(row, "ЕдИзм"))
        row["_quantity"] = cached
    return cached


def _sheets(row: dict[str, Any]) -> dict[str, str]:
    """`ЛистыРД` и `NППРДСО` строки — шаги `ФайлBinary` 13–27 над `СсылкаНаЧерСпе`.

    Ссылки делятся по `Prefix` (выводится из шифра комплекта), разбираются
    `fnParseChertezhi` и `fnParseSpec`; к `NППРДСО` добавляются позиции СО,
    указанные в наименовании работ (`fnSpecFromName`). Без шифра проекта
    (префикс не определить) обе колонки пустые.
    """
    cached = row.get("_sheets")
    if cached is None:
        prefix = references.project_prefix(row.get("ШифрПроекта"))
        split = references.split_references(
            common.role_text(row, "СсылкаНаЧерСпе"), prefix) if prefix else {}
        cached = {
            "ЛистыРД": references.parse_chertezhi(split.get("Чертежи"))["ЛистыРД"],
            "NППРДСО": references.merge_numbers(
                references.parse_spec(split.get("Спецификации"))["NППРДСО"],
                references.spec_from_name(common.role_text(row, "НаименованиеРабот"))),
        }
        row["_sheets"] = cached
    return cached


def quantity(value: Any, unit: Any) -> dict[str, Any]:
    """Разбор `КолВо`/`ЕдИзм` — шаг `разобрать` запроса `ВОР_База.pq` (44–89).

    Несколько значений в ячейке (`17,6 6,1 11,5` при `м3 м3 м3`, `166/8,3` при
    `м2/ м3`) делятся, только если число значений равно числу единиц: в `КолВо` и
    `ЕдИзм` остаётся первое, остальные идут в `ДопКолВО` через ` | `. Произведение
    `32х8` даёт `КолВо` 256 и `ДопКолВО` «32 шт.». «1 775» (разряды) не делится.
    Если первое значение не равно сумме остальных (или значения через `/`) —
    пометка в `Проверку`: решает пользователь.
    """
    source = common.text(value)
    single = None if unit is None else common.text(unit)
    result: dict[str, Any] = {"КолВо": None, "ЕдИзм": single, "ДопКолВО": "",
                              "Пометка": "", "КолВоИсх": source}
    if value is None:
        return result
    slash = "/" in source
    parts = _split(source, slash)
    units = _split(single, slash)
    thousands = (not slash and len(parts) > 1 and len(units) != len(parts)
                 and all(len(part) == 3 and part.isdigit() for part in parts[1:]))
    divide = (len(parts) > 1 and len(parts) == len(units) and not thousands
              and all(_is_number_text(part) for part in parts))
    products = re.split(r"[xXхХ×*]", source.replace("\xa0", "").replace(" ", ""))
    if not slash and len(products) == 2 and all(_is_number_text(part) for part in products):
        left, right = _as_number(products[0]), _as_number(products[1])
        if left is not None and right is not None:
            product = round(left * right, 6)
            result["КолВо"] = int(product) if float(product).is_integer() else product
            result["ДопКолВО"] = products[0] + " шт."
            return result
    if not divide:
        result["КолВо"] = _as_number(source)
        return result
    numbers = [_as_number(part) for part in parts]
    if any(number is None for number in numbers):
        result["КолВо"] = _as_number(source)
        return result
    result["КолВо"] = numbers[0]
    result["ЕдИзм"] = units[0]
    result["ДопКолВО"] = " | ".join(
        "%s %s" % (part, units[index + 1]) for index, part in enumerate(parts[1:]))
    if slash or abs(numbers[0] - sum(numbers[1:])) >= 0.051:
        result["Пометка"] = MARK_QUANTITY_SPLIT.format(value=source)
    return result


def _is_number_text(value: str) -> bool:
    """`числоТекст` из `ВОР_База.pq`: только цифры и разделители, хотя бы одна цифра."""
    return (bool(value) and re.sub(r"[0-9,.]", "", value) == ""
            and re.sub(r"[.,]", "", value) != "")


def _split(value: str | None, slash: bool) -> list[str]:
    """`разбить` из `ВОР_База.pq`: NBSP → пробел, деление по `/` либо по пробелу."""
    text = "" if value is None else str(value).replace("\xa0", " ")
    parts = text.split("/") if slash else text.split(" ")
    return [part.strip() for part in parts if part.strip()]


def _as_number(value: Any) -> int | float | None:
    """`БезопасноеКолВо`: запятая → точка, пробелы убираются, не число → None."""
    text = common.text(value).replace("\xa0", "").replace(" ", "").replace(",", ".")
    if not text:
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    if not math.isfinite(number):
        return None
    return int(number) if number.is_integer() else number

