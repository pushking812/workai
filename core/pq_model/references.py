"""Ссылки ВОР на чертежи и спецификации — запросы шаблона ВОР.

Перенесены шаги `fnSplitReferences`, `fnParseChertezhi` (`fnParseChertezhiLines`),
`fnParseSpec` и `fnSpecFromName`: из текста колонки `СсылкаНаЧерСпе` получаются
`ЛистыРД` и `NППРДСО` таблицы `ФайлBinary`.

Разделитель ссылок — параметр книги `Prefix` (лист `Prefix`), например
`ЕСТ-ПМ-80825-`. Здесь он выводится из шифра комплекта (`project_prefix`):
всё до номера проекта включительно.

Числа в диапазонах (`Лист 6 - 8`) разбираются как `Number.FromText`: запись
с точкой на конце (`8.`) числом не считается — поэтому `2-8.` в АСПЗ остаётся
как есть и попадает в `Предупреждение` (следующий шаг переноса).
"""

from __future__ import annotations

import re
from typing import Any

# Знаки, по которым `fnParseChertezhiLines` отделяет шифр от перечня листов.
_ANCHORS = (".", ",", "/", " ", ":", ";")
# Символы, которые остаются в перечне листов после очистки.
_SHEET_CHARS = "0123456789,-."
_SPEC_CHARS = "0123456789,.-"
_SPEC_DASHES = (("(", ","), (")", ","), (";", ","), ("–", "-"), ("—", "-"), ("−", "-"))
_NAME_TRIM = " .№ицяюей"
_DIGITS = "0123456789"
_NUMBER_RE = re.compile(r"[+-]?(?:\d+(?:\.\d+)?|\.\d+)")
# Маркеры спецификации: полная запись `fnSplitReferences` — `.СО`, короткая — `.С`
# (шифр спецификации заканчивается на `.С`: `ЕСТ-ПМ-80825-Р-1-АПТ.С поз.14.`).
# Короткая запись считается маркером, только если сразу за `.С` нет буквы,
# иначе `.СХ`, `.СП` и подобные шифры чертежей стали бы спецификациями.
_SPEC_LONG = ".СО"
_SPEC_SHORT = re.compile(r"\.С(?![А-Яа-яЁёA-Za-z])")
# Шифр комплекта: `ЕСТ-ПМ-80825-Р-1-АПС`, `ЕСТ-ПМ-80825-1-АПС` → `ЕСТ-ПМ-80825-`.
_PROJECT_RE = re.compile(r"^(.+?-\d{3,})-")


def project_prefix(code: Any) -> str:
    """Параметр `Prefix` книги ВОР по шифру комплекта: часть с номером проекта и дефисом."""
    match = _PROJECT_RE.match(str(code or "").strip())
    return match.group(1) + "-" if match else ""


def spec_position(text: Any) -> tuple[int, int]:
    """Маркер спецификации в строке ссылки: позиция и длина (`-1, 0` — маркера нет).

    Сначала ищется полная запись `.СО`, затем короткая `.С` (шифр спецификации
    заканчивается на `.С`, например `ЕСТ-ПМ-80825-Р-1-АПТ.С поз.14.`). Короткая
    запись принимается, только если следующего знака нет или он не буква.
    """
    upper = _text(text).upper()
    position = upper.find(_SPEC_LONG)
    if position > -1:
        return position, len(_SPEC_LONG)
    match = _SPEC_SHORT.search(upper)
    if match:
        return match.start(), match.end() - match.start()
    return -1, 0


def split_references(text: Any, prefix: str) -> dict[str, str | None]:
    """`fnSplitReferences`: текст ссылок → {'Чертежи': …, 'Спецификации': …}.

    Строки результата соединяются переводом строки. Текст режется по префиксу;
    кусок с маркером спецификации (`.СО` или короткая запись `.С`) — спецификация,
    без него — чертёж; смешанный кусок (`…. Л. 5 ….СО поз. 3`) делится на чертёж
    и спецификацию.
    """
    if not prefix:
        raise ValueError("не задан префикс ссылок (Prefix): не удалось определить по шифру")
    flat = _text(text).replace("\n", " ").replace("\r", " ")
    draws: list[str] = []
    specs: list[str] = []
    for chunk in flat.split(prefix)[1:]:
        full = prefix + chunk.strip()
        upper = full.upper()
        pos_spec, _marker = spec_position(full)
        has_spec = pos_spec > -1
        mixed = has_spec and (". Л." in upper or ".Л." in upper)
        if mixed and pos_spec > 0:
            draw: str | None = full[:pos_spec]
        elif not has_spec:
            draw = full
        else:
            draw = None
        if mixed:
            spec: str | None = full[: full.find(".")] + full[pos_spec:]
        elif has_spec:
            spec = full
        else:
            spec = None
        draw = None if draw is None else draw.lstrip(",").rstrip()
        spec = None if spec is None else spec.strip()
        if draw:
            draws.append(draw)
        if spec:
            specs.append(spec)
    return {"Чертежи": "\n".join(draws) or None, "Спецификации": "\n".join(specs) or None}


def parse_chertezhi(text: Any) -> dict[str, str]:
    """`fnParseChertezhi`: строки чертежей → {'ШифрРД': …, 'ЛистыРД': …}.

    Шифр — до первого разделителя (`.`, `,`, `/`, пробел, `:`, `;`); листы — цифры
    после первого числа, диапазоны `6-8` разворачиваются, дубли отбрасываются.
    """
    parsed = [_chertezhi_line(line) for line in _lines(text)]
    shifrs = _distinct(item["Шифр"] for item in parsed if item["Шифр"])
    sheets = _distinct(sheet for item in parsed for sheet in item["Листы"].split(",") if sheet)
    return {"ШифрРД": "\n".join(shifrs), "ЛистыРД": ",".join(sheets)}


def parse_spec(text: Any) -> dict[str, str]:
    """`fnParseSpec`: строки спецификаций → {'ШифрРДСО': …, 'NППРДСО': …}.

    Позиции — числа после `.СО`, диапазоны `11.4-11.6` разворачиваются; диапазон
    с разными уровнями (`2.1-3.4`) заменяется на `ОШИБКА_УРОВНЕЙ(…)`.
    """
    parsed = [_spec_line(line) for line in _lines(text)]
    shifrs = _distinct(item["Шифр"] for item in parsed if item["Шифр"])
    numbers = _distinct(number for item in parsed for number in item["Листы"].split(",") if number)
    return {"ШифрРДСО": "\n".join(shifrs), "NППРДСО": ",".join(numbers)}


def spec_from_name(name: Any) -> str:
    """`fnSpecFromName`: позиции СО из наименования работ («см. спец. Поз. 73», «поз. 12.14, 12.15»)."""
    text = (_text(name).lower().replace("ё", "е").replace(", ", ",")
            .replace("\xa0", " ").replace("–", "-"))
    found: list[str] = []
    for part in text.split("поз")[1:]:
        found.extend(parse_spec(".СО " + _spec_numbers(part))["NППРДСО"].split(","))
    return ",".join(_distinct(value for value in found if value))


def merge_numbers(*values: Any) -> str:
    """`NППРДСО_все` в `ФайлBinary`: номера из ссылок и из наименования без повторов."""
    numbers = [item for value in values for item in _text(value).split(",") if item]
    return ",".join(_distinct(numbers))


def _chertezhi_line(line: str) -> dict[str, str]:
    """Строка перечня чертежей: шифр и листы (`fnParseChertezhiLines`)."""
    pos = _min_position(line, _ANCHORS)
    shifr = line[:pos].strip() if pos > -1 else line.strip()
    raw = line[pos + 1:] if pos > -1 else ""
    first = _first_digit(raw)
    cut = raw[first:] if first > -1 else ""
    step1 = cut.replace("(", ",").replace(")", ",")
    step2 = _keep(step1, _SHEET_CHARS).replace(",-", "-").replace("-,", "-")
    cleaned = ",".join(part for part in step2.split(",") if part != "")
    expanded = [sheet for item in cleaned.split(",") for sheet in _expand(item, spec=False)]
    return {"Шифр": shifr, "Листы": ",".join(expanded)}


def _spec_line(line: str) -> dict[str, str]:
    """Строка перечня спецификаций: шифр и позиции (`fnParseSpec`)."""
    pos, marker = spec_position(line)
    shifr = line[:pos].strip() if pos > -1 else line.strip()
    raw = line[pos + marker:] if pos > -1 else ""
    first = _first_digit(raw)
    cut = raw[first:] if first > -1 else raw.strip()
    for source, target in _SPEC_DASHES:
        cut = cut.replace(source, target)
    step2 = _keep(cut, _SPEC_CHARS).replace(",-", "-").replace("-,", "-")
    step2 = step2.replace("-.", "-").replace(".-", "-")
    parts = [part.strip(".") for part in step2.split(",")]
    cleaned = ",".join(part for part in parts if part != "")
    expanded = [number for item in cleaned.split(",") for number in _expand(item, spec=True)]
    return {"Шифр": shifr, "Листы": ",".join(expanded)}


def _expand(item: str, spec: bool) -> list[str]:
    """Диапазон `6-8` / `11.4-11.6` → список позиций (шаг `Expanded` обоих запросов)."""
    parts = item.split("-")
    if len(parts) != 2:
        return [item]
    start, end = parts[0].split("."), parts[1].split(".")
    if start[:-1] != end[:-1]:
        return ["ОШИБКА_УРОВНЕЙ(" + item + ")"] if spec else [item]
    first, last = _number(start[-1]), _number(end[-1])
    if first is None or last is None or last < first:
        return [item]
    prefix = ".".join(start[:-1]) + "." if start[:-1] else ""
    steps = range(int(last - first) + 1)
    return [prefix + _number_text(first + step) for step in steps]


def _number(value: str) -> float | None:
    """`Number.FromText` в `try otherwise null`: запись с точкой на конце (`8.`) — не число."""
    return float(value) if _NUMBER_RE.fullmatch(value) else None


def _number_text(value: float) -> str:
    return str(int(value)) if float(value).is_integer() else str(value)


def _min_position(text: str, anchors: tuple[str, ...]) -> int:
    found = [position for position in (text.find(anchor) for anchor in anchors) if position > -1]
    return min(found) if found else -1


def _first_digit(text: str) -> int:
    for index, char in enumerate(text):
        if char in _DIGITS:
            return index
    return -1


def _spec_numbers(text: str) -> str:
    """`Номера` из `fnSpecFromName`: остаток после «поз» до первого недопустимого знака."""
    start = text.lstrip(_NAME_TRIM)
    if not start or start[0] not in _DIGITS:
        return ""
    length = 0
    for char in start:
        if char not in _SPEC_CHARS:
            break
        length += 1
    return start[:length]


def _lines(value: Any) -> list[str]:
    return [line for line in _text(value).split("\n") if line.strip()]


def _text(value: Any) -> str:
    return "" if value is None else str(value)


def _keep(text: str, allowed: str) -> str:
    return "".join(char for char in text if char in allowed)


def _distinct(values) -> list[str]:
    return list(dict.fromkeys(values))

