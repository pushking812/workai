"""Профили шапок таблиц и очистка колонок (Этап 1.3).

По аналогии со штампами (`detect_stamp_profile`) шапка сначала получает
профиль, а затем колонки чистятся по правилам профиля.

Профили кабельного журнала (КЖ):
* `cable_basic`   — 9–10 колонок: обозначение, трасса, кабель (по проекту / проложен);
* `cable_section` — 11 колонок: добавлен «Участок трассы кабеля» (дважды: до и
  после «по проекту»);
* `cable_pipes`   — 17 колонок: «Проход через» (труба, протяжной ящик) и бирки.

Колонки блока «Проложен» (в `cable_section` вместе со вторым «Участком трассы
кабеля») — заготовка для заполнения по факту. Блок не используется и
не выгружается никогда, даже если в нём есть данные: признак — уровень
«Проложен» в шапке, а не профиль. Часть журналов набирает первый столбец
с переносом («Обозна- чение кабеля, провода»), профиль у них `unknown`,
а блок «Проложен» тот же, поэтому отброс от профиля не зависит.

Заголовки сопоставляются с каноническими именами по справочнику
(`database.KZH_SYNONYMS` и другие) — как таблица алиасов в шаблонах Power Query:
вариант написания описан в справочнике, а не угадывается по шапке.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from core.parsers.cells import is_ditto
from core.parsers.docx_parser import LEVEL_SEPARATOR, HeaderScan, join_levels, scan_headers
from core.transformer.schema_analyzer import normalize_header

PROFILE_GENERIC = "generic"  # плоская шапка (ВОР, спецификации)
PROFILE_CABLE_BASIC = "cable_basic"
PROFILE_CABLE_SECTION = "cable_section"
PROFILE_CABLE_PIPES = "cable_pipes"
PROFILE_UNKNOWN = "unknown"  # иерархическая шапка, но не кабельный журнал

CABLE_PROFILES = (PROFILE_CABLE_BASIC, PROFILE_CABLE_SECTION, PROFILE_CABLE_PIPES)

# Ключевые имена строятся той же нормализацией, что и заголовки: правило
# усечения длинных названий не должно ломать определение профиля.
_CABLE_FIRST_COLUMN = normalize_header("Обозначение кабеля, провода").casefold()
_ROUTE_GROUP = normalize_header("Трасса").casefold()
_PIPES_GROUP = normalize_header("Проход через").casefold()
_SECTION_COLUMN = normalize_header("Участок трассы кабеля").casefold()
_FACT_GROUP = normalize_header("Проложен").casefold()


@dataclass
class ParsedTable:
    headers: list[str]
    rows: list[list[str]]
    profile: str
    hierarchical: bool
    # Пропущенные колонки: [(имя, причина)].
    dropped: list[tuple[str, str]] = field(default_factory=list)
    # Шифры документов по стадиям из шапки СВОР: {"П": "...", "Р": "..."}.
    stage_codes: dict[str, str] = field(default_factory=dict)
    # Все шапки до отбрасывания колонок и индексы оставленных (для продолжений таблицы).
    all_headers: list[str] = field(default_factory=list)
    keep: list[int] = field(default_factory=list)
    # Подозрительные значения `№ п/п` (скобки и т.п.): признак сбоя разбора.
    number_issues: list[str] = field(default_factory=list)
    # Строки с несколькими позициями кабеля, которые не удалось разбить
    # (причина рядом): попадают в `meta_json` документа и на лист `Ошибки`.
    position_splits: list[str] = field(default_factory=list)


# «Кол-во (стадия П) ЕСТ-ПМ-80825-1-ИОС2.2.ВОР»: имя, стадия, шифр документа.
# Стадия: кириллическая П/Р (латинскую P считаем русской Р).
_STAGE_QTY_RE = re.compile(
    r"^\s*кол-?во\s*"
    r"(?:\(\s*стадия\s*(?P<s1>[ПР])(?P<q1>[^)]*)\)"  # (стадия Р) / (стадия Р изм.1)
    r"|по\s+(?P<s2>[ПР])Д\s*(?:\((?P<q2>[^)]*)\))?)"  # По РД (изм. 2)
    r"\s*(?P<code>.*?)\s*$",
    re.IGNORECASE | re.DOTALL,
)


def split_stage_header(header: str) -> tuple[str, str, str]:
    """`Кол-во (стадия П) <шифр>` -> (`Кол-во (стадия П)`, `П`, `<шифр>`).

    Шифр документа в имя колонки не входит: он относится к файлу, а не к
    колонке. Стадия остаётся в имени, иначе колонки П и Р совпали бы.
    Варианты записи `(стадия Р изм.1) <шифр>` и `По РД (изм. 2) <шифр>`
    приводятся к тому же имени; пометка об изменении остаётся при шифре:
    `<шифр> (изм.1)`. Для остальных заголовков возвращается (заголовок, "", "").
    """
    match = _STAGE_QTY_RE.match(header or "")
    if not match:
        return header, "", ""
    stage = (match.group("s1") or match.group("s2")).upper().replace("P", "Р")
    note = re.sub(r"\s+", " ", (match.group("q1") or match.group("q2") or "")).strip()
    code = match.group("code")
    if note:
        code = ("%s (%s)" % (code, note)).strip()
    return "Кол-во (стадия %s)" % stage, stage, code


def detect_header_profile(headers: list[str], hierarchical: bool) -> str:
    """Профиль по набору колонок (имена уже нормализованы и склеены через `|`)."""
    if not hierarchical:
        return PROFILE_GENERIC
    paths = [header.casefold().split(LEVEL_SEPARATOR) for header in headers]
    is_cable = (
        bool(paths)
        and paths[0] == [_CABLE_FIRST_COLUMN]
        and any(path[0] == _ROUTE_GROUP and len(path) > 1 for path in paths)
    )
    if not is_cable:
        return PROFILE_UNKNOWN
    if any(path[0] == _PIPES_GROUP for path in paths):
        return PROFILE_CABLE_PIPES
    if any(path == [_SECTION_COLUMN] for path in paths):
        return PROFILE_CABLE_SECTION
    return PROFILE_CABLE_BASIC


def _is_group_only(headers: list[str], index: int) -> bool:
    """Колонка — только имя группы: другие колонки стоят под ней (`КабельПровод` без
    подколонки). Пустая такая колонка — артефакт склейки шапки."""
    header = headers[index]
    if not header or LEVEL_SEPARATOR in header:
        return False
    prefix = header.casefold() + LEVEL_SEPARATOR
    return any(
        other.casefold().startswith(prefix) for position, other in enumerate(headers) if position != index
    )


def _is_section_row(row: list[str]) -> bool:
    """Строка-раздел: все заполненные ячейки одинаковы («КЛ-6кВ» в каждой колонке)."""
    return len({cell for cell in row if cell}) == 1


def _fact_columns(headers: list[str]) -> list[int]:
    paths = [header.casefold().split(LEVEL_SEPARATOR) for header in headers]
    fact = [index for index, path in enumerate(paths) if _FACT_GROUP in path]
    if not fact:
        return []
    first = fact[0]
    # Второй «Участок трассы кабеля» перед блоком «Проложен» — часть заготовки.
    if first > 0 and headers[first - 1].casefold() in {h.casefold() for h in headers[: first - 1]}:
        fact.insert(0, first - 1)
    return fact


_NOT_NUMBER_CHARS = re.compile(r"[^0-9.]")
NUMBER_HEADERS = {"NПП", "N"}


def clean_row_numbers(headers: list[str], rows: list[list[str]]) -> list[list[str]]:
    """Значения `№ п/п` не правятся: скобка в номере — признак сбоя разбора,
    цифра при этом уже неверна, «починка» скрыла бы ошибку (см. `suspect_row_numbers`)."""
    return rows


def suspect_row_numbers(headers: list[str], rows: list[list[str]]) -> list[str]:
    """Значения колонки `№ п/п` с символами кроме цифр и точек (например `18)`)."""
    columns = [i for i, h in enumerate(headers) if normalize_header(h) in NUMBER_HEADERS]
    found: list[str] = []
    for row in rows:
        for i in columns:
            value = row[i] if i < len(row) else ""
            # Только числа с лишними знаками; текстовые строки разделов не в счёт.
            if re.search(r"\d", value) and _NOT_NUMBER_CHARS.search(value) and value not in found:
                found.append(row[i])
    return found


_NUMBER_TOKEN_RE = re.compile(r"\d[\d.]*")
_POSITION_HEADERS = {"nпп", "пп", "n", "поз"}
# Значение в колонке номера, которое пунктом не является: буквы в слове
# («УПСД ЭЭ (ЕДЦМ)», «2ЩАВ-2») — это обозначение изделия, оно уходит в примечание.
# Пункт — цифры с точками или одна буква/литера («а)», «a)»), скобки допустимы.
_POSITION_VALUE_RE = re.compile(r"[\d.\s]+|[A-Za-zА-Яа-я]")
# Номер, слипшийся с текстом: «1.Щит …» (в документе «1.Щит диспетчеризации»).
# Разделителем считается точка перед буквой; «1.5м кабель» номером не становится —
# после цифр идёт буква без разделителя.
_GLUED_NUMBER_RE = re.compile(r"^(\d+(?:\.\d+)*)\.([^\d\s.].*)$")


def _split_name_number(name: str) -> tuple[str, str] | None:
    """«1. 2. Кабель» → («1.2», «Кабель»); первое слово не номер → None.

    Номер — слово из цифр и точек. Если слово кончается точкой, а следующее тоже
    номер (`1. 2.`), они склеиваются. Номер, слипшийся с наименованием
    (`1.Щит диспетчеризации`), отделяется по точке (`_GLUED_NUMBER_RE`).
    """
    words = name.split()
    if not words:
        return None
    glued = _GLUED_NUMBER_RE.match(name.strip())
    if not _NUMBER_TOKEN_RE.fullmatch(words[0]):
        if glued is None:
            return None
        return glued.group(1), glued.group(2).strip()
    number, used = words[0], 1
    while used < len(words) and number.endswith(".") and _NUMBER_TOKEN_RE.fullmatch(words[used]):
        number += words[used]
        used += 1
    return number.rstrip("."), " ".join(words[used:])


NUMBERED_NAMES_SHARE = 0.75  # доля наименований с номером в начале (анализ СО: 84–95 % у нумерованных, 0 % у остальных)


def _names_are_numbered(rows: list[list[str]], name_col: int) -> bool:
    """Нумерация есть, если не меньше `NUMBERED_NAMES_SHARE` непустых наименований
    начинаются с номера (остальные — переносы строк и заголовки разделов)."""
    names = [row[name_col].strip() for row in rows if name_col < len(row) and row[name_col].strip()]
    if not names:
        return False
    numbered = sum(1 for n in names if _split_name_number(n) is not None)
    return numbered / len(names) >= NUMBERED_NAMES_SHARE


def _number_parts(value: str) -> tuple[int, ...] | None:
    """«2.37» → (2, 37); не номер → None."""
    text = value.strip().rstrip(".")
    if not re.fullmatch(r"\d+(\.\d+)*", text):
        return None
    return tuple(int(p) for p in text.split("."))


def _follows(prev: tuple[int, ...], cur: tuple[int, ...]) -> bool:
    """`cur` продолжает нумерацию после `prev`: сосед (2.37→2.38), первый
    вложенный (2→2.1) или следующий номер выше уровнем (2.45→3)."""
    if cur == prev[:-1] + (prev[-1] + 1,) or cur == prev + (1,):
        return True
    return any(cur == prev[: k - 1] + (prev[k - 1] + 1,) for k in range(1, len(prev)))


def _row_sequence(rows: list[list[str]], num_col: int, name_col: int) -> list[tuple[int, ...] | None]:
    """Номер каждой строки: из колонки номера, иначе из начала наименования."""
    result = []
    for row in rows:
        parts = _number_parts(row[num_col]) if num_col < len(row) else None
        if parts is None and name_col < len(row):
            split = _split_name_number(row[name_col])
            parts = _number_parts(split[0]) if split else None
        result.append(parts)
    return result


def _fits_sequence(seq: list[tuple[int, ...] | None], index: int) -> bool:
    """Номер строки `index` вписывается в нумерацию соседей (ближайших сверху и снизу)."""
    cur = seq[index]
    if cur is None:
        return False
    prev = next((seq[j] for j in range(index - 1, -1, -1) if seq[j] is not None), None)
    nxt = next((seq[j] for j in range(index + 1, len(seq)) if seq[j] is not None), None)
    if prev is None and nxt is None:
        return True
    # Повтор пункта для разных участков (14.1, 14.1, 14.1) тоже вписывается.
    if cur in (prev, nxt):
        return True
    return bool((prev and _follows(prev, cur)) or (nxt and _follows(cur, nxt)))


def _is_partial_continuation(row, result, result_seq, seq, i, num_col, name_col, qty_cols) -> bool:
    """Продолжение пункта, где наименование разбито, а остальные данные (тип, объём)
    стоят во второй строке: пункт 31 «…на балюстраде эскалатора» + «в комплекте с…».

    Условия: у строки нет номера и есть наименование; у предыдущей строки есть номер и
    нет объёма, у этой объём есть; заполненные колонки не противоречат друг другу;
    следующий пронумерованный пункт продолжает нумерацию предыдущего."""
    if not qty_cols or not result or result_seq[-1] is None:
        return False
    if num_col < len(row) and row[num_col].strip():
        return False
    if name_col >= len(row) or not row[name_col].strip():
        return False
    prev_row = result[-1]
    if any(k < len(prev_row) and prev_row[k].strip() for k in qty_cols):
        return False
    if not any(k < len(row) and row[k].strip() for k in qty_cols):
        return False
    for k, cell in enumerate(row):
        if k in (num_col, name_col) or k >= len(prev_row):
            continue
        if cell.strip() and prev_row[k].strip() and cell.strip() != prev_row[k].strip():
            return False
    nxt = next((s for s in seq[i + 1 :] if s is not None), None)
    return nxt is None or _follows(result_seq[-1], nxt)


_TOTALS_PREFIXES = ("итого", "всего", "общий итог", "в том числе")


def _is_totals_text(value: str) -> bool:
    """Текст примечания начинается с подписи итога («Итого: …», «Всего …»)."""
    return value.casefold().lstrip(" .,;:-–—").startswith(_TOTALS_PREFIXES)


def _is_value_continuation(row: list[str], num_col: int, name_col: int, qty_cols: list[int]) -> bool:
    """Строка-перенос с пустым наименованием: заполнены только свободные колонки.

    В спецификациях «Поставщик» или «Примечание» бывают разбиты на две строки
    таблицы при пустом наименовании (АГПП, поз. 4.31: «ООО «Пожарная» +
    «Автоматика»»). Строка-итог («Итого: …») и строка из одних `- // -` переносом
    не считаются: их текст к пункту не дописывается.
    """
    values = [
        cell.strip()
        for index, cell in enumerate(row)
        if index not in (num_col, name_col) and index not in qty_cols and cell.strip()
    ]
    if not values or any(is_ditto(value) for value in values):
        return False
    return not any(_is_totals_text(value) for value in values)


def drop_itemless_rows(headers: list[str], rows: list[list[str]]) -> list[list[str]]:
    """Строка без наименования и без данных — не пункт, в данные не попадает.

    У такой строки пусто всё, кроме номера и примечания: это итоговая справка под
    таблицей («Итого: надземная часть … 340м», id 11122) или пустой пункт, к
    которому относится только объединённая ячейка примечания. В отчёте она давала
    бы строку с пустым наименованием и пустым `КлючСО`, а числа из примечания
    ломали бы сопоставление ВОР↔СО (`core.so_allocation`: слова с цифрами из
    примечания обязаны быть в ВОР). Строка с типом, кодом, поставщиком, единицей,
    объёмом или массой остаётся, как и полностью пустая строка (их число не
    меняется, иначе сдвинулись бы номера строк в `ИдСтроки`).
    """
    folded = [normalize_header(h).casefold() for h in headers]
    name_col = next((i for i, h in enumerate(headers) if h.casefold().startswith("наименование")), None)
    note_col = next((i for i, h in enumerate(folded) if h.startswith("примеч")), None)
    num_col = next((i for i, h in enumerate(folded) if h in _POSITION_HEADERS), None)
    if name_col is None or num_col == name_col:
        return rows
    service = {name_col, num_col, note_col}
    marked = [index for index in (num_col, note_col) if index is not None]
    kept: list[list[str]] = []
    for row in rows:
        name = row[name_col].strip() if name_col < len(row) else ""
        data = any(cell.strip() for index, cell in enumerate(row) if index not in service)
        note_or_number = any(index < len(row) and row[index].strip() for index in marked)
        if not name and not data and note_or_number:
            continue
        kept.append(row)
    return kept


def move_position_text(headers: list[str], rows: list[list[str]]) -> list[list[str]]:
    """Обозначение, стоящее в колонке номера, уходит в «Примечание» через `|`.

    В спецификациях щитов в «Поз.» пишут обозначение изделия
    («УПСД ЭЭ (ЕДЦМ)», «2ЩАВ-2»), а номер пункта — в начале наименования
    («1. Шкаф УПСД ЭЭ (ЕДЦМ) в составе:»). Пункт — цифры с точками или одна
    буква/литера («а)»), поэтому обозначение переносится в примечание
    («Надземная часть | УПСД ЭЭ (ЕДЦМ)»), а колонка номера освобождается:
    `move_name_numbers` поднимает номер из наименования, и комплект
    («… в составе:») получает номер — пункты ниже собираются под ним. Без
    переноса такие значения попадали в «Ошибки» (`number_issues`) и номер
    пункта терялся.
    """
    folded = [normalize_header(h).casefold() for h in headers]
    num_col = next((i for i, h in enumerate(folded) if h in _POSITION_HEADERS), None)
    note_col = next((i for i, h in enumerate(folded) if h.startswith("примеч")), None)
    if num_col is None or note_col is None or num_col == note_col:
        return rows
    result: list[list[str]] = []
    for row in rows:
        value = row[num_col].strip() if num_col < len(row) else ""
        plain = re.sub(r"[()]", "", value).strip()
        if not plain or _POSITION_VALUE_RE.fullmatch(plain) or note_col >= len(row):
            result.append(row)
            continue
        moved = list(row)
        note = moved[note_col].strip()
        moved[note_col] = f"{note} | {value}".strip(" |") if note else value
        moved[num_col] = ""
        result.append(moved)
    return result


def merge_wrapped_names(headers: list[str], rows: list[list[str]]) -> list[list[str]]:
    """Строка-перенос пункта (наименование, «Поставщик» и др.) склеивается с пунктом.

    Перенос — строка без номера и без объёма, где заполнено наименование (могут быть
    заполнены и свободные текстовые колонки: «Поставщик», тип, код продукции — в
    документе они тоже разбиты на две строки); перед ней стоит пункт с данными, а
    следующий пронумерованный пункт продолжает нумерацию предыдущего (2.37 → 2.38).
    Текст свободных колонок дописывается к предыдущей строке через пробел, чтобы
    `- // -` (`expand_ditto`) получил уже полное значение. Раздел с номером
    (`3. Кабели`) переносом не считается.
    Переносом считается и строка с пустым наименованием, где заполнены только
    свободные колонки («Поставщик», «Примечание»): их текст дописывается к
    предыдущему пункту (`_is_value_continuation`); строка-итог не склеивается.
    """
    folded = [normalize_header(h).casefold() for h in headers]
    num_col = next((i for i, h in enumerate(folded) if h in _POSITION_HEADERS), None)
    name_col = next((i for i, h in enumerate(headers) if h.casefold().startswith("наименование")), None)
    if num_col is None or name_col is None or num_col == name_col:
        return rows
    seq = [_number_parts(r[num_col]) if num_col < len(r) else None for r in rows]
    if sum(1 for s in seq if s) / max(1, sum(1 for r in rows if any(c.strip() for c in r))) < NUMBERED_NAMES_SHARE:
        return rows
    qty_cols = [i for i, h in enumerate(headers) if re.sub(r"[\s\-]", "", h.casefold()).startswith("кол")]
    result: list[list[str]] = []
    result_seq: list[tuple[int, ...] | None] = []
    for i, row in enumerate(rows):
        row = list(row)
        name = row[name_col].strip() if name_col < len(row) else ""
        numbered = num_col < len(row) and bool(row[num_col].strip())
        has_qty = any(cell.strip() for k, cell in enumerate(row) if k in qty_cols)
        wrapped = bool(name) and not numbered and not has_qty
        # Перенос может стоять и в свободной колонке при пустом наименовании.
        fragment = (not numbered and not name and not has_qty
                    and _is_value_continuation(row, num_col, name_col, qty_cols))
        if (wrapped or fragment) and result and result_seq[-1] is not None:
            prev_row = result[-1]
            has_data = any(c.strip() for k, c in enumerate(prev_row) if k not in (num_col, name_col))
            nxt = next((s for s in seq[i + 1 :] if s is not None), None)
            if has_data and nxt is not None and _follows(result_seq[-1], nxt):
                if name:
                    prev_row[name_col] = (prev_row[name_col].rstrip() + " " + name).strip()
                for k, cell in enumerate(row):
                    if k in (num_col, name_col) or k >= len(prev_row) or not cell.strip():
                        continue
                    if prev_row[k].strip():
                        prev_row[k] = (prev_row[k].rstrip() + " " + cell.strip()).strip()
                    else:
                        prev_row[k] = cell
                continue
        elif _is_partial_continuation(row, result, result_seq, seq, i, num_col, name_col, qty_cols):
            prev_row = result[-1]
            prev_row[name_col] = (prev_row[name_col].rstrip() + " " + row[name_col].strip()).strip()
            for k, cell in enumerate(row):
                if k not in (num_col, name_col) and k < len(prev_row) and not prev_row[k].strip():
                    prev_row[k] = cell
            continue
        result.append(row)
        result_seq.append(seq[i])
    return result


def move_name_numbers(headers: list[str], rows: list[list[str]]) -> tuple[list[list[str]], list[str]]:
    """Номер пункта в начале наименования переносится в колонку номера (если она пуста).

    Если в колонке номера стоит текст, а в наименовании номер, переносить некуда:
    значение остаётся, а текст попадает в список подозрительных."""
    folded = [normalize_header(h).casefold() for h in headers]
    num_col = next((i for i, h in enumerate(folded) if h in _POSITION_HEADERS), None)
    name_col = next((i for i, h in enumerate(headers) if h.casefold().startswith("наименование")), None)
    if num_col is None or name_col is None or num_col == name_col:
        return rows, []
    if not _names_are_numbered(rows, name_col):
        return rows, []
    issues: list[str] = []
    result = []
    seq = _row_sequence(rows, num_col, name_col)
    for index, row in enumerate(rows):
        row = list(row)
        split = _split_name_number(row[name_col]) if name_col < len(row) else None
        # Номер, не вписывающийся в нумерацию соседей (`100 шт`), остаётся в наименовании.
        if split is not None and not _fits_sequence(seq, index):
            split = None
        if split is not None and num_col < len(row):
            current = row[num_col].strip()
            if not current:
                row[num_col], row[name_col] = split
            elif not re.fullmatch(r"[\d.]+", current) and current not in issues:
                issues.append(current)
        result.append(row)
    return result, issues


def fill_repeated_numbers(headers: list[str], rows: list[list[str]]) -> list[list[str]]:
    """Пустой номер + номер в начале наименования, равный номеру ближайшей строки
    сверху или снизу с номером в колонке: номер переносится в колонку (повтор пункта
    для разных участков, `14.1 Кабель…` рядом с `NПП` = `14.1`). Порог долей не нужен."""
    folded = [normalize_header(h).casefold() for h in headers]
    num_col = next((i for i, h in enumerate(folded) if h in _POSITION_HEADERS), None)
    name_col = next((i for i, h in enumerate(headers) if h.casefold().startswith("наименование")), None)
    if num_col is None or name_col is None or num_col == name_col:
        return rows
    col_seq = [_number_parts(r[num_col]) if num_col < len(r) else None for r in rows]
    result = []
    for index, row in enumerate(rows):
        row = list(row)
        if num_col < len(row) and name_col < len(row) and not row[num_col].strip():
            split = _split_name_number(row[name_col])
            parts = _number_parts(split[0]) if split else None
            if parts is not None:
                prev = next((col_seq[j] for j in range(index - 1, -1, -1) if col_seq[j] is not None), None)
                nxt = next((col_seq[j] for j in range(index + 1, len(rows)) if col_seq[j] is not None), None)
                if parts in (prev, nxt):
                    row[num_col], row[name_col] = split
        result.append(row)
    return result


def expand_ditto(headers: list[str], rows: list[list[str]]) -> list[list[str]]:
    """`- // -` заменяется ближайшим выше непустым значением той же колонки (если в
    предыдущей строке пусто — берётся первое непустое выше; цепочка разворачивается
    по порядку). Пустые строки и строки-разделы пропускаются. Если выше значения нет,
    обозначение остаётся как есть. Колонка номера не трогается."""
    folded = [normalize_header(h).casefold() for h in headers]
    num_col = next((i for i, h in enumerate(folded) if h in _POSITION_HEADERS), None)
    name_col = next((i for i, h in enumerate(headers) if h.casefold().startswith("наименование")), None)
    result: list[list[str]] = []
    last: dict[int, str] = {}  # колонка → последнее непустое значение выше
    for row in rows:
        row = list(row)
        has_data = any(c.strip() for k, c in enumerate(row) if k not in (num_col, name_col))
        if not has_data or _is_section_row([c.strip() for c in row]):
            result.append(row)
            continue
        for k, cell in enumerate(row):
            if k == num_col:
                continue
            if is_ditto(cell):
                if k in last:
                    row[k] = last[k]
            elif cell.strip():
                last[k] = cell
        result.append(row)
    return result


def parse_table(table: list[list[str]], like: "ParsedTable | None" = None,
                cell_lines: list[list[list[str]]] | None = None) -> ParsedTable:
    """См. `_parse_table`; дополнительно заполняет `number_issues`.

    `cell_lines` — те же строки ячеек по абзацам (`extract_tables_with_lines`):
    по ним строки с несколькими позициями кабеля раскладываются на позиции.
    """
    parsed = _parse_table(table, like, cell_lines)
    conflicts: list[str] = []
    if not parsed.hierarchical:
        parsed.rows = fill_repeated_numbers(parsed.headers, parsed.rows)
        parsed.rows = move_position_text(parsed.headers, parsed.rows)
        parsed.rows, conflicts = move_name_numbers(parsed.headers, parsed.rows)
        # Строки без пункта отбрасываются, когда номер уже вынут из наименования:
        # у пустых пунктов «2.»/«4.» номер стоит в начале наименования.
        parsed.rows = drop_itemless_rows(parsed.headers, parsed.rows)
        parsed.rows = merge_wrapped_names(parsed.headers, parsed.rows)
    parsed.rows = expand_ditto(parsed.headers, parsed.rows)
    found = suspect_row_numbers(parsed.headers, parsed.rows)
    parsed.number_issues = found + [c for c in conflicts if c not in found]
    return parsed


def _expand_positions(headers: list[str], table: list[list[str]],
                      cell_lines: list[list[list[str]]], data_start: int,
                      like: "ParsedTable | None") -> tuple[list[list[str]], list[str]]:
    """Строки с несколькими позициями кабеля — по позициям (`cable_positions`).

    Роли колонок берутся из собственной шапки, у таблицы-продолжения — из шапки
    первой таблицы документа (`like.all_headers`). Если шапки нет ни там, ни
    там, таблица возвращается как есть.
    """
    from core.parsers import cable_positions

    role_headers = list(headers)
    if any(index is None for index in cable_positions.cable_roles(headers).values()):
        if like is None or not like.all_headers:
            return table, []
        role_headers = list(like.all_headers)
    return cable_positions.expand_positions(table, cell_lines, role_headers, data_start)


def _journal_rows_like(width: int, like: "ParsedTable | None") -> bool:
    """Таблица после журнала похожа на его продолжение: ширины сопоставимы.

    Узкая таблица (примечания в 2–3 колонки) продолжением журнала не считается:
    иначе её текст встал бы под заголовки журнала и попал в книгу КЖ.
    """
    return bool(like is not None and like.hierarchical and like.all_headers
                and width >= 3 and width * 2 >= len(like.all_headers))


def _parse_table(table: list[list[str]], like: "ParsedTable | None" = None,
                 cell_lines: list[list[list[str]]] | None = None) -> ParsedTable:
    """Шапка, профиль и строки данных без лишних колонок.

    `like` — первая таблица документа с шапкой. Продолжение без шапки той же
    ширины получает её шапку и те же колонки, а не режет колонки по своим данным;
    у иерархической таблицы (журнал) продолжение получает и её набор колонок
    (`keep`), поэтому «Проложен» и прочие отброшенные колонки не сдвигают данные.

    `cell_lines` — разбивка ячеек на абзацы для строк с несколькими позициями
    кабеля: она делается до всех правок строк, чтобы длина не осталась склеенной.

    Плоские таблицы (ВОР) возвращаются как есть: `generic`, строки от
    `data_start`. Для иерархических шапок выбрасываются пустые колонки-артефакты
    и блок «Проложен» (всегда), пустые строки данных удаляются.
    """
    scan: HeaderScan = scan_headers(table)
    headers = [join_levels(scan, index) for index in range(scan.width)]
    profile = detect_header_profile(headers, scan.hierarchical)
    data_start = scan.data_start
    # Продолжение журнала без шапки. Шапка журнала многоуровневая (объединённые
    # ячейки над колонками), а строки продолжения начинаются с обозначения кабеля
    # (`3061/5`), а не с номера пункта, поэтому `scan_headers` принимал их за
    # заголовки. Таблица без объединений после журнала — это данные.
    if (not scan.hierarchical and data_start
            and _journal_rows_like(scan.width, like)):
        headers = [""] * scan.width
        profile = like.profile
        data_start = 0
    notes: list[str] = []
    if cell_lines is not None and len(cell_lines) == len(table):
        table, notes = _expand_positions(headers, table, cell_lines, data_start, like)
    data = table[data_start:]
    if not scan.hierarchical:
        stage_codes: dict[str, str] = {}
        for index, header in enumerate(headers):
            headers[index], stage, code = split_stage_header(header)
            if stage and code:
                stage_codes[stage] = code
        # Колонка без названия отбрасывается, если она пуста или лишь повторяет
        # соседнюю слева (растянутая ячейка в строке данных).
        width = scan.width
        data = [list(row) + [""] * (width - len(row)) for row in data]
        like_width = len(like.all_headers) if like is not None else 0
        # Часть строк продолжения может содержать лишние пустые ячейки справа
        # (в .doc строка из 10 ячеек среди строк из 9): ширина таблицы больше
        # шапки, но лишние колонки пусты — это то же продолжение.
        extra_empty = width > like_width and all(
            not (row[index] or "").strip()
            for row in data
            for index in range(like_width, width)
        )
        # Журнал разрывается страницей: у продолжения может не быть хвостовых
        # колонок, если в последних строках они пусты (docx не отдаёт пустые
        # ячейки). Строки дополняются пустыми до ширины первой таблицы — иначе
        # данные встали бы под чужие заголовки.
        short_journal = _journal_rows_like(width, like) and width < like_width
        if (
            like is not None
            and not any(h.strip() for h in headers)
            and like.all_headers
            and (width == like_width or extra_empty or short_journal)
        ):
            data = [list(row) + [""] * (like_width - len(row)) for row in data]
            data = [row[:like_width] for row in data]
            keep = list(like.keep)
            kept_headers = [like.all_headers[index] for index in keep]
            rows_of = [[row[index] for index in keep] for row in data]
            # Номера строк правит только плоская таблица — у журнала их не трогают,
            # и продолжение должно совпадать с первой таблицей.
            if not like.hierarchical:
                rows_of = clean_row_numbers(kept_headers, rows_of)
            return ParsedTable(
                kept_headers,
                rows_of,
                like.profile,
                # Продолжение обрабатывается так же, как первая таблица: у журнала
                # плоские правила (`drop_itemless_rows`, `merge_wrapped_names`) не
                # применяются, иначе строки продолжения терялись бы или склеивались.
                bool(like.hierarchical),
                [],
                # Шифры стадий из шапки относятся ко всему документу: продолжение
                # без шапки их наследует (`meta_json.stage_codes`, листы РД).
                stage_codes=dict(like.stage_codes or {}),
                all_headers=list(like.all_headers),
                keep=keep,
                position_splits=notes,
            )
        empty = [
            index
            for index in range(width)
            if not headers[index].strip()
            and all(not row[index].strip() or (index > 0 and row[index] == row[index - 1]) for row in data)
        ]
        keep = [index for index in range(width) if index not in empty]
        kept_headers = [headers[index] for index in keep]
        return ParsedTable(
            kept_headers,
            clean_row_numbers(kept_headers, [[row[index] for index in keep] for row in data]),
            profile,
            False,
            [("(без названия)", "лишняя пустая колонка") for _ in empty],
            stage_codes=stage_codes,
            all_headers=list(headers),
            keep=keep,
            position_splits=notes,
        )

    width = scan.width
    data = [list(row) + [""] * (width - len(row)) for row in data if any(row)]
    values = [row for row in data if not _is_section_row(row)]

    def is_empty(index: int) -> bool:
        return not any(row[index] for row in values)

    drop: dict[int, str] = {}
    # Блок «Проложен» не выгружается никогда, даже если заполнен (решение
    # пользователя). Признак — уровень «Проложен» в шапке, а не профиль: журналы
    # с переносом в первом столбце получают профиль `unknown`.
    for index in _fact_columns(headers):
        drop[index] = "заготовка по факту, не используется"
    for index in range(width):
        if index in drop:
            continue
        if scan.is_orphan(index) and is_empty(index):
            drop[index] = "лишняя пустая колонка"
        elif is_empty(index) and _is_group_only(headers, index):
            # «Кабель, провод» без подколонки: имя группы, под которой стоят другие
            # столбцы; пустая такая колонка — артефакт склейки шапки.
            drop[index] = "пустая колонка-группа"

    keep = [index for index in range(width) if index not in drop]
    return ParsedTable(
        [headers[index] for index in keep],
        [[row[index] for index in keep] for row in data],
        profile,
        True,
        [(headers[index] or "(без названия)", reason) for index, reason in sorted(drop.items())],
        # Шапка и набор оставленных колонок — для продолжений таблицы без шапки
        # (журнал, разорванный разрывом страницы): у иерархической таблицы
        # продолжение тоже должно получить её колонки, а не резать свои.
        all_headers=list(headers),
        keep=keep,
        position_splits=notes,
    )
