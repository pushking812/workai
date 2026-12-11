"""Таблица `ФайлBinary` СО (21 колонка) — эталон `PQ/СО/шаблон СО.xlsx`.

Перенесено: идентификация строки, роли документа, `NПП` без завершающей точки
(`СО_База.pq:26–28`), `Комплект`, `Раздел`, `РазделНПП`, `Проверка`
(`СО/ФайлBinary.pq:18–169`), сворачивание повторов `NПП` (`Свернуть`/`Свёрнутые`,
174–228), `КлючСО` (`ФайлBinary.pq:230–254`) и `ВЧисло` (238–244):
`КолВо` отдаётся числом, нечисловое значение — пусто.
"""

from __future__ import annotations

import itertools
import math
import re
from typing import Any

from core.pq_model import common

COLUMNS = (
    "ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица", "Строка",
    "Раздел", "РазделНПП", "Комплект", "NПП", "НаименованиеИТехХар", "ТипМаркаОбозначение",
    "КодПродукции", "Поставщик", "ЕдИзм", "КолВо", "Масса1ЕдКг", "Примечание", "Проверка",
    "КлючСО",
)

# Роли, которые берутся из канонической строки документа: имя в книге -> каноническое имя.
ROLES = {
    "NПП": "NПП",
    "НаименованиеИТехХар": "НаименованиеИТехХар",
    "ТипМаркаОбозначение": "ТипМаркаОбозначение",
    "КодПродукции": "КодПродукции",
    "Поставщик": "Поставщик",
    "ЕдИзм": "ЕдИзм",
    "КолВо": "КолВо",
    "Масса1ЕдКг": "Масса1ЕдКг",
    "Примечание": "Примечание",
}

# Служебные колонки разметки комплектов и разделов (`СлужебныеКолонкиРаздела`):
# их значения не считаются данными строки. Остальные колонки таблицы — «прочие».
SERVICE = frozenset({
    "ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица",
    "NПП", "НаименованиеИТехХар",
})

# Пометки строки в `Проверка` — сообщения шага `ОбработатьТаблицу` (`ФайлBinary.pq:138–151`).
MARK_COMPLETE_BY_UNIT = "комплект без «в составе:» (определён по ЕдИзм «компл» и подчинённым {number}.1)"
MARK_COMPLETE_BY_WORD = "комплект без «в составе:» (определён по слову «Комплекс/Комплект» и подчинённым {number}.1)"
MARK_SECTION_WITH_QUANTITY = "возможный раздел: заголовок без номера, но с объёмом (ЕдИзм и КолВо); проверьте файл"
MARK_SECTION_SUBORDINATES = "возможный раздел: есть подчинённые {number}.k без {number}.1"

# Предлоги и союзы для склейки соседних безномерных заголовков (`Предлоги`).
PREPOSITIONS = frozenset({
    "в", "во", "на", "и", "для", "с", "со", "по", "к", "от", "из", "при", "до",
    "над", "под", "о", "об", "за", "у", "или",
})

# Сворачивание повторов `NПП` (`СлужебныеПоля` и `РазделНПП` шага `Свёрнутые`):
# эти колонки в ключ группы не входят. `КлючСО` в PQ добавляется после сворачивания,
# её значение и так определяется остальными ключами.
FOLD_IGNORED = frozenset({
    "ИдСтроки", "КолВо", "Примечание", "Масса1ЕдКг", "Строка", "РазделНПП", "КлючСО",
})

# Колонки, без которых шаг `Свёрнутые` не выполняется (`Table.HasColumns` в запросе).
FOLD_REQUIRED = frozenset({"ИдСтроки", "NПП", "КолВо", "Примечание"})

# Метки в примечании (`метки` запроса): наземная/подземная часть, зона, этаж, секция.
NOTE_MARKERS = ("наземн", "подземн", "зона", "зоне", "этаж", "секци", "часть")

# Знаков после запятой в сумме — формат `Number.ToText(сумма, "0.###############", "en-US")`.
FOLD_DECIMALS = 15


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
            number = _number(row)
            item: list[Any] = [row.get(name) if name in common.IDENTITY else "" for name in COLUMNS]
            for name, canonical in ROLES.items():
                item[COLUMNS.index(name)] = common.role_value(row, canonical)
            if mark.get("Наименование"):
                item[COLUMNS.index("НаименованиеИТехХар")] = mark["Наименование"]
            item[COLUMNS.index("NПП")] = number
            item[COLUMNS.index("КлючСО")] = key_so(row, number)
            item[COLUMNS.index("Комплект")] = mark["Комплект"]
            item[COLUMNS.index("Раздел")] = mark["Раздел"]
            item[COLUMNS.index("РазделНПП")] = mark["РазделНПП"]
            item[COLUMNS.index("Проверка")] = mark["Проверка"]
            table.append(item)
    return list(COLUMNS), to_number(list(COLUMNS), fold_repeats(list(COLUMNS), table))


def fold_repeats(header: list[str], table: list[list[Any]]) -> list[list[Any]]:
    """Сворачивание повторов `NПП` — шаги `Свёрнутые` и `Свернуть` (`ФайлBinary.pq:174–228`).

    В одном файле номер пункта может встречаться несколько раз с разными объёмами
    и примечаниями. Строки с совпадающими остальными полями (кроме `ИдСтроки`,
    `КолВо`, `Примечание`, `Масса1ЕдКг`, `Строка` и `РазделНПП`) собираются в одну
    на месте первой: объёмы складываются, примечания объединяются через `; `,
    `Строка` — минимальная, `Масса1ЕдКг` очищается, а масса и объём каждой строки
    дописываются в её примечание (`"примечание: масса: объём ед"`). Не сворачиваются
    строки без `NПП` и группы, где объём не число; строки с разной меткой в примечании
    (наземная/подземная часть, зона, этаж, секция) остаются отдельно.

    Группы идут в порядке первого появления и даже без склейки собирают строки
    с равным ключом в одно место — как `Table.Group` + `Table.Combine` в PQ.
    """
    if not table or not FOLD_REQUIRED <= set(header):
        return table
    note = header.index("Примечание")
    keys = [index for index, name in enumerate(header) if name not in FOLD_IGNORED]
    groups: dict[tuple, list[list[Any]]] = {}
    for row in table:
        key = tuple(row[index] for index in keys) + (_note_mark(_text(row, note)),)
        groups.setdefault(key, []).append(row)
    folded: list[list[Any]] = []
    for rows in groups.values():
        folded.extend(_fold_group(header, rows, header.index("NПП")))
    return folded


def to_number(header: list[str], table: list[list[Any]]) -> list[list[Any]]:
    """`КолВо` числом — шаг `ВЧисло` (`ФайлBinary.pq:238–244`).

    В PQ объём после сворачивания повторов переводится в число: пустое значение
    остаётся пустым, пробелы и неразрывный пробел (`#(00A0)`) убираются, запятая
    считается десятичной, а нечисловое значение (`-`, «не число») становится
    пустым, чтобы в книге колонка была типа «число». Ячейка уже числового типа
    приводится к целому, если дробной части нет (как в ВОР).
    """
    if not table or "КолВо" not in header:
        return table
    index = header.index("КолВо")
    converted: list[list[Any]] = []
    for row in table:
        item = list(row)
        item[index] = _quantity_number(row[index])
        converted.append(item)
    return converted


def _fold_group(header: list[str], rows: list[list[Any]], number: int) -> list[list[Any]]:
    """`Свернуть`: одна строка вместо группы или группа без изменений."""
    quantity = header.index("КолВо")
    if not _can_fold(rows, number, quantity):
        return rows
    texts = [_text(row, quantity) for row in rows]
    numbers = [_fold_number(text) for text in texts]
    result = list(rows[0])
    result[quantity] = _sum_text([value for value in numbers if value is not None], texts)
    result[header.index("Примечание")] = "; ".join(
        _note_parts(row, header, _text_field(rows[0], header, "ЕдИзм")) for row in rows)
    if "Строка" in header:
        line = header.index("Строка")
        result[line] = min(row[line] for row in rows)
    if "Масса1ЕдКг" in header:
        result[header.index("Масса1ЕдКг")] = ""
    return [result]


def _can_fold(rows: list[list[Any]], number: int, quantity: int) -> bool:
    """`можно`: в группе больше одной строки, `NПП` заполнен, все объёмы — числа."""
    return (len(rows) > 1 and bool(_text(rows[0], number))
            and all(_fold_number(_text(row, quantity)) is not None for row in rows))


def _note_parts(row: list[Any], header: list[str], unit: str) -> str:
    """`заметки`: примечание, масса 1 ед. и объём с единицей через `": "`."""
    volume = _text_field(row, header, "КолВо")
    parts = (_text_field(row, header, "Примечание"), _text_field(row, header, "Масса1ЕдКг"),
             volume + " " + unit if volume and unit else volume)
    return ": ".join(part for part in parts if part)


def _note_mark(note: str) -> str:
    """`меткаПрим`: примечание целиком, если в нём есть метка части, зоны, этажа или секции."""
    text = note.strip().lower()
    return text if text and any(marker in text for marker in NOTE_MARKERS) else ""


def _fold_number(text: str) -> float | None:
    """Объём строки числом: пробелы убираются, запятая — десятичная (`числа` в PQ)."""
    if not text:
        return None
    try:
        value = float(text.replace(" ", "").replace(",", "."))
    except ValueError:
        return None
    return value if math.isfinite(value) else None


def _quantity_number(value: Any) -> Any:
    """Объём числом для `ВЧисло`: пусто и нечисло — `None`, целое — `int`."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return _finite(value)
    text = str(value).strip()
    if not text:
        return None
    if "_" in text:  # float("1_0") в Python — число, Number.FromText в PQ — нет
        return None
    try:
        number = float(text.replace(" ", "").replace("\xa0", "").replace(",", "."))
    except ValueError:
        return None
    return _finite(number)


def _finite(number: float) -> int | None:
    """Проверка «это число» после разбора: `inf`/`nan` числом не считаются."""
    if not math.isfinite(number):
        return None
    return int(number) if float(number).is_integer() else number


def _sum_text(numbers: list[float], texts: list[str]) -> str:
    """Сумма объёмов текстом: до 15 знаков, запятая — если она была в исходных значениях."""
    text = f"{sum(numbers):.{FOLD_DECIMALS}f}".rstrip("0").rstrip(".")
    return text.replace(".", ",") if any("," in item for item in texts) else text


def _text(row: list[Any], index: int) -> str:
    """Значение ячейки текстом без крайних пробелов (`пусто` и `Text.Trim` в PQ)."""
    return common.text(row[index]) if index < len(row) else ""


def _text_field(row: list[Any], header: list[str], name: str) -> str:
    """Значение колонки `name` — пустая строка, если колонки в шапке нет."""
    return _text(row, header.index(name)) if name in header else ""


def key_so(row: dict[str, Any], number: str | None = None) -> str:
    """`КлючСО` — «ШифрПроекта|НомИзмПроекта|ДатаИзм (гггг-мм-дд)|NПП» (`ФайлBinary.pq:230–254`).

    Тот же вид ключа строит запрос `ВОР_СвязьСО` в шаблоне ВОР. Пустые части
    (нет шифра, номера изм., даты или `NПП`) дают пустые отрезки ключа.
    """
    return "|".join((
        _project(row),
        _revision(row),
        common.excel_date(row.get("ДатаИзм")),
        _number(row) if number is None else number,
    ))


def _project(row: dict[str, Any]) -> str:
    """`ШифрПроекта` строки текстом — как в PQ, без обрезки пробелов."""
    value = row.get("ШифрПроекта")
    return "" if value is None else str(value)


def _revision(row: dict[str, Any]) -> str:
    """`НомИзмПроекта` текстом без хвоста «.0» (`Text.From` в PQ): 1 → «1», None → «»."""
    value = row.get("НомИзмПроекта")
    if value is None or value == "":
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _groups(rows: list[dict[str, Any]]) -> list[list[dict[str, Any]]]:
    """Строки по файлам и таблицам: разметка не перетекает между ними."""
    key = lambda row: (row.get("ИмяФайла") or "", int(row.get("Таблица") or 0))  # noqa: E731
    return [list(group) for _, group in itertools.groupby(rows, key=key)]


def mark_sections(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Разметка комплектов и разделов — шаг `ОбработатьТаблицу` (`ФайлBinary.pq:18–169`).

    `Комплект` — `NПП` ближайшего объемлющего комплекта (3.1.1 → 3.1, у комплекта
    верхнего уровня — свой номер). `Раздел` — путь заголовков через ` | `, номер
    уровня пишется отдельно в `РазделНПП`. Строки-заголовки, пустые строки и
    склеенные заголовки помечаются `Удалить`, спорные строки получают пометку
    в `Проверка` (решает пользователь).

    Строка-продолжение наименования (`_continuations`) в разметку не идёт:
    она удаляется, а её текст дописывается к наименованию пункта над ней
    (ключ `Наименование` в разметке пункта).
    """
    infos = _infos(rows)
    owners = _continuations(infos)
    kept = [index for index, owner in enumerate(owners) if owner is None]
    kept_infos = [infos[index] for index in kept]
    kept_marks = _sections(kept_infos, _sets(kept_infos))
    marks: list[dict[str, Any]] = [{} for _ in infos]
    for index, mark in zip(kept, kept_marks):
        marks[index] = mark
    for index, owner in enumerate(owners):
        if owner is None:
            continue
        target = marks[owner]
        marks[index] = _deleted(target["Комплект"])
        target["Наименование"] = ((target.get("Наименование") or infos[owner]["наим"])
                                  + " " + infos[index]["наим"]).strip()
    return marks


# Параметр в начале строки: «Q=36 м3/час», «H=8,5 МПа», «P ≤ 37 кВт».
PARAMETER = re.compile(r"^[A-Za-zА-Яа-яЁё]{1,3}\s*[=≤≥<>]")


def _continuations(infos: list[dict[str, Any]]) -> list[int | None]:
    """Строки-продолжения наименования: индекс пункта, к которому они относятся, иначе `None`.

    В спецификациях (АПТ) длинное наименование разбито на несколько строк таблицы
    без номера и данных: «Задвижка … фланцевая,» + «с невыдвижным штоком…»,
    «Агрегат насосный AFSP-6-1» + «Q=36 м3/час…» + «насосным агрегатом…». Разбор
    документа их не склеил (`merge_wrapped_names` пропускает таблицу, где
    пронумерованных строк меньше порога), и PQ принимает их за заголовки разделов.

    Продолжение — строка «только наименование» без номера сразу под строкой с
    данными (или под другим продолжением), которая начинается со строчной буквы,
    со знака («Ø100…», «(6 рабочих…)»), с параметра («Q=…») или с кода в первом
    слове («УУ-С100/1,6В…»). Заголовок раздела («Трубопроводная арматура»,
    «Кабельная продукция» после пункта на запятую) так не начинается: на всех
    СО базы правило срабатывает только в АПТ (прав Python, `docs/pq_parity.md`).
    """
    owners: list[int | None] = [None] * len(infos)
    owner: int | None = None
    for index, info in enumerate(infos):
        plain = info["толькоНаим"] and info["безНомера"] and not info["родитель"]
        if plain and owner is not None and _continues(info["наим"]):
            owners[index] = owner
            continue
        owner = index if info["данные"] and not info["пусто"] else None
    return owners


def _continues(name: str) -> bool:
    """Начало строки выдаёт продолжение наименования, а не заголовок раздела."""
    text = (name or "").lstrip()
    first = text[:1]
    if not first:
        return False
    if first.isalpha() and first != first.upper():
        return True
    if not first.isalnum():
        return True
    if PARAMETER.match(text):
        return True
    word = text.split(" ")[0]
    return first.isalpha() and any(char.isdigit() for char in word)


def _infos(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Признаки строки (`инфо0` и `инфо` запроса) без проходов по стеку."""
    infos: list[dict[str, Any]] = []
    for row in rows:
        name = common.role_text(row, "НаименованиеИТехХар")
        number = _number(row)
        tail = _tail(number)
        data = _has_data(row)
        lower = name.lower()
        infos.append({
            "наим": name,
            "н": tail,
            "данные": data,
            "пусто": not name and not number and not data,
            "безНомера": not number,
            "толькоНаим": bool(name) and not data and (not number or bool(tail)),
            "родитель": _is_parent(name),
            "счётчик": _is_counter(name),
            "словоКомплекта": bool(tail) and bool(name) and not data
                              and lower.startswith(("комплекс", "комплект")),
            "единицаКомплект": bool(tail) and data
                               and common.role_text(row, "ЕдИзм").lower().startswith("компл"),
            "разделСОбъёмом": not number and bool(name)
                              and bool(common.role_text(row, "ЕдИзм"))
                              and bool(common.role_text(row, "КолВо"))
                              and _others_blank(row),
        })
    for index, info in enumerate(infos):
        following = infos[index + 1:]
        without_composition = ((info["словоКомплекта"] or info["единицаКомплект"])
                               and not info["родитель"]
                               and any(_subordinate(item["н"], info["н"]) for item in following))
        info["безСостава"] = without_composition
        info["родитель"] = info["родитель"] or without_composition
    return infos


def _sets(infos: list[dict[str, Any]]) -> list[str]:
    """`Комплект` строки — проход по стеку открытых комплектов (`ФайлBinary.pq:93–111`)."""
    stack: list[str] = []
    values: list[str] = []
    for index, info in enumerate(infos):
        following = next((item for item in infos[index + 1:] if not item["пусто"]), None)
        matched = stack if not info["н"] else [
            level for level in stack if info["н"].startswith(level + ".")]
        top = matched[-1] if matched else ""
        if info["пусто"]:
            stack = [] if following is None else [
                level for level in stack if following["н"].startswith(level + ".")]
            value = ""
        elif info["родитель"]:
            if info["н"]:
                stack = matched + [info["н"]]
                value = info["н"] if not top else top
            else:
                stack = []
                value = ""
        elif info["н"]:
            stack = matched
            value = top
        elif stack and (info["данные"] or info["счётчик"]):
            value = stack[-1]
        else:
            stack = []
            value = ""
        values.append(value)
    return values

def _sections(infos: list[dict[str, Any]], комплект: list[str]) -> list[dict[str, Any]]:
    """Разделы и удаление строк — проход по стеку уровней (`ФайлBinary.pq:130–169`).

    Строка «только наименование» становится уровнем `Раздел`, если ниже есть
    данные (`без номера`) или подчинённый `N.1` (`с номером`). Соседние
    безномерные заголовки склеиваются, если второй начинается со строчной буквы,
    а первый оканчивается на запятую или предлог. Заголовок с номером `N`, у
    которого есть `N.k` без `N.1`, остаётся строкой данных с пометкой.

    Серия заголовков подряд (между ними нет строк данных) вкладывается:
    безномерный заголовок серии становится подуровнем предыдущего
    («Оборудование» → «Шкаф» даёт «Оборудование | Шкаф»). Безномерный заголовок
    после строк данных, как в PQ, начинает путь заново: по таблице не видно,
    подраздел это или новый раздел верхнего уровня (прав Python, вариант A —
    `docs/pq_parity.md`; PQ серию сводит к последнему заголовку).

    `РазделНПП` выровнен с `Раздел`: номер на каждый уровень, у уровня без
    номера — «-» («Рабочее место РДС | АРМ РДС» → «- | 1»); нет номеров ни у
    одного уровня — пусто. Номер безномерного заголовка берётся из названия
    («1.Оборудование») или из строк под ним (N.1, N.2… — `_number_from_rows`);
    такой уровень получает глубину по номеру, как заголовок с номером в «Поз.»
    (прав Python, `docs/pq_parity.md`).
    """
    stack: list[dict[str, Any]] = []
    last = -5
    in_run = False  # после последнего открытого уровня не было строк данных
    marks: list[dict[str, Any]] = []
    for index, info in enumerate(infos):
        path = " | ".join(level["имя"] for level in stack)
        numbers = _section_numbers(stack)
        mark = {"Комплект": комплект[index], "Раздел": path, "РазделНПП": numbers,
                "Удалить": False, "Проверка": _check(info)}
        candidate = not комплект[index] and info["толькоНаим"] and not info["родитель"]
        if info["пусто"]:
            marks.append(_deleted(комплект[index]))
        elif not candidate:
            marks.append(mark)
            in_run = False
        elif not _allowed(infos, index):
            if _softly(infos, index):
                mark["Проверка"] = MARK_SECTION_SUBORDINATES.format(number=info["н"])
            marks.append(mark)
            in_run = False
        elif (stack and last == index - 1 and not info["н"]
              and _joins(stack[-1]["имя"], info["наим"])):
            glued = dict(stack[-1], имя=stack[-1]["имя"] + " " + info["наим"])
            if not glued["н"]:
                # Номер склеенного заголовка — по строкам под второй его частью.
                inferred = _number_from_rows(infos, index, stack[:-1])
                if inferred:
                    glued.update(н=inferred, гл=len(inferred.split(".")))
            stack = stack[:-1] + [glued]
            last = index
            marks.append(_deleted(комплект[index]))
        else:
            number, name = info["н"], info["наим"]
            if not number:
                # Номер раздела набран в названии («1.Оборудование», «1.1 Шкафы»):
                # уровень ведёт себя как номерной из «Поз.», номер уходит в
                # «РазделНПП», «Раздел» остаётся без номера (прав Python, см.
                # docs/pq_parity.md; PQ такие уровни оставляет без номера).
                number, name = _split_section_number(name)
            if number:
                depth = len(number.split("."))
                kept = [level for level in stack if level["гл"] < depth]
            elif in_run and stack and not _lowercase(stack[-1]["имя"]):
                # Безномерный заголовок серии — подуровень предыдущего. Под номерным
                # родителем он глубже его, поэтому следующий номерной того же или
                # верхнего уровня («1.1», «2») его закроет; под безномерным — на той
                # же глубине, и номерной ниже вложится во всю серию.
                parent = stack[-1]
                depth = parent["гл"] + (1 if parent["н"] else 0)
                kept = stack
            else:
                depth, kept = 0, []
            if not number:
                # Номер виден по строкам под заголовком (N.1, N.2…): он уходит в
                # «РазделНПП», а глубина уровня — по номеру, чтобы следующий
                # номерной заголовок («2», «1.1») закрыл его как обычный номерной.
                # Какие уровни остаются выше — решает вариант A (серия или путь
                # заново): номер выведен, а не набран (прав Python, pq_parity).
                number = _number_from_rows(infos, index, kept)
                if number:
                    depth = len(number.split("."))
            stack = kept + [{"гл": depth, "н": number, "имя": name}]
            last = index
            in_run = True
            marks.append(_deleted(комплект[index]))
    return marks


# Номер в начале названия раздела: «1.Оборудование» -> «1», «2.1. ОКЛ» -> «2.1».
# После номера обязателен разделитель (точка или пробел), поэтому «1.5м кабель»
# номером раздела не считается.
SECTION_NUMBER = re.compile(r"^\s*(\d+(?:\.\d+)*)(?:\.\s*(?!\d)|\s+)")


def _split_section_number(name: str) -> tuple[str, str]:
    """Номер из начала названия раздела и название без него.

    Нужен, когда номер раздела набран в наименовании, а «Поз.» пустая: в PQ такой
    уровень остаётся без номера (`путьНпп` берёт только NПП), здесь номер попадает
    в `РазделНПП` — решение пользователя, расхождение с эталоном записано в
    `docs/pq_parity.md`. Если после номера ничего не осталось, название не меняем.
    """
    match = SECTION_NUMBER.match(name or "")
    if not match:
        return "", name
    rest = (name or "")[match.end():].strip()
    if not rest:
        return "", name
    return match.group(1), rest


def _section_numbers(stack: list[dict[str, Any]]) -> str:
    """`РазделНПП`: номер каждого уровня через « | », «-» у уровня без номера.

    Нет номеров ни у одного уровня — пусто, чтобы столбец не заполнялся одними «-».
    """
    if not any(level["н"] for level in stack):
        return ""
    return " | ".join(level["н"] or "-" for level in stack)


def _number_from_rows(infos: list[dict[str, Any]], index: int,
                      kept: list[dict[str, Any]]) -> str:
    """Номер безномерного заголовка по строкам под ним: «Оборудование» + 1.1, 1.2 → «1».

    Строго: первая непустая строка ниже — `N.1`, и подряд идут не меньше двух
    строк `N.k` (одиночная 1.1 в ГИВ и 11.12… в середине АХС 2 номера не дают).
    Номер должен продолжать ближайший номерной уровень выше («1» → «1.2»),
    иначе (тот же «1» или чужой «2») его не берём.
    """
    following = [item for item in infos[index + 1:] if not item["пусто"]]
    first = following[0]["н"] if following else ""
    if not first.endswith(".1") or len(first) < 3:
        return ""
    number = first[:-2]
    count = 0
    for item in following:
        if not item["н"].startswith(number + "."):
            break
        count += 1
    if count < 2:
        return ""
    parent = next((level["н"] for level in reversed(kept) if level["н"]), "")
    if parent and not number.startswith(parent + "."):
        return ""
    return number


def _deleted(комплект: str) -> dict[str, Any]:
    """Строка, которую PQ убирает из данных (заголовок, пустая, склеенная)."""
    return {"Комплект": комплект, "Раздел": "", "РазделНПП": "", "Удалить": True, "Проверка": ""}


def _check(info: dict[str, Any]) -> str:
    """Пометки строки данных в `Проверка` (`данныеСтроки`, `ФайлBinary.pq:138–142`)."""
    if info["безСостава"] and info["единицаКомплект"]:
        return MARK_COMPLETE_BY_UNIT.format(number=info["н"])
    if info["безСостава"]:
        return MARK_COMPLETE_BY_WORD.format(number=info["н"])
    if info["разделСОбъёмом"]:
        return MARK_SECTION_WITH_QUANTITY
    return ""


def _allowed(infos: list[dict[str, Any]], index: int) -> bool:
    """`допустим`: у заголовка ниже есть данные (без номера) или пункт `N.1` (с номером)."""
    info = infos[index]
    following = infos[index + 1:]
    if not info["н"]:
        return any(item["данные"] for item in following)
    return any(_subordinate(item["н"], info["н"]) for item in following)


def _softly(infos: list[dict[str, Any]], index: int) -> bool:
    """`смягчённо`: у заголовка есть подчинённые `N.k`, но нет `N.1`."""
    info = infos[index]
    return bool(info["н"]) and any(
        item["н"].startswith(info["н"] + ".") for item in infos[index + 1:])


def _joins(previous: str, following: str) -> bool:
    """`склеить`: второй заголовок продолжает первый (строчная буква, запятая, предлог)."""
    first = (following + " ")[0]
    words = previous.lower().split(" ")
    return first != first.upper() or previous.endswith(",") or words[-1] in PREPOSITIONS


def _lowercase(name: str) -> bool:
    """Название начинается со строчной буквы — это продолжение наименования, а не раздел.

    Такие строки (АПТ: «со встроенным в станцию управления АВР…») ошибочно
    принимаются за заголовки; родителем серии они не становятся.
    """
    first = (name or " ").lstrip()[:1]
    return first != first.upper()


def _subordinate(number: str, parent: str) -> bool:
    """Строка `number` — подчинённый пункт `parent` (`parent.1` или `parent.1.k`)."""
    return number == parent + ".1" or number.startswith(parent + ".1.")

def _number(row: dict[str, Any]) -> str:
    """`NПП` строки без завершающей точки (`СО_База.pq:26–28`): «12.» → «12»."""
    return common.role_text(row, "NПП").rstrip(".")


def _tail(number: str) -> str:
    """`хвост`: последняя группа цифр с точками («УПСД ЭЭ (ЕДЦМ) 1.» → «1», «2.1» → «2.1»)."""
    trimmed = number.rstrip(".")
    positions = [index for index, char in enumerate(trimmed) if char not in "0123456789."]
    start = 0 if not positions else positions[-1] + 1
    return trimmed[start:].lstrip(".")


def _is_parent(name: str) -> bool:
    """`этоРодитель`: наименование оканчивается на «в составе» (допускаются «:», точка, пробел)."""
    return name.lower().rstrip(": .").endswith("в составе")


def _is_counter(name: str) -> bool:
    """`этоСчётчик`: наименование начинается со счётчика («1», «2», «3…»), а не с номера."""
    word = _before_space(name + " ").rstrip(".")
    return bool(word) and not any(char not in "0123456789" for char in word)


def _before_space(value: str) -> str:
    """`доРазд`: текст до первого пробела (пробела нет — весь текст)."""
    index = value.find(" ")
    return value if index < 0 else value[:index]


def _has_data(row: dict[str, Any]) -> bool:
    """`данные`: есть непустое значение в «прочих» колонках строки."""
    return any(common.text(value) for value in _others(row))


def _others_blank(row: dict[str, Any]) -> bool:
    """«Прочие» колонки без `ЕдИзм`/`КолВо` пусты — возможный заголовок с объёмом."""
    headers = row.get("_headers") or []
    for index, cell in enumerate(row.get("_cells") or []):
        role = headers[index] if index < len(headers) else ""
        if role in SERVICE or role in ("ЕдИзм", "КолВо"):
            continue
        if common.text(cell):
            return False
    return True


def _others(row: dict[str, Any]) -> list[Any]:
    """Значения «прочих» колонок строки (`колонки` запроса: все, кроме служебных)."""
    headers = row.get("_headers") or []
    values: list[Any] = []
    for index, cell in enumerate(row.get("_cells") or []):
        role = headers[index] if index < len(headers) else ""
        if role in SERVICE:
            continue
        values.append(cell)
    return values

