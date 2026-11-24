"""Связь кабельного журнала (КЖ) со спецификацией оборудования (СО): марка + сечение.

Правила (разведка на СДС: 5 из 10 групп КЖ совпали с СО точно, ещё одна — по словам):
1. Ключ - (марка, сечение) после нормализации: регистр, ё->е, кириллические двойники латиницы
   (А/A, х/x, с/c ...), `х`/`×`/`*` -> `x`, запятая -> точка, пробелы убраны.
2. Количества суммируются по ключу в обеих сторонах (КЖ - метры, СО - м или км).
3. Режим «ключ»: ключи равны. Режим «слова»: сечение равно, а значимые слова марки КЖ целиком
   входят в наименование и тип СО, кандидат единственный.
4. Допуск объёмов 0,5% (как в ВОР+СО).
Строки - словари:  КЖ {"Марка", "Сечение", "Длина"};  СО {"Наименование", "Тип", "Ед", "Кол"}.
"""
import re

TOLERANCE = 0.005

# Тип связи в таблице `links` и колонки листа `Связь_КЖ_СО` книги `КЖ+СО`.
LINK_TYPE = "КЖ-СО"
LINK_COLUMNS = ("Статус", "Режим", "МаркаКЖ", "Сечение", "КЖ_м", "СО_м", "Разница", "КлючСО")
# Статус пары, при котором замечаний нет.
LINK_OK = "совпало"
# Лист `Сводная` книги `КЖ+СО`: марка -> сечение -> метры журнала и СО.
PIVOT_HEADERS = ("Марка кабеля", "Сечение", "КЖ, м", "СО, м", "Разница, м", "Пар")
PIVOT_WIDTHS = (40, 16, 14, 14, 14, 8)
# В сводной нужны и пары без марки (только в СО) — иначе их метры теряются.
EMPTY_MARK = "марка не указана"
EMPTY_SECTION = "сечение не указано"

# Кириллица, неотличимая от латиницы -> латиница (после lower()).
_LOOKALIKE = str.maketrans("авекмнорстух", "abekmhopctyx")
_SEC_RE = re.compile(r"\d+(?:[.,]\d+)?(?:\s*[xх×*]\s*\d+(?:[.,]\d+)?)+", re.IGNORECASE)
_STOP = {"cat", "cat.", "кат", "кат.", "категории", "нг(а)", "нг", "кабель", "провод", "solid"}
_CABLE_WORD = re.compile(r"кабел|провод|витая|шнур", re.IGNORECASE)
_NOT_CABLE = re.compile(r"канал|лоток|короб|труб|штанг|хомут|держател", re.IGNORECASE)
_CAT_RE = re.compile(r"(?<![^\W\d_])(?:cat|кат)\.?\s*(?=\d)")  # «Cat. 5e», «кат.5E» -> «5e»
_SPLIT = re.compile(r"[\s,;()\[\]«»\"']+")


def _t(x):
    return "" if x is None else str(x)


def to_number(text):
    s = _t(text).replace("\xa0", "").replace(" ", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def normalize_section(text):
    """'4х2х0,52' -> '4x2x0.52'. Пусто, если сечения нет."""
    m = _SEC_RE.search(_t(text))
    if not m:
        return ""
    s = m.group(0).lower().replace(" ", "").replace(",", ".")
    return re.sub(r"[хx×*]", "x", s)


def normalize_mark(text):
    """Марка без сечения: нижний регистр, двойники -> латиница, без пробелов.
    Составная ячейка («... цвет красный, ... цвет синий») даёт первую марку."""
    s = _SEC_RE.sub(" ", _t(text)).lower().replace("ё", "е")
    first = [w for w in _SPLIT.split(s) if w]
    return "".join(first[:1]).translate(_LOOKALIKE) if first else ""


def mark_words(text):
    """Значимые слова марки: нижний регистр, двойники -> латиница, без служебных."""
    s = _CAT_RE.sub(" ", _SEC_RE.sub(" ", _t(text)).lower().replace("ё", "е"))
    out = []
    for w in _SPLIT.split(s):
        w = w.strip(".")
        if w and w not in _STOP and (len(w) >= 2 or any(c.isdigit() for c in w)):
            out.append(w.translate(_LOOKALIKE))
    return list(dict.fromkeys(out))


def so_meters(unit, qty):
    """Количество СО в метрах; None, если единица не длина."""
    u = _t(unit).strip(" .").lower()
    q = to_number(qty)
    if q is None:
        return None
    if u == "м":
        return q
    if u == "км":
        return q * 1000
    return None


def kzh_groups(rows):
    """КЖ -> {(марка, сечение): {"Длина", "Строк", "Слова", "Марка"}}; строки без марки пропущены."""
    out = {}
    for r in rows:
        mark = normalize_mark(r.get("Марка"))
        if not mark:
            continue
        key = (mark, normalize_section(r.get("Сечение")))
        g = out.setdefault(key, {"Длина": 0.0, "Строк": 0, "Слова": mark_words(r.get("Марка")), "Марка": _t(r.get("Марка"))})
        g["Длина"] += to_number(r.get("Длина")) or 0.0
        g["Строк"] += 1
    return out


def so_groups(rows):
    """СО -> {(марка, сечение): {"Длина", "Строк", "Слова"}}; только строки с длиной и сечением.
    Сечение берётся из типа/марки, если там нет - из наименования; марка - тип без сечения."""
    out = {}
    for r in rows:
        m = so_meters(r.get("Ед"), r.get("Кол"))
        if m is None:
            continue
        typ, name = _t(r.get("Тип")), _t(r.get("Наименование"))
        if not _CABLE_WORD.search(name + " " + typ) or _NOT_CABLE.search(name):  # трубы, каналы, штанги - не кабель
            continue
        sec = normalize_section(typ) or normalize_section(name)
        if not sec:
            continue
        mark = normalize_mark(typ)
        key = (mark, sec)
        g = out.setdefault(key, {"Длина": 0.0, "Строк": 0, "Слова": []})
        g["Длина"] += m
        g["Строк"] += 1
        g["Слова"] = list(dict.fromkeys(g["Слова"] + mark_words(typ) + mark_words(name)))
    return out


def _status(kzh, so):
    if abs(kzh - so) <= TOLERANCE * max(abs(kzh), abs(so)):
        return "совпало"
    return "КЖ больше" if kzh > so else "СО больше"


def link_by_project(kzh_rows, so_rows):
    """link() отдельно для каждого шифра проекта (поле "Шифр" в строках КЖ и СО); в записях добавлено "Шифр".
    Строки без шифра идут в группу "" и связываются между собой."""
    codes = []
    for r in list(kzh_rows) + list(so_rows):
        c = _t(r.get("Шифр"))
        if c not in codes:
            codes.append(c)
    out = []
    for c in codes:
        part = link([r for r in kzh_rows if _t(r.get("Шифр")) == c], [r for r in so_rows if _t(r.get("Шифр")) == c])
        out += [dict(x, Шифр=c) for x in part]
    return out


def link(kzh_rows, so_rows):
    """Пары КЖ-СО. Запись: {"Статус", "Режим", "МаркаКЖ", "Сечение", "КЖ_м", "СО_м", "Разница", "КлючСО"}.
    Статусы: совпало / КЖ больше / СО больше / марка отличается (сечение и объём те же) / только в КЖ / только в СО."""
    kz, so = kzh_groups(kzh_rows), so_groups(so_rows)
    used, out = set(), []

    def pair(key, skey, mode):
        used.add(skey)
        a, b = kz[key]["Длина"], so[skey]["Длина"]
        out.append({"Статус": _status(a, b), "Режим": mode, "МаркаКЖ": kz[key]["Марка"], "Сечение": key[1],
                    "КЖ_м": round(a, 3), "СО_м": round(b, 3), "Разница": round(a - b, 3), "КлючСО": "|".join(skey)})

    rest = []
    for key in kz:
        if key in so and key not in used:
            pair(key, key, "ключ")
        else:
            rest.append(key)
    rest2 = []
    for key in rest:
        w = set(kz[key]["Слова"])
        # У КЖ нет сечения (например, «Duplex SM 9/125») - ищем только по словам марки.
        cands = [s for s in so if s not in used and (s[1] == key[1] or not key[1]) and w and w <= set(so[s]["Слова"])]
        if len(cands) == 1:
            pair(key, cands[0], "слова")
        else:
            rest2.append(key)
    for key in rest2:
        # Сечение и объём совпали, марка другая (опечатка или замена): единственный кандидат - пара для проверки.
        cands = [s for s in so if s not in used and key[1] and s[1] == key[1]
                 and _status(kz[key]["Длина"], so[s]["Длина"]) == "совпало"]
        if len(cands) == 1:
            pair(key, cands[0], "сечение+объём")
            out[-1]["Статус"] = "марка отличается"
        else:
            out.append({"Статус": "только в КЖ", "Режим": "", "МаркаКЖ": kz[key]["Марка"], "Сечение": key[1],
                        "КЖ_м": round(kz[key]["Длина"], 3), "СО_м": 0.0, "Разница": round(kz[key]["Длина"], 3),
                        "КлючСО": ""})
    for skey, g in so.items():
        if skey not in used:
            out.append({"Статус": "только в СО", "Режим": "", "МаркаКЖ": "", "Сечение": skey[1], "КЖ_м": 0.0,
                        "СО_м": round(g["Длина"], 3), "Разница": round(-g["Длина"], 3), "КлючСО": "|".join(skey)})
    return out


def _cell(row, columns, name):
    """Значение колонки строки-списка по её имени (колонки нет — пусто)."""
    try:
        return row[columns.index(name)]
    except (AttributeError, ValueError):
        return ""


def from_documents(connection, kzh_ids, so_ids):
    """Пары КЖ–СО по сохранённым данным документов (`document_rows` в БД).

    КЖ берётся каноническим составом книги (`core.kzh.build`): марка, жильность и
    длина; СО — моделью `ФайлBinary` (`core.pq_model`, вид `so`), где количества уже
    сведены по повторяющимся пунктам. Дальше работает `link`: ключ — марка и
    сечение, объёмы суммируются, допуск 0,5%. Если журнала или спецификации нет
    данных, пар нет.
    """
    from core import kzh as kzh_model
    from core.pq_model import build as pq_build

    kzh_columns, kzh_rows = kzh_model.build(connection, list(kzh_ids or []))
    so_columns, so_rows = pq_build("so", connection, list(so_ids or []))
    if not kzh_rows or not so_rows:
        return []
    kzh_items = [{"Марка": _cell(row, kzh_columns, kzh_model.MARK_COLUMN),
                  "Сечение": _cell(row, kzh_columns, kzh_model.SECTION_COLUMN),
                  "Длина": _cell(row, kzh_columns, kzh_model.LENGTH_COLUMN)}
                 for row in kzh_rows]
    so_items = [{"Наименование": _cell(row, so_columns, "НаименованиеИТехХар"),
                 "Тип": _cell(row, so_columns, "ТипМаркаОбозначение"),
                 "Ед": _cell(row, so_columns, "ЕдИзм"),
                 "Кол": _cell(row, so_columns, "КолВо")}
                for row in so_rows]
    return link(kzh_items, so_items)


def summary(records):
    """Сводка связи для `links.key_data`: число пар и счётчики по статусам."""
    statuses = {}
    for record in records or []:
        name = _t(record.get("Статус"))
        statuses[name] = statuses.get(name, 0) + 1
    return {"records": len(records or []), "statuses": dict(sorted(statuses.items()))}


def pivot_groups(records):
    """Сводная книги `КЖ+СО`: марка кабеля → сечение → метры журнала и СО.

    Суммируются `КЖ_м` и `СО_м` пар (в том числе `только в КЖ` / `только в СО`),
    разница считается как КЖ минус СО, число пар тоже пишется. Пары без марки
    (только в СО) собираются в группу `EMPTY_MARK`, чтобы их метры не терялись.
    """
    groups = {}
    for record in records or []:
        mark = _t(record.get("МаркаКЖ")).strip() or EMPTY_MARK
        section = _t(record.get("Сечение")).strip() or EMPTY_SECTION
        entry = groups.setdefault(mark, {}).setdefault(section, [0.0, 0.0, 0])
        entry[0] += to_number(record.get("КЖ_м")) or 0.0
        entry[1] += to_number(record.get("СО_м")) or 0.0
        entry[2] += 1
    result = []
    for mark in sorted(groups, key=lambda name: (name == EMPTY_MARK, name.lower())):
        rows = []
        for section in sorted(groups[mark], key=lambda name: (name == EMPTY_SECTION, name.lower())):
            kzh_m, so_m, pairs = groups[mark][section]
            rows.append((section, round(kzh_m, 3), round(so_m, 3), round(kzh_m - so_m, 3), pairs))
        result.append({"Группа": mark, "Строки": rows})
    return result


def write_pivot_sheet(sheet, groups):
    """Лист `Сводная` книги `КЖ+СО`; возвращает число строк сечений (0 — пар нет).

    Марка — заголовок группы, сечения — уровень структуры 1: сводная
    сворачивается до списка марок. Метры пишутся числами, число пар — целым.
    """
    from openpyxl.styles import Font

    from core import workbook

    sheet.append(list(PIVOT_HEADERS))
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    count = 0
    for group in groups:
        sheet.append([group["Группа"], None, None, None, None, None])
        for name, kzh_m, so_m, difference, pairs in group["Строки"]:
            sheet.append([None, name, kzh_m, so_m, difference, pairs])
            number = sheet.max_row
            sheet.row_dimensions[number].outline_level = 1
            _number(sheet.cell(row=number, column=3), kzh_m)
            _number(sheet.cell(row=number, column=4), so_m)
            _number(sheet.cell(row=number, column=5), difference)
            sheet.cell(row=number, column=6).number_format = workbook.INTEGER_FORMAT
            count += 1
    if count:
        sheet.sheet_properties.outlinePr.summaryBelow = False
        sheet.sheet_format.outlineLevelRow = 1
    for index, width in enumerate(PIVOT_WIDTHS, 1):
        sheet.column_dimensions[workbook.col_letter(index - 1)].width = width
    sheet.freeze_panes = "A2"
    return count


def _number(cell, value):
    """Формат метров: целому — `#,##0`, иначе `#,##0.###` (как в сводной ВОР+СО)."""
    from core import workbook

    try:
        number = float(value)
    except (TypeError, ValueError):
        return
    cell.number_format = workbook.INTEGER_FORMAT if number.is_integer() else workbook.NUMBER_FORMAT
