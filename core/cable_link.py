"""Связь кабельного журнала (КЖ) со спецификацией оборудования (СО): марка + сечение.

Правила (разведка на СДС: 5 из 10 групп КЖ совпали с СО точно, ещё одна — по словам):
1. Ключ - (марка, сечение) после нормализации: регистр, ё->е, кириллические двойники латиницы
   (А/A, х/x, с/c ...), `х`/`×`/`*` -> `x`, запятая -> точка, пробелы убраны.
2. Количества суммируются по ключу в обеих сторонах (КЖ - метры, СО - м или км).
3. Режим «ключ»: ключи равны. Режим «слова»: сечение равно, а значимые слова марки КЖ целиком
   входят в наименование и тип СО, кандидат единственный. Режим «марка»: строка СО в бухтах
   или упаковках (без сечения), марка равна, у марки в КЖ одно сечение.
   Бухты и упаковки переводятся в метры по длине упаковки из наименования («(500 м)»).
4. Допуск объёмов 0,5% (как в ВОР+СО).
Строки - словари:  КЖ {"Марка", "Сечение", "Длина"};  СО {"Наименование", "Тип", "Ед", "Кол"}.

Лист `Данные` книги `КЖ+СО` — плоская связь «строка журнала — строка спецификации»
(`sheet`): строки группы КЖ перемножаются со строками группы СО, поэтому видно,
из каких строк документов сложилась пара; из такой таблицы строятся и трассы по
пунктам СО, и пункты СО по трассам. Суммы по марке и сечению — лист `Итоговая`
(`link`, `LINK_COLUMNS`), отладочные листы — выборки строк `Данные` по статусу и
режиму пары (`crossing_rows`, `only_so_rows`, `only_kzh_rows`).
"""
import re

from core import pivot

TOLERANCE = 0.005

# Тип связи в таблице `links` и колонки листа `Связь_КЖ_СО` книги `КЖ+СО`.
LINK_TYPE = "КЖ-СО"
LINK_COLUMNS = ("Статус", "Режим", "МаркаКЖ", "Сечение", "КЖ_м", "СО_м", "Разница", "КлючСО")
# Статус пары, при котором замечаний нет.
LINK_OK = "объёмы совпали"
# Статусы строки, у которой пары нет: только в журнале или только в спецификации.
ONLY_KZH = "только в КЖ"
ONLY_SO = "только в СО"
# Патч-корд журнала без пары: в СО он идёт штуками («шт.», длина в наименовании), метры не сравнимы.
PATCH = "патч-корд, шт."
_PATCH_RE = re.compile(r"патч|patch", re.IGNORECASE)
# Статус пары с разными марками при совпавших сечении и объёме.
OTHER_MARK = "марка отличается"
# Лист `Итоговая` книги `КЖ+СО`: пары с суммами по марке и сечению (бывший `Данные`).
SUMMARY_SHEET = "Итоговая"
# Поля строки книги СО на листе `Данные`: пишутся с префиксом `СО_`.
SO_DATA_FIELDS = ("ИмяФайла", "Таблица", "Строка", "Раздел", "NПП",
                  "НаименованиеИТехХар", "ТипМаркаОбозначение", "ЕдИзм", "КолВо")
# Вычисляемые колонки листа `Данные`: статус и режим пары, ключ спецификации.
DATA_TAIL = ("Статус", "Режим", "КлючСО")
# Листы отладки книги `КЖ+СО`: лист -> отбор строк листа `Данные` -> имя таблицы-списка.
SHEETS: tuple[tuple[str, str, str], ...] = (
    ("Пересечение", "crossing_rows", "ПересечениеДанные"),
    ("Только_в_СО", "only_so_rows", "ТолькоВСОДанные"),
    ("Только_в_КЖ", "only_kzh_rows", "ТолькоВКЖДанные"),
)
# Таблица-список листа `Итоговая` (пары с суммами по марке и сечению).
SUMMARY_TABLE = "ИтоговаяСвязь"
# Лист `Ошибки` книги `КЖ+СО`: пары, где объёмы или марка не совпали, и повторы обозначений.
ERROR_HEADER = ("Марка и сечение / обозначение кабеля", "Замечание")
# Лист `Сводная` книги `КЖ+СО`: марка -> сечение -> метры журнала и СО, число пар.
PIVOT_HEADERS = (pivot.ROW_HEADER, "КЖ, м", "СО, м", "Разница, м", "Пар")
PIVOT_WIDTHS = (62, 14, 14, 14, 10)
# Вид узла сводной — подпись итоговой строки: «Итог по марке …».
PIVOT_KIND = "марке"
# В сводной нужны и пары без марки (только в СО) — иначе их метры теряются.
EMPTY_MARK = "марка не указана"
EMPTY_SECTION = "сечение не указано"

# Кириллица, неотличимая от латиницы -> латиница (после lower()).
_LOOKALIKE = str.maketrans("авекмнорстух", "abekmhopctyx")
_SEC_RE = re.compile(r"\d+(?:[.,]\d+)?(?:\s*[xх×*]\s*\d+(?:[.,]\d+)?)+", re.IGNORECASE)
_STOP = {"cat", "cat.", "кат", "кат.", "категории", "нг(а)", "нг", "кабель", "провод", "solid"}
# Служебные слова наименования СО перед маркой: «Кабель силовой ПвБПнг(А)-HF 5х2,5».
_NAME_STOP = {"кабель", "провод", "силовой", "контрольный", "гибкий", "монтажный",
              "экранированный", "витая", "пара", "кабельный"}
_CABLE_WORD = re.compile(r"кабел|провод|витая|шнур", re.IGNORECASE)
_NOT_CABLE = re.compile(r"канал|лоток|короб|труб|штанг|хомут|держател", re.IGNORECASE)
_CAT_RE = re.compile(r"(?<![^\W\d_])(?:cat|кат)\.?\s*(?=\d)")  # «Cat. 5e», «кат.5E» -> «5e»
_SPLIT = re.compile(r"[\s,;()\[\]«»\"']+")
# Знаки внутри марки убираются: `ППГнг(А)-HF` -> `ппгнгаhf`, `Cat. 5e` -> `cat5e`.
_MARK_CLEAN = re.compile(r"[^0-9a-z\u0430-\u044f]+")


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
    """Ключ марки: вся марка без сечения, нижний регистр, двойники -> латиница, без знаков.

    Класс кабеля различается: `ППГнг(А)-HF` -> `ппгнгаhf`, `ППГнг(А)-FRHF` ->
    `ппгнгаfrhf`. Раньше бралось только первое слово, и обе марки сходились в
    ключ `ппгнг`: пары строились по объёму всего сечения, а в `Пересечение`
    к строке журнала подставлялись строки спецификации других марок.
    """
    s = _SEC_RE.sub(" ", _t(text)).lower().replace("ё", "е")
    return _MARK_CLEAN.sub("", "".join(_SPLIT.split(s))).translate(_LOOKALIKE)


def mark_words(text):
    """Значимые слова марки: нижний регистр, двойники -> латиница, без служебных."""
    s = _CAT_RE.sub(" ", _SEC_RE.sub(" ", _t(text)).lower().replace("ё", "е"))
    out = []
    for w in _SPLIT.split(s):
        w = w.strip(".")
        if w and w not in _STOP and (len(w) >= 2 or any(c.isdigit() for c in w)):
            out.append(w.translate(_LOOKALIKE))
    return list(dict.fromkeys(out))


# Упаковка кабеля в СО: «бухта», «упак.», «уп.», «катушка», «барабан».
_PACK_UNIT = re.compile(r"^(?:бухт|уп(?:ак|\b)|катуш|барабан)", re.IGNORECASE)
# Длина упаковки в наименовании: «(500 м)», «(305м)»; «мм» и «м2» не длина.
_PACK_LEN = re.compile(r"(\d+(?:[.,]\d+)?)\s*м(?![\w])", re.IGNORECASE)


def is_pack_unit(unit):
    """Единица СО — упаковка (бухта, упаковка, катушка, барабан), а не длина."""
    return bool(_PACK_UNIT.match(_t(unit).strip(" .").lower()))


def pack_length(name):
    """Длина одной упаковки из наименования («… (500 м)» -> 500.0); None, если её нет.

    Берётся последнее «N м» наименования: длина бухты стоит в конце. Сумму метров из
    «Примечания» не используем: там раскладка по способам прокладки, и часто неполная.
    """
    found = _PACK_LEN.findall(_t(name))
    return to_number(found[-1]) if found else None


def so_meters(unit, qty, name=""):
    """Количество СО в метрах; None, если единица не длина.

    Бухты и упаковки переводятся в метры, если в наименовании есть длина упаковки:
    108 бухт «(500 м)» -> 54000 м. Без неё (хомуты «упак. 100 шт.») — None.
    """
    u = _t(unit).strip(" .").lower()
    q = to_number(qty)
    if q is None:
        return None
    if u == "м":
        return q
    if u == "км":
        return q * 1000
    if is_pack_unit(u):
        length = pack_length(name)
        return None if length is None else q * length
    return None


def kzh_groups(rows):
    """КЖ -> {(марка, сечение): {"Длина", "Строк", "Слова", "Марка", "Строки"}}; без марки — пропуск.

    `Строки` — строки журнала группы в порядке документа: по ним лист `Данные`
    раскрывает пару до строк (`sheet`).
    """
    out = {}
    for r in rows:
        mark = normalize_mark(r.get("Марка"))
        if not mark:
            continue
        key = (mark, normalize_section(r.get("Сечение")))
        g = out.setdefault(key, {"Длина": 0.0, "Строк": 0, "Слова": mark_words(r.get("Марка")),
                                 "Марка": _t(r.get("Марка")), "Строки": []})
        g["Длина"] += pivot.as_length_number(r.get("Длина")) or 0.0
        g["Строк"] += 1
        g["Строки"].append(r)
    return out


def mark_from_name(text):
    """Марка из наименования СО: от служебных слов до сечения.

    «Кабель силовой ППГнг(А)-FRHF 5х6 Кабеленесущие…» -> ключ `ппгнгаfrhf`:
    марку берём перед сечением (идём назад до служебного слова), поэтому хвост
    наименования после сечения в ключ не попадает, а класс кабеля (HF / FRHF)
    сохраняется. В части спецификаций колонка «Тип, марка, обозначение» пустая,
    и марка есть только в наименовании.
    """
    raw = _t(text)
    match = _SEC_RE.search(raw)
    head = raw[: match.start()] if match else raw
    words = [word.strip(".,;:") for word in _SPLIT.split(head.lower().replace("ё", "е"))]
    words = [word for word in words if word]
    taken: list[str] = []
    if match:
        for word in reversed(words):
            if word in _NAME_STOP or word in _STOP:
                break
            taken.insert(0, word)
    else:
        for word in words:
            if word in _NAME_STOP or word in _STOP:
                continue
            taken.append(word)
            break
    if not taken:
        return ""
    return _MARK_CLEAN.sub("", "".join(taken)).translate(_LOOKALIKE)


def so_groups(rows):
    """СО -> {(марка, сечение): {"Длина", "Строк", "Слова", "Строки"}}; только строки с длиной и сечением.
    Сечение берётся из типа/марки, если там нет - из наименования; марка - тип без сечения,
    а если «Тип, марка, обозначение» пустой - из наименования (`mark_from_name`).

    Бухты и упаковки (`so_meters`) идут без сечения: в наименовании оно записано иначе, чем
    в КЖ («4 пары (23 AWG)», «4x2х23AWG»). Марка у них — из «Тип», иначе из «КодПродукции»
    (`UFTP4-C6-S23- IN-LSZH-GY-500`); с КЖ их связывает режим «марка» (`_pairs`)."""
    out = {}
    for r in rows:
        name = _t(r.get("Наименование"))
        m = so_meters(r.get("Ед"), r.get("Кол"), name)
        if m is None:
            continue
        typ = _t(r.get("Тип"))
        if not _CABLE_WORD.search(name + " " + typ) or _NOT_CABLE.search(name):  # трубы, каналы, штанги - не кабель
            continue
        packed = is_pack_unit(r.get("Ед"))
        sec = "" if packed else (normalize_section(typ) or normalize_section(name))
        if not sec and not packed:
            continue
        code = _t(r.get("КодПродукции"))
        mark = normalize_mark(typ) or (normalize_mark(code) if packed else "") or mark_from_name(name)
        key = (mark, sec)
        g = out.setdefault(key, {"Длина": 0.0, "Строк": 0, "Слова": [], "Строки": []})
        g["Длина"] += m
        g["Строк"] += 1
        g["Слова"] = list(dict.fromkeys(g["Слова"] + mark_words(typ) + mark_words(name)))
        g["Строки"].append(r)
    return out


def _status(kzh, so):
    if abs(kzh - so) <= TOLERANCE * max(abs(kzh), abs(so)):
        return LINK_OK
    return "в КЖ больше" if kzh > so else "в СО больше"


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
    Статусы: объёмы совпали / в КЖ больше / в СО больше / марка отличается (сечение и объём
    те же) / только в КЖ / только в СО; патч-корд без пары в СО — отдельный статус `PATCH`
    (в СО он в штуках), в «только в КЖ» и на `Ошибки` не попадает."""
    kz, so = kzh_groups(kzh_rows), so_groups(so_rows)
    return [record for record, _kzh_key, _so_key in _pairs(kz, so)]


def _pairs(kz, so):
    """Пары по группам строк: `(запись, ключ КЖ, ключ СО)`; ключ `None` — стороны нет.

    Запись та же, что отдаёт `link`; ключи нужны листу `Данные`, который
    раскрывает пару до строк документов (`sheet`).
    """
    used, out = set(), []

    def pair(key, skey, mode):
        used.add(skey)
        a, b = kz[key]["Длина"], so[skey]["Длина"]
        record = {"Статус": _status(a, b), "Режим": mode, "МаркаКЖ": kz[key]["Марка"],
                  "Сечение": key[1], "КЖ_м": round(a, 3), "СО_м": round(b, 3),
                  "Разница": round(a - b, 3), "КлючСО": "|".join(skey)}
        out.append((record, key, skey))
        return record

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
    # Бухты и упаковки СО идут без сечения: марка равна, а в КЖ у марки одно сечение.
    marks = {}
    for key in rest2:
        marks.setdefault(key[0], []).append(key)
    rest3 = []
    for key in rest2:
        cands = [s for s in so if s not in used and not s[1] and s[0] == key[0]]
        if key[1] and len(marks[key[0]]) == 1 and len(cands) == 1:
            pair(key, cands[0], "марка")
        else:
            rest3.append(key)
    for key in rest3:
        # Сечение и объём совпали, марка другая (опечатка или замена): единственный кандидат - пара для проверки.
        cands = [s for s in so if s not in used and key[1] and s[1] == key[1]
                 and _status(kz[key]["Длина"], so[s]["Длина"]) == LINK_OK]
        if len(cands) == 1:
            pair(key, cands[0], "сечение+объём")["Статус"] = OTHER_MARK
        else:
            status = PATCH if _PATCH_RE.search(_t(kz[key]["Марка"])) else ONLY_KZH
            out.append(({"Статус": status, "Режим": "", "МаркаКЖ": kz[key]["Марка"],
                         "Сечение": key[1], "КЖ_м": round(kz[key]["Длина"], 3), "СО_м": 0.0,
                         "Разница": round(kz[key]["Длина"], 3), "КлючСО": ""}, key, None))
    for skey, g in so.items():
        if skey not in used:
            out.append(({"Статус": ONLY_SO, "Режим": "", "МаркаКЖ": "", "Сечение": skey[1],
                         "КЖ_м": 0.0, "СО_м": round(g["Длина"], 3),
                         "Разница": round(-g["Длина"], 3), "КлючСО": "|".join(skey)},
                        None, skey))
    return out


def sheet(connection, kzh_ids, so_ids):
    """Связь КЖ–СО одним проходом: пары и плоская таблица «строка КЖ — строка СО».

    КЖ берётся каноническим составом книги (`core.kzh.build`): раздел, трасса,
    обозначение, марка, жильность и длина по проекту; СО — моделью `ФайлBinary`
    (`core.pq_model`, вид `so`), где количества уже сведены по повторяющимся
    пунктам. Дальше работает `link`: ключ — марка и сечение, объёмы суммируются,
    допуск 0,5%.

    `rows` — лист `Данные`: строки группы КЖ перемножаются со строками группы СО,
    поэтому видно, из каких строк документов сложилась пара. Строка «только в КЖ»
    идёт без полей СО, «только в СО» — без полей КЖ. `records` — лист `Итоговая`.
    `kzh_columns`/`kzh_rows` — модель книги КЖ (с `Код позиции`), по ней книга
    пишет замечания о повторяющихся обозначениях.
    Если журнала или спецификации нет данных, пар и строк нет.
    """
    from core import kzh as kzh_model
    from core.pq_model import build as pq_build

    kzh_columns, kzh_rows = kzh_model.build(connection, list(kzh_ids or []))
    so_columns, so_rows = pq_build("so", connection, list(so_ids or []))
    columns = list(kzh_columns) + ["СО_" + name for name in SO_DATA_FIELDS] + list(DATA_TAIL)
    if not kzh_rows or not so_rows:
        return {"records": [], "columns": columns, "rows": [],
                "kzh_columns": kzh_columns, "kzh_rows": kzh_rows}
    kzh_items = []
    for row in kzh_rows:
        item = dict(zip(kzh_columns, row))
        item["Марка"] = item.get(kzh_model.MARK_COLUMN) or ""
        item["Сечение"] = item.get(kzh_model.SECTION_COLUMN) or ""
        item["Длина"] = item.get(kzh_model.LENGTH_COLUMN)
        kzh_items.append(item)
    so_items = []
    for row in so_rows:
        item = dict(zip(so_columns, row))
        item["Наименование"] = item.get("НаименованиеИТехХар") or ""
        item["Тип"] = item.get("ТипМаркаОбозначение") or ""
        item["Ед"] = item.get("ЕдИзм") or ""
        item["Кол"] = item.get("КолВо")
        so_items.append(item)
    kz, so = kzh_groups(kzh_items), so_groups(so_items)
    pairs = _pairs(kz, so)
    rows = []
    for record, kzh_key, so_key in pairs:
        for kzh_row in (kz[kzh_key]["Строки"] if kzh_key else [None]):
            for so_row in (so[so_key]["Строки"] if so_key else [None]):
                rows.append(_data_row(columns, record, kzh_row, so_row))
    return {"records": [record for record, _kzh_key, _so_key in pairs],
            "columns": columns, "rows": rows,
            "kzh_columns": kzh_columns, "kzh_rows": kzh_rows}


def _data_row(columns, record, kzh_row, so_row):
    """Строка листа `Данные`: поля строк КЖ и СО (с префиксом `СО_`) и статус пары."""
    values = []
    for name in columns:
        if name in DATA_TAIL:
            values.append(record.get(name))
        elif name.startswith("СО_"):
            values.append("" if so_row is None else so_row.get(name[3:], ""))
        else:
            values.append("" if kzh_row is None else kzh_row.get(name, ""))
    return values


def from_documents(connection, kzh_ids, so_ids):
    """Пары КЖ–СО по сохранённым данным документов (лист `Итоговая`, см. `sheet`)."""
    return sheet(connection, kzh_ids, so_ids)["records"]


# Листы отладки книги `КЖ+СО`: выборки строк листа `Данные` по статусу и режиму пары.
def crossing_rows(rows, columns):
    """`Пересечение`: пары, у которых есть обе стороны (режим связи заполнен)."""
    index = columns.index("Режим")
    return [row for row in rows if _t(row[index])]


def only_so_rows(rows, columns):
    """`Только_в_СО`: пункты спецификации без пары в журнале."""
    index = columns.index("Статус")
    return [row for row in rows if _t(row[index]) == ONLY_SO]


def only_kzh_rows(rows, columns):
    """`Только_в_КЖ`: строки журнала без пары в спецификации."""
    index = columns.index("Статус")
    return [row for row in rows if _t(row[index]) == ONLY_KZH]


def summary(records):
    """Сводка связи для `links.key_data`: число пар и счётчики по статусам."""
    statuses = {}
    for record in records or []:
        name = _t(record.get("Статус"))
        statuses[name] = statuses.get(name, 0) + 1
    return {"records": len(records or []), "statuses": dict(sorted(statuses.items()))}


def meters(value):
    """Метры для текста замечания: целое без дробей, дробное — с запятой."""
    number = pivot.as_number(value)
    if number is None:
        return "0"
    return ("%d" % number) if float(number).is_integer() else (
        "%.3f" % number).rstrip("0").rstrip(".").replace(".", ",")


def error_rows(records, extra=None):
    """Строки листа `Ошибки`: пары со статусом, отличным от `LINK_OK`.

    Текст пары — статус и метры обеих сторон («в КЖ больше: 10 м в КЖ, 5 м в СО»).
    `extra` — замечания по журналу (повторяющиеся обозначения кабеля),
    строки `[обозначение, замечание]`. Строки общие для книги комплекта
    (`core.kit_report`) и объединённой книги (`core.report_merge`).
    """
    rows: list[list[str]] = []
    for record in records or []:
        status = _t(record.get("Статус"))
        if status in (LINK_OK, PATCH):  # патч-корды без пары — не расхождение метров
            continue
        label = " ".join(_t(record.get(name)).strip()
                         for name in ("МаркаКЖ", "Сечение")).strip()
        rows.append([label, "%s: %s м в КЖ, %s м в СО" % (
            status, meters(record.get("КЖ_м")), meters(record.get("СО_м")))])
    rows.extend([list(row) for row in extra or []])
    return rows


def pivot_groups(records):
    """Сводная книги `КЖ+СО`: марка кабеля → сечение → метры журнала и СО.

    Суммируются `КЖ_м` и `СО_м` пар (в том числе `только в КЖ` / `только в СО`),
    разница считается как КЖ минус СО, число пар тоже пишется. Пары без марки
    (только в СО) собираются в группу `EMPTY_MARK`, чтобы их метры не терялись.
    Вид — общий для сводных (`core.pivot`): марка — уровень, после неё «Итог по
    марке …», в конце «Общий итог»; порядок марок и сечений — как в паре.
    """
    sums: dict[tuple[str, str], list[float]] = {}
    order: list[tuple[str, str]] = []
    for record in records or []:
        mark = _t(record.get("МаркаКЖ")).strip() or EMPTY_MARK
        section = _t(record.get("Сечение")).strip() or EMPTY_SECTION
        key = (mark, section)
        if key not in sums:
            sums[key] = [0.0, 0.0, 0]
            order.append(key)
        entry = sums[key]
        entry[0] += to_number(record.get("КЖ_м")) or 0.0
        entry[1] += to_number(record.get("СО_м")) or 0.0
        entry[2] += 1
    root = pivot.new_tree(PIVOT_KIND)
    for mark, section in order:
        kzh_m, so_m, pairs = sums[(mark, section)]
        node = pivot.child(root, mark, PIVOT_KIND)
        pivot.add_row(node, section,
                      [round(kzh_m, 3), round(so_m, 3), round(kzh_m - so_m, 3), pairs])
    return pivot.finalize_root(root)


def write_pivot_sheet(sheet, groups):
    """Лист `Сводная` книги `КЖ+СО`; возвращает число строк сводной (0 — пар нет).

    Оформление и уровни — общие с остальными сводными (`core.pivot.write_sections`):
    тёмная шапка, заливки уровней, структура Excel, «Итог по марке …» после каждой
    марки и «Общий итог» в конце. Метры пишутся числами, число пар — целым.
    """
    return pivot.write_sections(sheet, groups, PIVOT_HEADERS, widths=PIVOT_WIDTHS)
