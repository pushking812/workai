"""Таблица `Связь_ВОР_СО` (34 колонки) — эталон `PQ/ВОР+СО/шаблон ВОР+СО.xlsx`.

Перенесены три запроса из `PQ/ВОР+СО/запросы/`:
  - `ВОР_СвязьСО.pq` (плюс `PQ/ВОР/запросы/ВОР_СвязьСО.pq`) — связь по номеру в два
    прохода: строгий ключ `Шифр|НомИзм|Дата|NПП` из `NППРДСО`, иначе тот же пункт без
    даты (ближайшая по дате строка СО) с `СвязьБезДаты = 1`;
  - `ВОР_СвязьИтог.pq` — к связи по номеру добавляются однозначные пары «по
    наименованию» (`core/name_link.name_match`, запрос `СвязьПоИмени`);
  - `Связь_ВОР_СО.pq` — плоская таблица «строка ВОР — строка СО»: поля ВОР слева,
    поля СО справа с префиксом `СО_`, распределение объёма СО по строкам ВОР
    (`core/so_allocation.allocate_detail`) и счётчики группы.

Группа — все строки ВОР, ссылающиеся на один `КлючСО`, и все строки СО с этим ключом.
Строки идут в порядке `ИмяФайла, Таблица, Строка, СО_ИмяФайла, СО_Строка`; группы
собираются в порядке первого появления (как `Table.Group` в PQ), `ВОР_УчтеноОдинРаз = 1`
у первой пары каждой строки ВОР в этом порядке.
"""

from __future__ import annotations

from typing import Any

from core import database, name_link, so_allocation
from core.pq_model import common, so_table, vor_table

# Шапка эталона: 25 полей связи (15 ключевых и полей ВОР + 10 полей СО) и 9 вычисляемых.
COLUMNS = (
    "ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица", "Строка",
    "Раздел", "NПП", "НаименованиеРабот", "ЕдИзм", "КолВо", "ДопКолВО", "NППСО", "КлючСО",
    "СО_ИмяФайла", "СО_Таблица", "СО_Строка", "СО_Раздел", "СО_Комплект", "СО_NПП",
    "СО_НаименованиеИТехХар", "СО_ЕдИзм", "СО_КолВо", "СО_Примечание",
    "ВОР_СтрокГруппы", "СО_СтрокГруппы", "СО_УчтеноОдинРаз", "ВОР_УчтеноОдинРаз",
    "СтатусПары", "ОценкаПары", "ЭтоПара", "СО_Справочно", "Сравнимо",
)

# `ВорПоля` запроса: что берётся из `ВОР_Строки`.
VOR_FIELDS = ("ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица", "Строка",
              "Раздел", "NПП", "НаименованиеРабот", "ЕдИзм", "КолВо", "ДопКолВО")
# `СоПоля` запроса: что берётся из `СО_Строки` (в таблице идёт с префиксом `СО_`).
SO_FIELDS = ("ИмяФайла", "Таблица", "Строка", "Раздел", "Комплект", "NПП",
             "НаименованиеИТехХар", "ЕдИзм", "КолВо", "Примечание")
# Поля СО, которых нет в `СоПоля` запроса, но которые нужны в книге продукта
# (лист `Данные` `ВОР+СО`, прав Python 11.12, `docs/pq_parity.md`). Шапка `COLUMNS`
# остаётся эталоном PQ (сверка `scripts/pq_vs_python.py --kind link`).
SO_BOOK_FIELDS = ("ТипМаркаОбозначение", "КодПродукции", "Поставщик")
_AFTER = COLUMNS.index("СО_НаименованиеИТехХар") + 1
# Шапка листа `Данные` книги `ВОР+СО` (37 колонок): эталон плюс `SO_BOOK_FIELDS`
# с префиксом `СО_` сразу после наименования СО.
BOOK_COLUMNS = COLUMNS[:_AFTER] + tuple("СО_" + name for name in SO_BOOK_FIELDS) + COLUMNS[_AFTER:]
# Знаки, допустимые в номерах `NППРДСО` (`fnOnlyAllowedChars` в запросе).
ALLOWED_NUMBER_CHARS = "0123456789."


def build(connection: Any, file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    """Колонки эталона (34) и строки связи для указанных документов."""
    vor_rows, so_rows = documents(connection, file_ids)
    return list(COLUMNS), table(vor_rows, so_rows)


def build_book(connection: Any, file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    """Шапка и строки листа `Данные` книги `ВОР+СО` (`BOOK_COLUMNS`, 37 колонок)."""
    vor_rows, so_rows = documents(connection, file_ids)
    return list(BOOK_COLUMNS), table(vor_rows, so_rows, BOOK_COLUMNS)


def documents(connection: Any, file_ids: list[int]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Строки книг ВОР и СО словарями.

    Строки ВОР берутся из книги ВОР, строки СО — из книги СО, поэтому документы
    делятся по типу: в каждом запросе PQ видит только свою книгу.
    """
    vor_ids = [file_id for file_id in file_ids if _doc_type(connection, file_id) == "ВОР"]
    so_ids = [file_id for file_id in file_ids if _doc_type(connection, file_id) == "СО"]
    vor_header, vor_rows = vor_table.build(connection, vor_ids)
    so_header, so_rows = so_table.build(connection, so_ids)
    return ([dict(zip(vor_header, row)) for row in vor_rows],
            [dict(zip(so_header, row)) for row in so_rows])


def filtered(vor_rows: list[dict[str, Any]],
             so_rows: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Вход таблиц книги — строки как в `ВОР_Строки`/`СО_Строки`.

    В ВОР не входят строки без `ИдСтроки` (пустая строка шаблона, подпись «Итог»,
    файл с ошибкой чтения); в СО — строки без `ИдСтроки` и без `NПП`.
    """
    vor = [row for row in vor_rows if _text(row.get("ИдСтроки")) not in ("", "Итог")]
    so = [row for row in so_rows if _text(row.get("ИдСтроки")) and _text(row.get("NПП"))]
    return vor, so


def table(vor_rows: list[dict[str, Any]], so_rows: list[dict[str, Any]],
          columns: tuple[str, ...] = COLUMNS) -> list[list[Any]]:
    """Строки `Связь_ВОР_СО` по связи `link_rows` (проекция `pair_rows` на `columns`)."""
    return [[row.get(name, "") for name in columns] for row in pair_rows(vor_rows, so_rows)]


def pair_rows(vor_rows: list[dict[str, Any]], so_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Строки связи словарями: поля `COLUMNS`, счётчики группы и статусы пары.

    Вход фильтруется как `ВОР_Строки`/`СО_Строки` запросов (`filtered`): строки без
    `ИдСтроки` (пустая строка шаблона, подпись «Итог», файл с ошибкой чтения) и
    строки СО без `NПП` в связь не входят. Используется `table` и листами книги
    (`core/pq_model/sheets.py`).
    """
    vor_rows, so_rows = filtered(vor_rows, so_rows)
    vor_by_id: dict[str, dict[str, Any]] = {}
    for row in vor_rows:
        vor_by_id.setdefault(_text(row.get("ИдСтроки")), row)
    # `КлючСО` не уникален (повторы `NПП` в СО): `NestedJoin` даёт пару с каждой строкой ключа.
    so_by_key: dict[str, list[dict[str, Any]]] = {}
    for row in so_rows:
        so_by_key.setdefault(_text(row.get("КлючСО")), []).append(row)
    pairs: list[dict[str, Any]] = []
    for link in link_rows(vor_rows, so_rows):
        vor = vor_by_id.get(_text(link["ИдСтроки"]))
        if vor is None:
            continue  # `JoinKind.Inner` запроса: без строки ВОР пары нет
        for so in so_by_key.get(_text(link["КлючСО"]), []):
            pairs.append(_pair(vor, so, link))
    pairs.sort(key=_order)
    groups: dict[str, list[dict[str, Any]]] = {}
    for pair in pairs:
        groups.setdefault(_text(pair["КлючСО"]), []).append(pair)
    rows: list[dict[str, Any]] = []
    for group in groups.values():
        rows.extend(distribute(group))
    rows.sort(key=_order)
    seen: set[str] = set()
    for row in rows:
        # `ВОР_УчтеноОдинРаз`: 1 у первой строки связи каждой строки ВОР
        identifier = _text(row["ИдСтроки"])
        row["ВОР_УчтеноОдинРаз"] = 0 if identifier in seen else 1
        seen.add(identifier)
    return rows


def link_rows(vor_rows: list[dict[str, Any]], so_rows: list[dict[str, Any]],
              numbered: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    """`ВОР_СвязьИтог`: связь по номеру плюс однозначные пары «по наименованию».

    `numbered` — уже посчитанный `by_number` (если вызывающий код считает его сам).
    """
    numbered = by_number(vor_rows, so_rows) if numbered is None else numbered
    links: list[dict[str, Any]] = [dict(row, СвязьПоИмени=0, NППВОР=None) for row in numbered]
    vor_by_id = {_text(row.get("ИдСтроки")): row for row in vor_rows}
    so_by_key = {_text(row.get("КлючСО")): row for row in so_rows}
    for pair in name_link.name_match(vor_rows, so_rows, numbered):
        if pair.get("Статус") != "по наименованию":
            continue  # «неоднозначно» выводится только на листе `Ошибки`
        vor = vor_by_id.get(_text(pair["ИдСтроки"]))
        so = so_by_key.get(_text(pair["КлючСО"]))
        if vor is None or so is None:
            continue
        # NПП и КлючСО у пары — от пункта СО, номер пункта ВОР уходит в NППВОР
        links.append({
            "ИдСтроки": pair["ИдСтроки"], "ШифрПроекта": vor.get("ШифрПроекта"),
            "НомИзмПроекта": vor.get("НомИзмПроекта"), "ДатаИзм": vor.get("ДатаИзм"),
            "NПП": so.get("NПП"), "КлючСО": pair["КлючСО"], "ДатаСО": so.get("ДатаИзм"),
            "СвязьБезДаты": 0, "СвязьПоИмени": 1, "NППВОР": pair.get("NПП"),
        })
    return links


def by_number(vor_rows: list[dict[str, Any]], so_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """`ВОР_СвязьСО`: одна запись на каждый номер из `NППРДСО` строки ВОР.

    Строгий ключ — `Шифр|НомИзм|дата изм.|NПП`. Если такого ключа в СО нет, берётся
    тот же пункт без даты: среди строк СО с тем же `Шифр|НомИзм|NПП` — ближайшая по
    дате изменения (при равном расстоянии или пустой дате — первая по порядку СО).
    Такая запись получает `СвязьБезДаты = 1`.
    """
    strict_keys = {_text(row.get("КлючСО")) for row in so_rows}
    variants: dict[str, list[dict[str, Any]]] = {}
    for row in so_rows:
        variants.setdefault(_short(row, _text(row.get("NПП"))), []).append(row)
    links: list[dict[str, Any]] = []
    for row in vor_rows:
        for number in _numbers(row.get("NППРДСО")):
            key = _key(row.get("ШифрПроекта"), row.get("НомИзмПроекта"), row.get("ДатаИзм"), number)
            date, without_date = row.get("ДатаИзм"), 0
            options = variants.get(_short(row, number))
            if key not in strict_keys and options:
                best = _nearest(options, row.get("ДатаИзм"))
                key, date, without_date = _text(best.get("КлючСО")), best.get("ДатаИзм"), 1
            links.append({
                "ИдСтроки": row.get("ИдСтроки"), "ШифрПроекта": row.get("ШифрПроекта"),
                "НомИзмПроекта": row.get("НомИзмПроекта"), "ДатаИзм": row.get("ДатаИзм"),
                "NПП": number, "КлючСО": key, "ДатаСО": date, "СвязьБезДаты": without_date,
            })
    return links



def distribute(group: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Распределение объёма СО в одной группе (`КлючСО`) и счётчики группы."""
    vids: list[str] = []
    sids: list[tuple[str, int, int]] = []
    for pair in group:
        identifier = _text(pair["ИдСтроки"])
        if identifier not in vids:
            vids.append(identifier)
        if _so_id(pair) not in sids:
            sids.append(_so_id(pair))
    first = {_text(pair["ИдСтроки"]): pair for pair in reversed(group)}
    so_first = {_so_id(pair): pair for pair in reversed(group)}
    vor = [{"name": first[key].get("НаименованиеРабот"), "ed": first[key].get("ЕдИзм"),
            "kol": _number(first[key].get("КолВо")), "section": first[key].get("Раздел")}
           for key in vids]
    so = [{"name": so_first[key].get("СО_НаименованиеИТехХар"), "ed": so_first[key].get("СО_ЕдИзм"),
           "kol": _number(so_first[key].get("СО_КолВо")), "note": so_first[key].get("СО_Примечание")}
          for key in sids]
    shares, _notes, info = so_allocation.allocate_detail(vor, so)
    rows: list[dict[str, Any]] = []
    for i, j, share, _kind, score in shares:
        source = next(pair for pair in group
                      if _text(pair["ИдСтроки"]) == vids[i] and _so_id(pair) == sids[j])
        row = dict(source)
        row.update({
            "ВОР_СтрокГруппы": len(vids), "СО_СтрокГруппы": len(sids), "СО_УчтеноОдинРаз": share,
            "СтатусПары": info[(i, j)]["status"], "ОценкаПары": score,
            "ЭтоПара": 1 if share > 0 else 0, "СО_Справочно": info[(i, j)]["ref"],
            "Сравнимо": info[(i, j)]["comparable"],
        })
        rows.append(row)
    return rows


def _pair(vor: dict[str, Any], so: dict[str, Any], link: dict[str, Any]) -> dict[str, Any]:
    """Строка связи: поля ВОР, поля СО с префиксом `СО_`, `NППСО` и `КлючСО`."""
    pair: dict[str, Any] = {"ИдСтроки": vor.get("ИдСтроки")}
    for name in VOR_FIELDS:
        pair[name] = vor.get(name, "")
    pair["NППСО"] = link.get("NПП")
    pair["КлючСО"] = link.get("КлючСО")
    for name in SO_FIELDS + SO_BOOK_FIELDS:
        pair[f"СО_{name}"] = so.get(name, "")
    return pair


def _doc_type(connection: Any, file_id: int) -> str:
    """Тип документа из БД (`ВОР`, `СО`, …); неизвестный даёт пустую строку."""
    document = database.get_file_by_id(connection, int(file_id))
    return str((document or {}).get("doc_type") or "")


def _order(pair: dict[str, Any]) -> tuple:
    """Порядок строк эталона: файл → таблица → строка → файл СО → строка СО."""
    return (_text(pair.get("ИмяФайла")), _int(pair.get("Таблица")), _int(pair.get("Строка")),
            _text(pair.get("СО_ИмяФайла")), _int(pair.get("СО_Строка")))


def _so_id(pair: dict[str, Any]) -> tuple[str, int, int]:
    return (_text(pair.get("СО_ИмяФайла")), _int(pair.get("СО_Таблица")), _int(pair.get("СО_Строка")))


def _short(row: dict[str, Any], number: str) -> str:
    """`КлючБД` запроса: «Шифр|НомИзм|NПП» — ключ без даты изменения."""
    return "|".join((_text(row.get("ШифрПроекта")), _revision(row.get("НомИзмПроекта")), number))


def _numbers(value: Any) -> list[str]:
    """Номера пунктов СО из `NППРДСО` (`БезТочек` запроса): только `0-9.`, без крайних точек."""
    numbers: list[str] = []
    for token in _text(value).split(","):
        if not token or any(char not in ALLOWED_NUMBER_CHARS for char in token):
            continue
        token = token.strip(".")
        if token and token not in numbers:
            numbers.append(token)
    return numbers


def _key(project: Any, revision: Any, date: Any, number: str) -> str:
    """Строгий ключ `КлючСО`: «Шифр|НомИзм|дата (гггг-мм-дд)|NПП»."""
    return "|".join((_text(project), _revision(revision), common.excel_date(date), number))


def _nearest(options: list[dict[str, Any]], date: Any) -> dict[str, Any]:
    """Ближайшая по дате изменения строка СО; пустая дата даёт расстояние 0."""
    def distance(row: dict[str, Any]) -> int:
        other = row.get("ДатаИзм")
        if date is None or other is None:
            return 0
        return abs(_int(other) - _int(date))
    return min(options, key=distance)


def _number(value: Any) -> float | int | None:
    """Объём числом (пусто и нечисло — None); целое отдаётся `int`, как в PQ."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return value
    text = _text(value).replace("\xa0", "").replace(" ", "").replace(",", ".")
    try:
        number = float(text)
    except ValueError:
        return None
    return int(number) if number.is_integer() else number


def _revision(value: Any) -> str:
    """`НомИзмПроекта` текстом без хвоста «.0» (`Text.From` в PQ)."""
    if value is None or value == "":
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _text(value: Any) -> str:
    return "" if value is None else str(value)


def _int(value: Any) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return 0

