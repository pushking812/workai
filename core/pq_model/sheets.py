"""Листы книги `ВОР+СО` — эталон `PQ/ВОР+СО/шаблон ВОР+СО.xlsx`.

Перенесены запросы `Пересечение`, `Только_в_СО`, `Только_в_ВОР` и `Ошибки`
(`PQ/ВОР+СО/запросы/`). Вход — строки, которые видит PQ (`ВОР_Строки`,
`СО_Строки`; отбор — `link_table.filtered`), связь — `link_table.link_rows`
(`ВОР_СвязьИтог`) и `link_table.pair_rows` (`Связь_ВОР_СО`), пары «по
наименованию» и подсказка о сдвинутой ссылке — `core.name_link`.

Порядок строк повторяет запрос там, где он задан (порядок первого появления
групп, `Table.Combine`); сортировка `Ошибки` по `ТипПроблемы` и `NПП` в PQ
культуро-зависимая, здесь она детерминированная — сверка идёт по набору строк.

Сверка: `python -X utf8 scripts/pq_vs_python.py --pq <эталон> --kind crossing|only_so|only_vor|errors`.
"""

from __future__ import annotations

from typing import Any

from core import name_link
from core.pq_model import common, link_table, so_table

# `Пересечение.pq`: один пункт СО на строку, объёмы не сравниваются.
CROSSING_COLUMNS = ("ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "NППСО", "СО_Наименование",
                    "СтрокВОР", "СтрокСО", "Связь", "КлючСО")
# `Только_в_СО.pq` — все колонки СО_Строки: `Table.ReorderColumns` только ставит
# перечисленные вперёд, остальные (`РазделНПП`, `ТипМаркаОбозначение`, `КодПродукции`,
# `Поставщик`, `Масса1ЕдКг`, `Проверка`) остаются на своих местах, а список идёт
# подпоследовательностью шапки СО, поэтому шапка листа = шапка `СО_Строки`.
ONLY_SO_COLUMNS = tuple(so_table.COLUMNS)
# `Только_в_ВОР.pq`: строки ВОР без пары в СО (две причины).
ONLY_VOR_COLUMNS = ("ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица",
                    "Строка", "Раздел", "NПП", "НаименованиеРабот", "ЕдИзм", "КолВо", "ДопКолВО",
                    "NППСО", "Причина", "КлючСО")
# `Ошибки.pq`: все замечания к связи в одной таблице.
ERROR_COLUMNS = ("ТипПроблемы", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "NПП", "СтрокВОР",
                 "СтрокСО", "НаименованиеВОР", "НаименованиеСО", "ОценкаПары", "Пояснение", "КлючСО")

# `Спорные` запроса `Ошибки.pq`: статусы пары, которые попадают на лист.
DISPUTED_STATUSES = ("нечётко", "по остатку", "дубль в СО", "доля по КолВо", "проверить вручную",
                     "единицы разные", "нет аналога (другая единица)", "числа не совпали", "ВОР без доли")

# Поля `Связь_ВОР_СО`, по которым запрос делает `Table.Distinct` перед блоком 3.
DISPUTED_FIELDS = ("ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "NППСО",
                   "НаименованиеРабот", "КлючСО", "ВОР_СтрокГруппы", "СО_СтрокГруппы",
                   "СтатусПары", "ОценкаПары")

# Порог блока 5: до 5 пунктов на пару дат — построчно, больше — одной записью.
WITHOUT_DATE_LIMIT = 5


def build(kind: str, connection: Any, file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    """Колонки листа и его строки для указанных документов комплекта."""
    try:
        builder = BUILDERS[kind]
    except KeyError:
        raise ValueError(f"неизвестный лист: {kind} (есть: {', '.join(sorted(BUILDERS))})") from None
    vor_rows, so_rows = link_table.documents(connection, file_ids)
    return builder(vor_rows, so_rows)


def crossing(vor_rows: list[dict[str, Any]],
             so_rows: list[dict[str, Any]]) -> tuple[list[str], list[list[Any]]]:
    """`Пересечение.pq`: пункты СО, на которые ссылается ВОР и которые есть в СО.

    Одна строка на пункт: сколько строк ВОР на него ссылается (`СтрокВОР`,
    различные `ИдСтроки`) и сколько строк СО под этим номером (`СтрокСО`).
    Столбец `Связь` — «по номеру», «без даты» или «по наименованию, ВОР <номер>».
    """
    vor_rows, so_rows = link_table.filtered(vor_rows, so_rows)
    groups: dict[tuple, list[dict[str, Any]]] = {}
    for link in link_table.link_rows(vor_rows, so_rows):
        groups.setdefault(_link_key(link), []).append(link)
    by_key: dict[str, dict[str, Any]] = {}
    for row in so_rows:
        entry = by_key.setdefault(_text(row.get("КлючСО")), {"count": 0, "name": None})
        entry["count"] += 1
        if entry["name"] is None:
            entry["name"] = row.get("НаименованиеИТехХар")
    rows: list[list[Any]] = []
    for key, group in groups.items():
        point = by_key.get(key[0])
        if point is None:
            continue  # `JoinKind.Inner` запроса: пункта СО нет
        first = group[0]
        rows.append([first.get("ШифрПроекта"), first.get("НомИзмПроекта"), first.get("ДатаИзм"),
                     first.get("NПП"), point["name"], _distinct(group, "ИдСтроки"), point["count"],
                     _link_text(group), key[0]])
    return list(CROSSING_COLUMNS), rows


def only_in_so(vor_rows: list[dict[str, Any]],
               so_rows: list[dict[str, Any]]) -> tuple[list[str], list[list[Any]]]:
    """`Только_в_СО.pq`: строки СО, чей `КлючСО` не встречается в связи."""
    vor_rows, so_rows = link_table.filtered(vor_rows, so_rows)
    linked = {_text(link.get("КлючСО")) for link in link_table.link_rows(vor_rows, so_rows)}
    rows = [[row.get(name, "") for name in ONLY_SO_COLUMNS]
            for row in so_rows if _text(row.get("КлючСО")) not in linked]
    return list(ONLY_SO_COLUMNS), rows


def only_in_vor_records(vor_rows: list[dict[str, Any]], so_rows: list[dict[str, Any]],
                        links: list[dict[str, Any]] | None = None,
                        name_records: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    """`Только_в_ВОР.pq` записями: две причины одной таблицей.

    «пункт СО не найден» — пара (строка ВОР, номер из `NППРДСО`), для которой в СО
    нет такого пункта; «нет ссылки на СО» — строка ВОР без ссылок. Строки,
    связанные по наименованию, сюда не попадают: они в `Пересечении`, а их ссылка
    на несуществующий номер — в `Ошибках`.
    """
    vor_rows, so_rows = link_table.filtered(vor_rows, so_rows)
    if links is None:
        links = link_table.link_rows(vor_rows, so_rows)
    if name_records is None:
        name_records = name_link.name_match(vor_rows, so_rows, link_table.by_number(vor_rows, so_rows))
    by_name = {_text(record.get("ИдСтроки")) for record in name_records
               if record.get("Статус") == "по наименованию"}
    so_keys = {_text(row.get("КлючСО")) for row in so_rows}
    vor_by_id: dict[str, dict[str, Any]] = {}
    for row in vor_rows:
        vor_by_id.setdefault(_text(row.get("ИдСтроки")), row)

    records: list[dict[str, Any]] = []
    for link in links:
        identifier = _text(link.get("ИдСтроки"))
        if identifier in by_name or _text(link.get("КлючСО")) in so_keys:
            continue
        vor = vor_by_id.get(identifier)
        if vor is None:
            continue  # `JoinKind.Inner` запроса: строки ВОР нет
        record = _only_vor_record(vor, "пункт СО не найден")
        record["NППСО"] = link.get("NПП")
        record["КлючСО"] = link.get("КлючСО")
        records.append(record)
    linked_ids = {_text(link.get("ИдСтроки")) for link in links}
    for vor in vor_rows:
        if _text(vor.get("ИдСтроки")) in linked_ids:
            continue
        records.append(_only_vor_record(vor, "нет ссылки на СО"))
    return records


def only_in_vor(vor_rows: list[dict[str, Any]],
                so_rows: list[dict[str, Any]]) -> tuple[list[str], list[list[Any]]]:
    """`Только_в_ВОР.pq`: записи `only_in_vor_records` колонками листа."""
    records = only_in_vor_records(vor_rows, so_rows)
    return list(ONLY_VOR_COLUMNS), [[record.get(name, "") for name in ONLY_VOR_COLUMNS]
                                    for record in records]


def errors(vor_rows: list[dict[str, Any]],
           so_rows: list[dict[str, Any]]) -> tuple[list[str], list[list[Any]]]:
    """`Ошибки.pq`: все замечания к связи ВОР и СО одной таблицей (12 колонок).

    Блоки запроса: дубли номеров в СО и в ВОР, спорные пары и «много ВОР на одну
    строку СО», строки из `Только_в_ВОР`, предупреждения «связь без даты» и
    «связь по наименованию», подсказка «ссылка, вероятно, сдвинута».
    """
    vor_rows, so_rows = link_table.filtered(vor_rows, so_rows)
    numbered = link_table.by_number(vor_rows, so_rows)
    links = link_table.link_rows(vor_rows, so_rows, numbered)
    names = name_link.name_match(vor_rows, so_rows, numbered)
    pairs = link_table.pair_rows(vor_rows, so_rows)
    disputed = _distinct_pairs(pairs)

    records: list[dict[str, Any]] = []
    records.extend(_duplicate_so(so_rows))
    records.extend(_duplicate_vor(vor_rows))
    records.extend(_disputed(disputed))
    records.extend(_many_vor(disputed))
    records.extend(_no_so(only_in_vor_records(vor_rows, so_rows, links, names), so_rows, names))
    records.extend(_without_date(numbered, vor_rows))
    records.extend(_by_name(names))
    records.extend(_shifted(pairs, so_rows))
    rows = [[record.get(name, "") for name in ERROR_COLUMNS] for record in records]
    rows.sort(key=_errors_order)
    return list(ERROR_COLUMNS), rows


def _duplicate_so(so_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Блок 1: у нескольких строк СО одинаковый номер (одна запись на номер)."""
    groups = _group(so_rows, ("ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "NПП", "КлючСО"))
    records: list[dict[str, Any]] = []
    for rows in groups.values():
        if len(rows) < 2:
            continue
        first = rows[0]
        records.append({
            "ТипПроблемы": "дубль номера в СО", "ШифрПроекта": first.get("ШифрПроекта"),
            "НомИзмПроекта": first.get("НомИзмПроекта"), "ДатаИзм": first.get("ДатаИзм"),
            "NПП": first.get("NПП"), "СтрокСО": len(rows),
            "НаименованиеСО": _text_from(first.get("НаименованиеИТехХар")),
            "КлючСО": first.get("КлючСО"),
            "Пояснение": (f"В СО {len(rows)} строк с номером {_text_from(first.get('NПП'))}. "
                          "Связь с ВОР идёт по номеру на уровне группы, суммы СО не затронуты."),
        })
    return records


def _duplicate_vor(vor_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Блок 2: у нескольких строк ВОР одинаковый номер (одна запись на номер).

    В PQ отбрасываются только `null` (`[NПП] <> null`), а пустая строка после
    `НомераНормализованы` — это уже текст, поэтому группа с пустым номером остаётся.
    """
    groups = _group(vor_rows, ("ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "NПП"))
    records: list[dict[str, Any]] = []
    for rows in groups.values():
        if len(rows) < 2:
            continue
        first = rows[0]
        records.append({
            "ТипПроблемы": "дубль номера в ВОР", "ШифрПроекта": first.get("ШифрПроекта"),
            "НомИзмПроекта": first.get("НомИзмПроекта"), "ДатаИзм": first.get("ДатаИзм"),
            "NПП": first.get("NПП"), "СтрокВОР": len(rows),
            "НаименованиеВОР": _text_from(first.get("НаименованиеРабот")),
            "Пояснение": (f"В ВОР {len(rows)} строк с номером {_text_from(first.get('NПП'))}. "
                          "Связь с СО идёт по ссылке NППРДСО, не по этому номеру."),
        })
    return records


def _distinct_pairs(pairs: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """`Table.Distinct` по 11 полям связи перед блоком 3 (дубли строк СО схлопываются)."""
    seen: set[tuple] = set()
    rows: list[dict[str, Any]] = []
    for pair in pairs:
        tag = tuple(_key_value(pair.get(name)) for name in DISPUTED_FIELDS)
        if tag in seen:
            continue
        seen.add(tag)
        rows.append(pair)
    return rows


def _disputed(pairs: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Блок 3: пары, где связь не однозначна (статусы `СтатусПары` из списка)."""
    records: list[dict[str, Any]] = []
    for pair in pairs:
        status = _text(pair.get("СтатусПары"))
        if status not in DISPUTED_STATUSES:
            continue
        records.append({
            "ТипПроблемы": status, "ШифрПроекта": pair.get("ШифрПроекта"),
            "НомИзмПроекта": pair.get("НомИзмПроекта"), "ДатаИзм": pair.get("ДатаИзм"),
            "NПП": pair.get("NППСО"), "СтрокВОР": pair.get("ВОР_СтрокГруппы"),
            "СтрокСО": pair.get("СО_СтрокГруппы"),
            "НаименованиеВОР": pair.get("НаименованиеРабот"),
            "ОценкаПары": pair.get("ОценкаПары"), "КлючСО": pair.get("КлючСО"),
            "Пояснение": _DISPUTED_TEXT[status],
        })
    return records


def _many_vor(pairs: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Блок 3, вторая часть: на пункт СО ссылается больше строк ВОР, чем в нём строк."""
    groups = _group(pairs, ("ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "NППСО", "КлючСО"))
    records: list[dict[str, Any]] = []
    for rows in groups.values():
        vor_count = max(_int(row.get("ВОР_СтрокГруппы")) for row in rows)
        so_count = max(_int(row.get("СО_СтрокГруппы")) for row in rows)
        if vor_count <= so_count:
            continue
        first = rows[0]
        records.append({
            "ТипПроблемы": "много ВОР на одну строку СО", "ШифрПроекта": first.get("ШифрПроекта"),
            "НомИзмПроекта": first.get("НомИзмПроекта"), "ДатаИзм": first.get("ДатаИзм"),
            "NПП": first.get("NППСО"), "СтрокВОР": vor_count, "СтрокСО": so_count,
            "НаименованиеВОР": _text_from(first.get("НаименованиеРабот")),
            "КлючСО": first.get("КлючСО"),
            "Пояснение": (f"На пункт СО {_text_from(first.get('NППСО'))} ссылаются {vor_count} строк ВОР "
                          f"при {so_count} строк в СО. Суммируйте СО по СО_УчтеноОдинРаз."),
        })
    return records


def _no_so(records: list[dict[str, Any]], so_rows: list[dict[str, Any]] | None = None,
           name_records: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    """Блок 4: строки из `Только_в_ВОР` с пояснением по причине.

    У строки «нет ссылки на СО» в пояснении — подсказка о возможной паре в СО по марке и
    сечению (`name_link.mark_hints`); строки, которые уже связаны по наименованию, без неё.
    Это только текст: связи и суммы не меняются (правило есть только в Python, в `.pq` его нет).
    """
    named = {_text(record.get("ИдСтроки")) for record in name_records or []}
    hints = name_link.mark_hints(
        [record for record in records
         if record.get("Причина") == "нет ссылки на СО" and _text(record.get("ИдСтроки")) not in named],
        so_rows or [])
    out: list[dict[str, Any]] = []
    for record in records:
        reason = record.get("Причина")
        explanation = ("NППРДСО пуст или ссылка не распознана." if reason == "нет ссылки на СО"
                       else "Пункта нет в СО (другая версия СО или опечатка).")
        found = hints.get(record.get("ИдСтроки")) if reason == "нет ссылки на СО" else None
        if found:
            explanation += " " + _mark_hint_text(found)
        out.append({
            "ТипПроблемы": reason, "ШифрПроекта": record.get("ШифрПроекта"),
            "НомИзмПроекта": record.get("НомИзмПроекта"), "ДатаИзм": record.get("ДатаИзм"),
            "NПП": record.get("NППСО"), "НаименованиеВОР": _text_from(record.get("НаименованиеРабот")),
            "КлючСО": record.get("КлючСО"), "Пояснение": explanation,
        })
    return out


# Сколько пунктов СО называть в подсказке «возможная пара в СО».
MARK_HINT_LIMIT = 3


def _mark_hint_text(found: list[tuple[str, str]]) -> str:
    """Текст подсказки: пункты СО с общей маркой (и сечением), не больше `MARK_HINT_LIMIT`."""
    shown = "; ".join(f"п. {number or '—'} «{name[:80]}»" for number, name in found[:MARK_HINT_LIMIT])
    more = len(found) - MARK_HINT_LIMIT
    tail = f" и ещё {more}" if more > 0 else ""
    return (f"Возможная пара в СО по марке и сечению: {shown}{tail}. Это подсказка, проверьте: "
            "связь и суммы не менялись, ссылку при необходимости укажите в ВОР.")


def _without_date(numbered: list[dict[str, Any]],
                  vor_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Блок 5: пункт СО найден только без учёта даты изменения.

    До `WITHOUT_DATE_LIMIT` таких пунктов на пару дат (ВОР, СО) — запись на пункт;
    больше — одна запись на пару дат с первыми номерами (даты разошлись по всему
    комплекту, построчные записи только шумят).
    """
    vor_by_id: dict[str, dict[str, Any]] = {}
    for row in vor_rows:
        vor_by_id.setdefault(_text(row.get("ИдСтроки")), row)
    groups: dict[tuple, dict[str, Any]] = {}
    for link in numbered:
        if _int(link.get("СвязьБезДаты")) != 1:
            continue
        identifier = _text(link.get("ИдСтроки"))
        vor = vor_by_id.get(identifier)
        if vor is None:
            continue  # `JoinKind.Inner` запроса: строки ВОР нет
        key = _row_key(link, ("ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "NПП", "КлючСО", "ДатаСО"))
        entry = groups.setdefault(key, {"ids": [], "name": None, "link": link,
                                        "dates": _row_key(link, ("ШифрПроекта", "НомИзмПроекта",
                                                                 "ДатаИзм", "ДатаСО"))})
        if identifier not in entry["ids"]:
            entry["ids"].append(identifier)
        if entry["name"] is None:
            entry["name"] = vor.get("НаименованиеРабот")
    per_dates: dict[tuple, int] = {}
    for entry in groups.values():
        pair = entry["dates"]
        per_dates[pair] = per_dates.get(pair, 0) + 1

    records: list[dict[str, Any]] = []
    for entry in groups.values():
        if per_dates[entry["dates"]] > WITHOUT_DATE_LIMIT:
            continue
        link = entry["link"]
        records.append({
            "ТипПроблемы": "связь без даты", "ШифрПроекта": link.get("ШифрПроекта"),
            "НомИзмПроекта": link.get("НомИзмПроекта"), "ДатаИзм": link.get("ДатаИзм"),
            "NПП": _text_from(link.get("NПП")), "СтрокВОР": len(entry["ids"]),
            "НаименованиеВОР": _text_from(entry["name"]), "КлючСО": link.get("КлючСО"),
            "Пояснение": (f"Предупреждение: пункт {_text_from(link.get('NПП'))} найден в СО только без "
                          f"учёта даты изменения (дата в ВОР {_date_text(link.get('ДатаИзм'))}, "
                          f"в СО {_date_text(link.get('ДатаСО'))}). Проверьте, что это одна версия документов."),
        })
    collapsed: dict[tuple, dict[str, Any]] = {}
    for entry in groups.values():
        if per_dates[entry["dates"]] <= WITHOUT_DATE_LIMIT:
            continue
        item = collapsed.setdefault(entry["dates"], {"count": 0, "vor": 0, "numbers": [],
                                                     "name": None, "link": entry["link"]})
        item["count"] += 1
        item["vor"] += len(entry["ids"])
        item["numbers"].append(_text_from(entry["link"].get("NПП")))
        if item["name"] is None:
            item["name"] = entry["name"]
    for item in collapsed.values():
        numbers = sorted(item["numbers"])
        link = item["link"]
        records.append({
            "ТипПроблемы": "связь без даты", "ШифрПроекта": link.get("ШифрПроекта"),
            "НомИзмПроекта": link.get("НомИзмПроекта"), "ДатаИзм": link.get("ДатаИзм"),
            "NПП": numbers[0], "СтрокВОР": item["vor"], "СтрокСО": item["count"],
            "НаименованиеВОР": _text_from(item["name"]),
            "Пояснение": (f"Предупреждение: для {item['count']} пунктов СО связь найдена только без учёта "
                          f"даты изменения (дата в ВОР {_date_text(link.get('ДатаИзм'))}, "
                          f"в СО {_date_text(link.get('ДатаСО'))}). Первые номера: "
                          f"{', '.join(numbers[:5])}. Скорее всего, версии документов разошлись "
                          "по всему комплекту: проверьте штампы."),
        })
    return records


def _by_name(names: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Блок 6: пары «по наименованию» и неоднозначные совпадения (предупреждения)."""
    records: list[dict[str, Any]] = []
    for record in names:
        status = record.get("Статус")
        if status == "по наименованию":
            problem = "связь по наименованию"
            explanation = (f"Предупреждение: пункт ВОР {_text_from(record.get('NПП'))} и пункт СО "
                           f"{_text_from(record.get('NППСО'))} не связаны по номеру, но совпадают "
                           "по наименованию; пара учтена в Пересечении. Проверьте, что это один "
                           "и тот же пункт.")
        elif status == "неоднозначно":
            problem = "связь по наименованию неоднозначна"
            count = _int(record.get("СтрокСО"))
            tail = ("Если это сводная строка «в том числе», связь ожидаема; иначе проверьте."
                    if count > WITHOUT_DATE_LIMIT else "Проверьте, какой из них нужен.")
            explanation = (f"Предупреждение: пункт ВОР {_text_from(record.get('NПП'))} не связан "
                           f"по номеру, но по наименованию подходят пункты СО, всего {count}: "
                           f"{_text(record.get('Номера'))}" + (" и др." if count > WITHOUT_DATE_LIMIT else "")
                           + f". {tail}")
        else:
            continue
        records.append({
            "ТипПроблемы": problem, "ШифрПроекта": record.get("ШифрПроекта"),
            "НомИзмПроекта": record.get("НомИзмПроекта"), "ДатаИзм": record.get("ДатаИзм"),
            "NПП": record.get("NПП"), "СтрокВОР": 1, "СтрокСО": record.get("СтрокСО"),
            "НаименованиеВОР": _text_from(record.get("НаименованиеВОР")),
            "НаименованиеСО": _text_from(record.get("НаименованиеСО")),
            "КлючСО": record.get("КлючСО"), "Пояснение": explanation,
        })
    return records


def _shifted(pairs: list[dict[str, Any]], so_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Блок 7: подсказка «ссылка, вероятно, сдвинута» (правило — `name_link.shift_hints`)."""
    hints = name_link.shift_hints(pairs, so_rows)
    if not hints:
        return []
    vor_first: dict[str, dict[str, Any]] = {}
    for pair in pairs:
        vor_first.setdefault(_text(pair.get("ИдСтроки")), pair)
    so_by_id: dict[tuple, dict[str, Any]] = {}
    for row in so_rows:
        so_by_id.setdefault(_so_id(row), row)
    records: list[dict[str, Any]] = []
    for hint in hints:
        vor = vor_first.get(_text(hint.get("ИдСтроки")))
        so = so_by_id.get((_text(hint.get("СО_ИмяФайла")), _int(hint.get("СО_Таблица")),
                           _int(hint.get("СО_Строка"))))
        if vor is None or so is None:
            continue
        records.append({
            "ТипПроблемы": "ссылка, вероятно, сдвинута", "ШифрПроекта": vor.get("ШифрПроекта"),
            "НомИзмПроекта": vor.get("НомИзмПроекта"), "ДатаИзм": vor.get("ДатаИзм"),
            "NПП": _text_from(vor.get("NПП")), "СтрокВОР": 1, "СтрокСО": 1,
            "НаименованиеВОР": _text_from(vor.get("НаименованиеРабот")),
            "НаименованиеСО": _text_from(so.get("НаименованиеИТехХар")), "КлючСО": so.get("КлючСО"),
            "Пояснение": (f"Предупреждение: ссылка ВОР, вероятно, сдвинута. Пункт ВОР "
                          f"{_text_from(vor.get('NПП'))} ссылается на пункт СО {_text(hint.get('Ссылки'))}"
                          f", но наименование не совпадает; по наименованию подходит пункт СО "
                          f"{_text_from(hint.get('NППСО'))}. Связи и суммы не менялись, проверьте "
                          "и исправьте ссылку в ВОР."),
        })
    return records


# Пояснения блока 3 запроса `Ошибки.pq` — по одному на статус пары.
_DISPUTED_TEXT = {
    "дубль в СО": "В СО все строки пункта одинаковы, различить нечем. Суммы не затронуты.",
    "ВОР без доли": ("Объём СО этого пункта отдан другой строке ВОР (более подходящее наименование "
                     "или числа не совпали); у этой строки доля СО 0, проверьте ссылку."),
    "доля по КолВо": "Объём строки СО поделён между строками ВОР пропорционально их КолВо (единицы равны).",
    "проверить вручную": ("На строку СО подходят несколько строк ВОР в той же единице, но их объёмы "
                          "не сходятся с СО (ни деление, ни операции): объём отдан первой, проверьте."),
    "единицы разные": ("Единицы ВОР и СО разные, объёмы сравнить нельзя: объём СО учтён у первой строки ВОР."),
    "нет аналога (другая единица)": ("У строки ВОР другая единица, чем у строки СО (например, штуки и метры): "
                                     "аналога в СО нет, объём СО ей не достаётся, в сводной пусто."),
    "числа не совпали": ("Числа из наименования СО не найдены ни в одной строке ВОР, "
                         "пара подобрана без проверки чисел."),
    "нечётко": "Пара найдена по части слов, проверьте.",
    "по остатку": "Пара поставлена на оставшуюся строку СО без отличительных слов, проверьте.",
}

BUILDERS = {"crossing": crossing, "only_so": only_in_so, "only_vor": only_in_vor, "errors": errors}


def _only_vor_record(vor_row: dict[str, Any], reason: str) -> dict[str, Any]:
    """Запись `Только_в_ВОР`: поля строки ВОР плюс причина и пустые `NППСО`/`КлючСО`."""
    record: dict[str, Any] = {name: vor_row.get(name, "") for name in link_table.VOR_FIELDS}
    record["ИдСтроки"] = vor_row.get("ИдСтроки")
    record["Причина"] = reason
    record["NППСО"] = None
    record["КлючСО"] = None
    return record


def _link_key(link: dict[str, Any]) -> tuple:
    """Ключ группы `Ссылки` в `Пересечении`: `КлючСО|Шифр|НомИзм|Дата|NПП`."""
    return (_text(link.get("КлючСО")), _key_value(link.get("ШифрПроекта")),
            _key_value(link.get("НомИзмПроекта")), _key_value(link.get("ДатаИзм")),
            _text(link.get("NПП")))


def _link_text(group: list[dict[str, Any]]) -> str:
    """Столбец `Связь`: как связана строка ВОР с пунктом СО."""
    if any(_int(row.get("СвязьПоИмени")) == 1 for row in group):
        numbers: list[str] = []
        for row in group:
            number = _text(row.get("NППВОР"))
            if number and number not in numbers:
                numbers.append(number)
        return "по наименованию, ВОР " + ", ".join(numbers)
    if any(_int(row.get("СвязьБезДаты")) == 1 for row in group):
        return "без даты"
    return "по номеру"


def _group(rows: list[dict[str, Any]], names: tuple[str, ...]) -> dict[tuple, list[dict[str, Any]]]:
    """`Table.Group` по указанным полям: группы в порядке первого появления."""
    groups: dict[tuple, list[dict[str, Any]]] = {}
    for row in rows:
        groups.setdefault(_row_key(row, names), []).append(row)
    return groups


def _row_key(row: dict[str, Any], names: tuple[str, ...]) -> tuple:
    return tuple(_key_value(row.get(name)) for name in names)


def _so_id(row: dict[str, Any]) -> tuple:
    """Строка СО: файл, таблица, номер строки."""
    return (_text(row.get("ИмяФайла")), _int(row.get("Таблица")), _int(row.get("Строка")))


def _distinct(rows: list[dict[str, Any]], name: str) -> int:
    """`List.Count(List.Distinct([name]))` — различных значений в группе."""
    values: list[str] = []
    for row in rows:
        value = _text(row.get(name))
        if value not in values:
            values.append(value)
    return len(values)


def _errors_order(row: list[Any]) -> tuple:
    """Порядок листа: `ТипПроблемы`, затем `NПП` (в PQ — текстом, культуро-зависимо)."""
    problem = _text(row[ERROR_COLUMNS.index("ТипПроблемы")]).casefold()
    number = _text(row[ERROR_COLUMNS.index("NПП")])
    return (problem, number.casefold(), number)


def _date_text(value: Any) -> str:
    """`Date.ToText(д, "dd.MM.yyyy")`; пустая дата — «не указана»."""
    iso = common.excel_date(value)
    if not iso:
        return "не указана"
    year, month, day = iso.split("-")
    return f"{day}.{month}.{year}"


def _text(value: Any) -> str:
    return "" if value is None else str(value)


def _text_from(value: Any) -> str:
    """`Text.From` запросов: пусто — "", целое число — без хвоста «.0»."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _int(value: Any) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return 0


def _key_value(value: Any) -> str:
    """Значение для группировки: целое без «.0», пусто — пустая строка."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)




