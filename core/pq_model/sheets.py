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

import re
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


def build(kind: str, connection: Any, file_ids: list[int],
          so_history: list[dict[str, Any]] | None = None) -> tuple[list[str], list[list[Any]]]:
    """Колонки листа и его строки для указанных документов комплекта.

    `so_history` — строки СО предыдущего изменения: принимает только `errors_ranked`
    (причина группового сдвига ссылок, в. 13), остальные листы его не знают.
    """
    try:
        builder = BUILDERS[kind]
    except KeyError:
        raise ValueError(f"неизвестный лист: {kind} (есть: {', '.join(sorted(BUILDERS))})") from None
    vor_rows, so_rows = link_table.documents(connection, file_ids)
    if kind == "errors_ranked":
        return errors_ranked(vor_rows, so_rows, so_history)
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
    records = _collapse(_error_records(vor_rows, so_rows), vor_rows, so_rows)
    rows = [[record.get(name, "") for name in ERROR_COLUMNS] for record in records]
    rows.sort(key=_errors_order)
    return list(ERROR_COLUMNS), rows


# Важность замечания (только Python, в `.pq` её нет): колонка `Важность` листа `Ошибки` книг
# продукта. «исправить» — ошибка данных документа; «проверить» — пара или связь под вопросом;
# «справочно» — следствие того, как составлен ВОР (суммы и связь от этого не страдают).
IMPORTANCE_FIX, IMPORTANCE_CHECK, IMPORTANCE_INFO = "исправить", "проверить", "справочно"
IMPORTANCE_ORDER = (IMPORTANCE_FIX, IMPORTANCE_CHECK, IMPORTANCE_INFO)
IMPORTANCE_BY_TYPE = {
    "пункт СО не найден": IMPORTANCE_FIX, "дубль номера в ВОР": IMPORTANCE_FIX,
    "дубль номера в СО": IMPORTANCE_FIX, "ссылка, вероятно, сдвинута": IMPORTANCE_FIX,
    "проверить вручную": IMPORTANCE_FIX, "числа не совпали": IMPORTANCE_FIX,
    "групповой сдвиг ссылок": IMPORTANCE_FIX,
    "связь по наименованию": IMPORTANCE_CHECK, "связь по наименованию неоднозначна": IMPORTANCE_CHECK,
    "нечётко": IMPORTANCE_CHECK, "по остатку": IMPORTANCE_CHECK, "связь без даты": IMPORTANCE_CHECK,
    "доля по КолВо": IMPORTANCE_CHECK, "нет ссылки на СО": IMPORTANCE_CHECK,
    "работа без ссылки": IMPORTANCE_INFO,
    "много ВОР на одну строку СО": IMPORTANCE_INFO, "нет аналога (другая единица)": IMPORTANCE_INFO,
    "ВОР без доли": IMPORTANCE_INFO, "единицы разные": IMPORTANCE_INFO, "дубль в СО": IMPORTANCE_INFO,
}
# Книги продукта: `ERROR_COLUMNS` стенда PQ плюс `Важность`.
ERROR_BOOK_COLUMNS = ERROR_COLUMNS + ("Важность",)

# Работы, для которых строк СО обычно нет (решение владельца 06.12, каталог — `docs/error_reasons.md`):
# демонтаж, измерения, земляные работы, погрузка, пробивка. Совпадение — по началу слова
# наименования ВОР, регистр и «ё» не важны. «Грунтовка» и «грунтование» — отделочные работы
# (материал в СО обычно есть), поэтому исключены.
WORK_WITHOUT_SO = ("демонтаж", "измерени", "грунт", "погруз", "пробивк")
WORK_WITHOUT_SO_SKIP = ("грунтовк", "грунтован")
# Текст пояснения и свёртки для типа `работа без ссылки`.
WORK_WITHOUT_SO_TEXT = ("работа, для которой строк СО обычно нет (демонтаж, измерения, земляные работы, "
                        "погрузка, пробивка)")


def work_without_so(name: Any) -> bool:
    """Наименование ВОР — работа, для которой строк СО обычно нет (`WORK_WITHOUT_SO`)."""
    text = _text(name).casefold().replace("ё", "е")
    words = re.findall(r"[a-zа-я0-9]+", text)
    if any(word.startswith(stem) for word in words for stem in WORK_WITHOUT_SO_SKIP):
        return False
    return any(word.startswith(stem) for word in words for stem in WORK_WITHOUT_SO)


def reference_work_records(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Строки «нет ссылки на СО», где работа есть в словаре, — тип `работа без ссылки`.

    Правило только Python (в `.pq` его нет, поэтому стендовая `errors` не меняется): такую
    работу в СО обычно не включают, замечание справочное. Строка с подсказкой пары по марке
    остаётся «нет ссылки на СО» — подсказка важнее словаря.
    """
    out: list[dict[str, Any]] = []
    for record in records:
        if (record.get("ТипПроблемы") == "нет ссылки на СО"
                and "Возможная пара" not in _text(record.get("Пояснение"))
                and work_without_so(record.get("НаименованиеВОР"))):
            record = dict(record, ТипПроблемы="работа без ссылки",
                          Пояснение=WORK_WITHOUT_SO_TEXT[:1].upper() + WORK_WITHOUT_SO_TEXT[1:] +
                          ": проверьте, если СО эту работу содержит.")
        out.append(record)
    return out


def importance(problem: Any) -> str:
    """Важность замечания по типу; неизвестный тип — «проверить» (не прячем его в справочные)."""
    return IMPORTANCE_BY_TYPE.get(_text(problem), IMPORTANCE_CHECK)


def errors_ranked(vor_rows: list[dict[str, Any]],
                  so_rows: list[dict[str, Any]],
                  so_history: list[dict[str, Any]] | None = None) -> tuple[list[str], list[list[Any]]]:
    """Лист `Ошибки` книг продукта: `errors` плюс колонка `Важность`, порядок — по важности.

    Внутри важности порядок прежний: тип, затем `NПП`. Стенд PQ колонку не знает и берёт `errors`.
    Записи листа сведены сильнее, чем у `errors` (`_sheet_records`): одна запись на пункт СО
    с самой важной причиной, справочные причины — одной записью на тип, объёмы у «проверить вручную».
    `so_history` — строки СО предыдущего изменения (Изм.N-1): по ним `_shift_cause` определяет
    причину группового сдвига ссылок.
    """
    vor_rows, so_rows = link_table.filtered(vor_rows, so_rows)
    records, pairs = _prepared(vor_rows, so_rows)
    records = reference_work_records(records)
    shown = _sheet_records(records, pairs, vor_rows, so_rows, so_history)
    ranked = [[record.get(name, "") for name in ERROR_COLUMNS] + [_record_importance(record)]
              for record in shown]
    ranked.sort(key=lambda row: (IMPORTANCE_ORDER.index(row[-1]),) + _errors_order(row))
    return list(ERROR_BOOK_COLUMNS), ranked


def _record_importance(record: dict[str, Any]) -> str:
    """Важность записи: своя (`Важность` в записи) или по типу замечания."""
    return _text(record.get("Важность")) or importance(record.get("ТипПроблемы"))


def _prepared(vor_rows: list[dict[str, Any]],
              so_rows: list[dict[str, Any]]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Замечания построчно и строки связи, по которым они посчитаны (вход после `filtered`)."""
    pairs = link_table.pair_rows(vor_rows, so_rows)
    return _error_records(vor_rows, so_rows, pairs), pairs


def _error_records(vor_rows: list[dict[str, Any]], so_rows: list[dict[str, Any]],
                   pairs: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    """Все замечания построчно (входные данные уже прошли `link_table.filtered`)."""
    numbered = link_table.by_number(vor_rows, so_rows)
    links = link_table.link_rows(vor_rows, so_rows, numbered)
    names = name_link.name_match(vor_rows, so_rows, numbered)
    if pairs is None:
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
    return records


# Сворачивание однотипных замечаний (правило есть только в Python, в `.pq` его нет): тип
# замечания, который в документе повторяется на большую часть строк, показывается одной
# записью со счётчиком. Основа счёта — строки ВОР (`"vor"`) или пункты СО (`"so"`).
COLLAPSE_BASIS = {
    "нет ссылки на СО": "vor", "работа без ссылки": "vor",
    "нет аналога (другая единица)": "vor", "ВОР без доли": "vor",
    "единицы разные": "vor", "дубль в СО": "vor", "доля по КолВо": "vor",
    "много ВОР на одну строку СО": "so", "дубль номера в СО": "so",
}
COLLAPSE_MIN = 5       # свёртка, если замечаний этого типа больше пяти…
COLLAPSE_SHARE = 0.3   # …и их больше 30% строк ВОР (пунктов СО) документа
COLLAPSE_NUMBERS = 10  # сколько номеров назвать в свёрнутой записи

_COLLAPSE_TEXT = {
    "нет ссылки на СО": ("{n} из {total} строк ВОР без ссылки на СО (в колонке со ссылкой на СО "
                         "пусто или ссылка не распознана); построчно не показаны, строки с подсказкой пары по марке "
                         "вынесены отдельно."),
    "работа без ссылки": ("работы, для которых строк СО обычно нет (демонтаж, измерения, земляные работы, "
                          "погрузка, пробивка): {n} из {total} строк ВОР; суммы и связь не затронуты."),
    "много ВОР на одну строку СО": ("На {n} из {total} пунктов СО ссылается больше строк ВОР, чем в них "
                                    "строк СО. Суммируйте СО по СО_УчтеноОдинРаз."),
    "дубль номера в СО": ("В СО повторяются {n} из {total} номеров пунктов. Связь с ВОР идёт по "
                          "номеру на уровне группы, суммы СО не затронуты."),
    "дубль номера в ВОР": ("Повторяются {n} номеров ВОР (строк ВОР в документе: {total}), например "
                           "«Наземная» и «Подземная часть»; ссылки на СО у этих строк указаны, связь идёт по ним."),
}


def _document_key(record: dict[str, Any]) -> tuple:
    return _row_key(record, ("ШифрПроекта", "НомИзмПроекта", "ДатаИзм"))


def _collapse(records: list[dict[str, Any]], vor_rows: list[dict[str, Any]],
              so_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Свернуть однотипные замечания документа в одну запись (порог `COLLAPSE_MIN`/`COLLAPSE_SHARE`).

    Основа процента — различные строки ВОР или пункты СО того же документа (шифр, изменение,
    дата). Строки «нет ссылки на СО» с подсказкой пары по марке остаются построчно.
    """
    vor_total, so_total = _document_totals(vor_rows, so_rows)

    groups: dict[tuple, list[dict[str, Any]]] = {}
    for record in records:
        problem = _text(record.get("ТипПроблемы"))
        if problem not in COLLAPSE_BASIS or "Возможная пара" in _text(record.get("Пояснение")):
            continue
        groups.setdefault((_document_key(record), problem), []).append(record)

    folded: set[int] = set()
    summary_records: list[dict[str, Any]] = []
    for (document, problem), group in groups.items():
        basis = COLLAPSE_BASIS[problem]
        total = len((vor_total if basis == "vor" else so_total).get(document, ()))
        if len(group) <= COLLAPSE_MIN or len(group) <= COLLAPSE_SHARE * total:
            continue
        folded.update(id(record) for record in group)
        summary_records.append(_collapsed_record(problem, group, total, basis))
    kept = [record for record in records if id(record) not in folded]
    return kept + summary_records


def _document_totals(vor_rows: list[dict[str, Any]],
                     so_rows: list[dict[str, Any]]) -> tuple[dict[tuple, set[str]], dict[tuple, set[str]]]:
    """Строки ВОР и пункты СО по документам (шифр, изменение, дата) — основа процентов свёртки."""
    vor_total: dict[tuple, set[str]] = {}
    for row in vor_rows:
        vor_total.setdefault(_document_key(row), set()).add(_text(row.get("ИдСтроки")))
    so_total: dict[tuple, set[str]] = {}
    for row in so_rows:
        so_total.setdefault(_document_key(row), set()).add(_text(row.get("КлючСО")))
    return vor_total, so_total


def _natural_key(number: str) -> list[tuple]:
    """Порядок номеров пунктов: 2, 10, 10.1 (числа — по значению)."""
    return [(0, int(part), "") if part.isdigit() else (1, 0, part.casefold())
            for part in re.split(r"(\d+)", number) if part]


def _collapsed_record(problem: str, group: list[dict[str, Any]], total: int, basis: str) -> dict[str, Any]:
    first = group[0]
    count = len(group)
    numbers = [number for number in (_text_from(record.get("NПП")) for record in group) if number]
    numbers.sort(key=_natural_key)
    shown = ", ".join(numbers[:COLLAPSE_NUMBERS])
    more = len(numbers) - COLLAPSE_NUMBERS
    template = _COLLAPSE_TEXT.get(problem) or (
        "{n} из {total} строк ВОР: " + _DISPUTED_TEXT.get(problem, ""))
    text = "Свёрнуто: " + template.format(n=count, total=total)
    if shown:
        text += f" Номера: {shown}" + (f" и ещё {more}." if more > 0 else ".")
    vor_count = sum(_int(record.get("СтрокВОР")) for record in group)
    so_count = sum(_int(record.get("СтрокСО")) for record in group)
    record = {
        "ТипПроблемы": problem, "ШифрПроекта": first.get("ШифрПроекта"),
        "НомИзмПроекта": first.get("НомИзмПроекта"), "ДатаИзм": first.get("ДатаИзм"),
        "NПП": numbers[0] if numbers else "",
        "СтрокВОР": vor_count or (count if basis == "vor" else ""),
        "СтрокСО": so_count or "",
        "НаименованиеВОР": f"Свёрнуто замечаний: {count}",
        "Пояснение": text,
    }
    if first.get("Важность"):
        record["Важность"] = first["Важность"]
    return record


_TYPE_ORDER = {problem: index for index, problem in enumerate(IMPORTANCE_BY_TYPE)}
# Одинаковые записи одного типа по одному пункту СО (пояснение у них общее) сводятся в одну.
_SAME_TYPE_MERGED = frozenset(DISPUTED_STATUSES)


def _sheet_records(records: list[dict[str, Any]], pairs: list[dict[str, Any]],
                   vor_rows: list[dict[str, Any]], so_rows: list[dict[str, Any]],
                   so_history: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    """Записи листа `Ошибки` книг продукта: замечания, сведённые так, чтобы лист можно было прочесть.

    1. «проверить вручную» получает объёмы ВОР и СО и разницу (`_volume_notes`);
    2. по пункту СО, где есть «исправить» или «проверить», остаётся одна запись с самой важной
       причиной, остальные причины перечислены в её пояснении (`_merge_by_point`);
    3. типы по порогу «больше 5 и больше 30%» сворачиваются (`_collapse`);
    4. справочные записи одного типа — всегда одна запись на документ (`_collapse_info`).
    Связи и суммы не меняются; счётчики `Сводки` и «Заключение» считаются по `records`.
    `so_history` — строки СО предыдущего изменения: только для причины группового сдвига.
    """
    merged = _merge_by_point(_group_shifts(_volume_notes(records, pairs), pairs, so_rows, so_history))
    return _collapse_info(_collapse(merged, vor_rows, so_rows), vor_rows, so_rows)


def _amount(value: Any) -> float | None:
    """Число из ячейки количества; не число — `None`."""
    try:
        return float(_text(value).replace("\xa0", "").replace(" ", "").replace(",", "."))
    except ValueError:
        return None


def _number_text(value: float) -> str:
    value = round(value, 6)
    if value == int(value):
        return str(int(value))
    return f"{value:.4f}".rstrip("0").rstrip(".")


def _sum_text(values: list[float]) -> str:
    """«113+36=149» (до шести слагаемых) или просто число."""
    total = _number_text(sum(values))
    if len(values) == 1:
        return total
    if len(values) > 6:
        return f"{total} ({len(values)} строк)"
    return "+".join(_number_text(value) for value in values) + "=" + total


def _volume_text(group: list[dict[str, Any]]) -> str:
    """«Объёмы: ВОР 113+36=149 м², СО 153 м²; ВОР меньше СО на 4.» по строкам связи одного пункта СО."""
    vor: dict[str, tuple[float | None, str]] = {}
    so: dict[tuple, tuple[float | None, str]] = {}
    for pair in group:
        vor.setdefault(_text(pair.get("ИдСтроки")), (_amount(pair.get("КолВо")), _text(pair.get("ЕдИзм"))))
        so.setdefault((_text(pair.get("СО_ИмяФайла")), _int(pair.get("СО_Таблица")), _int(pair.get("СО_Строка"))),
                      (_amount(pair.get("СО_КолВо")), _text(pair.get("СО_ЕдИзм"))))
    if not vor or not so or any(value is None for value, _unit in list(vor.values()) + list(so.values())):
        return ""
    vor_values = [value for value, _unit in vor.values()]
    so_values = [value for value, _unit in so.values()]
    vor_unit = " / ".join(dict.fromkeys(unit for _value, unit in vor.values() if unit))
    so_unit = " / ".join(dict.fromkeys(unit for _value, unit in so.values() if unit))
    difference = round(sum(vor_values) - sum(so_values), 6)
    if difference == 0:
        result = "объёмы равны"
    else:
        result = f"ВОР {'больше' if difference > 0 else 'меньше'} СО на {_number_text(abs(difference))}"
    return (f"Объёмы: ВОР {_sum_text(vor_values)} {vor_unit}".rstrip() +
            f", СО {_sum_text(so_values)} {so_unit}".rstrip() + f"; {result}.")


def _volume_notes(records: list[dict[str, Any]], pairs: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """«проверить вручную»: к пояснению добавляются числа ВОР и СО пункта и их разница."""
    by_key: dict[str, list[dict[str, Any]]] = {}
    for pair in pairs:
        by_key.setdefault(_text(pair.get("КлючСО")), []).append(pair)
    out: list[dict[str, Any]] = []
    for record in records:
        if record.get("ТипПроблемы") == "проверить вручную":
            note = _volume_text(by_key.get(_text(record.get("КлючСО")), []))
            if note:
                record = dict(record, Пояснение=f"{_text(record.get('Пояснение'))} {note}")
        out.append(record)
    return out


# Групповой сдвиг ссылок (только Python): если у многих пунктов сумма ВОР по пункту n равна сумме
# СО по пункту n+d (при этом n и n+d различаются), замечания этих пунктов — один сдвиг нумерации.
SHIFT_TYPE = "групповой сдвиг ссылок"
SHIFT_MIN_POINTS = 5           # не меньше стольких совпавших пунктов
SHIFT_MAX = 3                  # проверяем сдвиги от -3 до +3
SHIFT_SHARE = 0.5              # и не меньше половины расхождений объёмов между первым и последним из них
SHIFT_ABSORBED = ("проверить вручную", "ссылка, вероятно, сдвинута")

# Причина сдвига по сравнению с СО предыдущего изменения (решение владельца 03.12,
# `docs/error_reasons.md` §3.1; в. 13): названия пунктов n в СО Изм.N-1 против пунктов n+d
# текущей СО. Тексты — только Python (на лист `Ошибки` книг продукта), стенда PQ не меняют.
SHIFT_CAUSE_NEUTRAL = (
    "Возможная причина: в СО вставлен или удалён пункт, а ссылки в ВОР остались прежними, "
    "или ВОР составлен по другой редакции СО. Проверьте и исправьте ссылки в ВОР либо сверьте СО "
    "с актуальной редакцией.")
SHIFT_CAUSE_PREVIOUS = (
    "Ссылки остались с прошлой редакции СО: названия {matched} из {checked} сдвинутых пунктов "
    "совпадают с пунктами тех же номеров в СО предыдущего изменения ({label}) — ВОР, вероятно, "
    "составлен по предыдущей редакции СО; проверьте, какая редакция актуальна, и исправьте ссылки в ВОР.")
SHIFT_CAUSE_INSERTED = (
    "В СО вставили или удалили пункт: названия сдвинутых пунктов совпали с СО предыдущего изменения "
    "({label}) у {matched} из {checked} (меньше половины); наименования ВОР совпадают с текущей СО на новых "
    "номерах у {vor_matched} из {vor_checked} строк — ссылки в ВОР остались прежними, проверьте и исправьте их.")


def _shift_sums(pairs: list[dict[str, Any]],
                so_rows: list[dict[str, Any]]) -> tuple[dict, dict]:
    """Суммы ВОР и СО по целым номерам пунктов: {(шифр, изм): {n: (сумма, единица)}}."""
    def collect(items: list[tuple[tuple, int, str, float | None]]) -> dict:
        sums: dict[tuple, dict[int, list]] = {}
        for doc, number, unit, value in items:
            slot = sums.setdefault(doc, {}).setdefault(number, [0.0, set(), False])
            if value is None:
                slot[2] = True
            else:
                slot[0] += value
            slot[1].add(unit)
        return {doc: {n: (slot[0], next(iter(slot[1])))
                      for n, slot in points.items() if not slot[2] and len(slot[1]) == 1}
                for doc, points in sums.items()}

    vor_items: list[tuple[tuple, int, str, float | None]] = []
    seen: set[tuple] = set()
    for pair in pairs:
        number = _text_from(pair.get("NППСО"))
        tag = (_text(pair.get("ИдСтроки")), number)
        if not number.isdigit() or tag in seen:
            continue
        seen.add(tag)
        vor_items.append((_row_key(pair, ("ШифрПроекта", "НомИзмПроекта")), int(number),
                          _text(pair.get("ЕдИзм")).strip().casefold(), _amount(pair.get("КолВо"))))
    so_items: list[tuple[tuple, int, str, float | None]] = []
    seen_so: set[tuple] = set()
    for row in so_rows:
        number = _text_from(row.get("NПП"))
        if not number.isdigit() or _so_id(row) in seen_so:
            continue
        seen_so.add(_so_id(row))
        so_items.append((_row_key(row, ("ШифрПроекта", "НомИзмПроекта")), int(number),
                         _text(row.get("ЕдИзм")).strip().casefold(), _amount(row.get("КолВо"))))
    return collect(vor_items), collect(so_items)


def _find_shifts(vor: dict[int, tuple[float, str]], so: dict[int, tuple[float, str]]) -> tuple[int, list[int]] | None:
    """Сдвиг d и пункты n, у которых ВОР(n) = СО(n+d) (а ВОР(n) ≠ СО(n)); `None`, если сдвига нет."""
    def same(a: tuple[float, str], b: tuple[float, str]) -> bool:
        return a[1] == b[1] and abs(a[0] - b[0]) < 1e-6

    mismatched = [n for n, value in vor.items() if n not in so or not same(value, so[n])]
    best: tuple[int, list[int]] | None = None
    for d in [step for size in range(1, SHIFT_MAX + 1) for step in (size, -size)]:
        hits = sorted(n for n in mismatched if vor[n][0] > 0 and n + d in so and same(vor[n], so[n + d]))
        if len(hits) < SHIFT_MIN_POINTS:
            continue
        inside = [n for n in mismatched if hits[0] <= n <= hits[-1]]  # расхождения в зоне сдвига
        if len(hits) >= SHIFT_SHARE * len(inside) and (best is None or len(hits) > len(best[1])):
            best = (d, hits)
    if best is None:
        return None
    # Сдвиг мог начаться раньше: пункт, совпавший и без сдвига (например, 1 шт. = 1 шт.), тоже
    # совпадает со сдвигом — продлеваем диапазон назад, пока ВОР(n) = СО(n+d).
    step, hits = best
    first = hits[0] - 1
    while first in vor and vor[first][0] > 0 and first + step in so and same(vor[first], so[first + step]):
        hits.insert(0, first)
        first -= 1
    return step, hits


def _name_key(value: Any) -> str:
    """Название пункта для сравнения редакций: регистр, «ё» и пробелы не важны."""
    return " ".join(_text(value).casefold().replace("ё", "е").split())


def _point_names(rows: list[dict[str, Any]],
                 document: tuple | None = None) -> dict[str, set[str]]:
    """Названия пунктов СО по номеру (`_name_key`); `document` — только строки этого документа."""
    names: dict[str, set[str]] = {}
    for row in rows:
        if document is not None and _row_key(row, ("ШифрПроекта", "НомИзмПроекта")) != document:
            continue
        number = _text_from(row.get("NПП")).strip()
        name = _name_key(row.get("НаименованиеИТехХар"))
        if number and name:
            names.setdefault(number, set()).add(name)
    return names


def _point_words(rows: list[dict[str, Any]],
                 document: tuple | None = None) -> dict[str, list[list[str]]]:
    """Слова наименований пунктов СО (`name_link.words`) по номеру — для проверки строк ВОР."""
    words: dict[str, list[list[str]]] = {}
    for row in rows:
        if document is not None and _row_key(row, ("ШифрПроекта", "НомИзмПроекта")) != document:
            continue
        number = _text_from(row.get("NПП")).strip()
        item = name_link.words(row.get("НаименованиеИТехХар"))
        if number and item:
            words.setdefault(number, []).append(item)
    return words


def _vor_shift_matches(step: int, hits: list[int], document: tuple,
                       pairs: list[dict[str, Any]],
                       so_rows: list[dict[str, Any]]) -> tuple[int, int]:
    """Строки ВОР в зоне сдвига, чьё наименование подходит текущему пункту n+d.

    Строка ВОР берётся один раз (`ИдСтроки`), её пункт — `NППСО`. Совпадение — все слова
    наименования СО (не меньше двух) есть в наименовании ВОР (`name_link.fits`): так видно,
    что ВОР обновлён по текущей редакции, а ссылка осталась на прежнем номере.
    Возвращает (совпало, проверено).
    """
    targets = set(hits)
    words = _point_words(so_rows, document)
    matched = checked = 0
    seen: set[str] = set()
    for pair in pairs:
        if _row_key(pair, ("ШифрПроекта", "НомИзмПроекта")) != document:
            continue
        number = _text_from(pair.get("NППСО")).strip()
        if not number.isdigit() or int(number) not in targets:
            continue
        identifier = _text(pair.get("ИдСтроки"))
        if identifier in seen:
            continue
        seen.add(identifier)
        checked += 1
        vor_words = name_link.words(pair.get("НаименованиеРабот"))
        if any(name_link.fits(item, vor_words)
               for item in words.get(str(int(number) + step), [])):
            matched += 1
    return matched, checked


def _shift_cause(step: int, hits: list[int], document: tuple,
                 pairs: list[dict[str, Any]], so_rows: list[dict[str, Any]],
                 so_history: list[dict[str, Any]] | None) -> str:
    """Причина группового сдвига: сравнение с СО предыдущего изменения (Изм.N-1).

    Названия пункта n в СО Изм.N-1 сравниваются с пунктом n+d текущей СО: совпали у половины
    пунктов и больше — ссылки ВОР остались с прошлой редакции СО. Иначе, если наименования
    строк ВОР совпадают с текущей СО на новых номерах (n+d), нумерация СО сдвинулась —
    пункт вставили или удалили. Когда не подтверждается ни то, ни другое (или Изм.N-1 нет),
    остаётся нейтральный текст с двумя возможными причинами.
    """
    if not so_history:
        return SHIFT_CAUSE_NEUTRAL
    labels = sorted({_text_from(row.get("НомИзмПроекта")) for row in so_history
                     if _text_from(row.get("НомИзмПроекта"))})
    label = "Изм." + "/".join(labels) if labels else "предыдущее изменение"
    before = _point_names(so_history)
    after = _point_names(so_rows, document)
    checked = matched = 0
    for number in hits:
        names = before.get(str(number))
        if not names:
            continue
        shifted = after.get(str(number + step)) or set()
        if not shifted and not after.get(str(number)):
            continue
        checked += 1
        if names & shifted:
            matched += 1
    if not checked:
        return SHIFT_CAUSE_NEUTRAL
    if matched * 2 >= checked:
        return SHIFT_CAUSE_PREVIOUS.format(matched=matched, checked=checked, label=label)
    vor_matched, vor_checked = _vor_shift_matches(step, hits, document, pairs, so_rows)
    if vor_checked and vor_matched * 2 >= vor_checked:
        return SHIFT_CAUSE_INSERTED.format(matched=matched, checked=checked, label=label,
                                           vor_matched=vor_matched, vor_checked=vor_checked)
    return SHIFT_CAUSE_NEUTRAL


def _group_shifts(records: list[dict[str, Any]], pairs: list[dict[str, Any]],
                  so_rows: list[dict[str, Any]],
                  so_history: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    """Замечания «проверить вручную» и «ссылка сдвинута» одного группового сдвига — одна запись.

    Условие: у не менее пяти пунктов (и не менее половины пунктов с расхождением объёмов) сумма
    ВОР по пункту n равна сумме СО по пункту n+d (d от -3 до +3, единицы равны). Пояснение
    называет сдвиг и пример. Связи и суммы не меняются, остальные записи не затрагиваются.
    `so_history` — строки СО предыдущего изменения: по ним `_shift_cause` называет причину.
    """
    vor_sums, so_sums = _shift_sums(pairs, so_rows)
    out = list(records)
    for doc, vor in vor_sums.items():
        found = _find_shifts(vor, so_sums.get(doc, {}))
        if not found:
            continue
        step, hits = found
        cause = _shift_cause(step, hits, doc, pairs, so_rows, so_history)
        targets = {n + step for n in hits}
        absorbed: list[int] = []
        for index, record in enumerate(out):
            if _row_key(record, ("ШифрПроекта", "НомИзмПроекта")) != doc:
                continue
            problem = record.get("ТипПроблемы")
            if problem == "проверить вручную":
                number = _text_from(record.get("NПП"))
                if number.isdigit() and int(number) in hits:
                    absorbed.append(index)
            elif problem == "ссылка, вероятно, сдвинута":
                tail = _text(record.get("КлючСО")).rsplit("|", 1)[-1]
                if tail.isdigit() and int(tail) in targets:
                    absorbed.append(index)
        if not absorbed:
            continue
        counts: dict[str, int] = {}
        for index in absorbed:
            problem = _text(out[index].get("ТипПроблемы"))
            counts[problem] = counts.get(problem, 0) + 1
        so_doc = so_sums.get(doc, {})
        example = next((n for n in hits if n not in so_doc or so_doc[n] != vor[n]), hits[0])
        value, unit = vor[example]
        first = out[absorbed[0]]
        merged = {
            "ТипПроблемы": SHIFT_TYPE, "ШифрПроекта": first.get("ШифрПроекта"),
            "НомИзмПроекта": first.get("НомИзмПроекта"), "ДатаИзм": first.get("ДатаИзм"),
            "NПП": f"{hits[0]}–{hits[-1]}", "СтрокВОР": len(hits), "СтрокСО": len(hits),
            "НаименованиеВОР": f"Пункты СО {hits[0]}–{hits[-1]}",
            "Пояснение": (
                f"Ссылки ВОР на пункты СО {hits[0]}–{hits[-1]} сдвинуты на {-step:+d}: у {len(hits)} пунктов "
                f"объём строк ВОР, ссылающихся на пункт n, равен объёму СО по пункту n{step:+d} (например, "
                f"ссылки на п. {example} дают {_number_text(value)} {unit}".rstrip() + f", столько же в СО п. "
                f"{example + step}). Верная ссылка — на {abs(step)} {'больше' if step > 0 else 'меньше'}. "
                + cause + " Связи и суммы не менялись. Сведено замечаний: "
                + ", ".join(f"{problem} — {count}" for problem, count in counts.items()) + "."),
        }
        keep = set(absorbed)
        position = absorbed[0]
        out = [merged if index == position else record
               for index, record in enumerate(out) if index == position or index not in keep]
    return out


def _merge_by_point(records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Одна запись на пункт СО, если по нему есть «исправить» или «проверить» (`КлючСО` записи).

    Остаётся самая важная причина (при равенстве — по порядку `IMPORTANCE_BY_TYPE`), другие
    причины попадают в пояснение: «Также по этому пункту: ВОР без доли (3); …». Записи
    одного типа сводятся в одну только для статусов пары (у них пояснение общее). Записи без
    `КлючСО` и «дубль номера в ВОР» (номер ВОР, а не СО) не объединяются.
    """
    groups: dict[str, list[int]] = {}
    for index, record in enumerate(records):
        key = _text(record.get("КлючСО"))
        if key and record.get("ТипПроблемы") != "дубль номера в ВОР":
            groups.setdefault(key, []).append(index)
    replaced: dict[int, dict[str, Any]] = {}
    dropped: set[int] = set()
    for indexes in groups.values():
        if len(indexes) < 2:
            continue
        group = [records[index] for index in indexes]
        if all(_record_importance(record) == IMPORTANCE_INFO for record in group):
            continue  # только справочное: эти записи сворачиваются по типам ниже

        def rank(index: int) -> tuple:
            record = records[index]
            return (IMPORTANCE_ORDER.index(_record_importance(record)),
                    _TYPE_ORDER.get(_text(record.get("ТипПроблемы")), len(_TYPE_ORDER)), index)

        primary_index = min(indexes, key=rank)
        primary_type = _text(records[primary_index].get("ТипПроблемы"))
        others: dict[str, int] = {}
        for index in indexes:
            if index == primary_index:
                continue
            problem = _text(records[index].get("ТипПроблемы"))
            if problem == primary_type:
                if problem in _SAME_TYPE_MERGED:
                    dropped.add(index)
                continue
            dropped.add(index)
            others[problem] = others.get(problem, 0) + 1
        if others:
            listed = "; ".join(f"{problem} ({count})" if count > 1 else problem
                               for problem, count in others.items())
            replaced[primary_index] = dict(
                records[primary_index],
                Пояснение=f"{_text(records[primary_index].get('Пояснение'))} Также по этому пункту: {listed}.")
    return [replaced.get(index, record) for index, record in enumerate(records) if index not in dropped]


def _collapse_info(records: list[dict[str, Any]], vor_rows: list[dict[str, Any]],
                   so_rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Справочные записи одного типа в документе — одна запись, без порога (порог — у `_collapse`)."""
    vor_total, so_total = _document_totals(vor_rows, so_rows)
    groups: dict[tuple, list[dict[str, Any]]] = {}
    for record in records:
        if (_record_importance(record) != IMPORTANCE_INFO
                or _text(record.get("НаименованиеВОР")).startswith("Свёрнуто замечаний")):
            continue
        groups.setdefault((_document_key(record), _text(record.get("ТипПроблемы"))), []).append(record)
    folded: set[int] = set()
    added: list[dict[str, Any]] = []
    for (document, problem), group in groups.items():
        if len(group) < 2:
            continue
        basis = COLLAPSE_BASIS.get(problem, "vor")
        total = len((vor_total if basis == "vor" else so_total).get(document, ()))
        folded.update(id(record) for record in group)
        added.append(_collapsed_record(problem, group, total, basis))
    return [record for record in records if id(record) not in folded] + added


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


def _plural(n: int, one: str, few: str, many: str) -> str:
    """Склонение по числу: 1 строка, 2 строки, 5 строк."""
    if n % 100 in (11, 12, 13, 14):
        return many
    return one if n % 10 == 1 else few if n % 10 in (2, 3, 4) else many


def _cut(text: str, limit: int = 70) -> str:
    text = " ".join(text.split())
    return text if len(text) <= limit else text[:limit].rstrip() + "…"


def _duplicate_vor_note(rows: list[dict[str, Any]]) -> str:
    """Пояснение «дубль номера в ВОР»: какие строки, какой номер и что со ссылкой на СО."""
    count = len(rows)
    number = _text_from(rows[0].get("NПП")).strip()
    names = [_cut(_text_from(row.get("НаименованиеРабот"))) for row in rows]
    shown = "; ".join(f"«{name}»" for name in names[:3])
    if count > 3:
        shown += f" и ещё {count - 3}"
    noun = _plural(count, "строка", "строки", "строк")
    head = (f"В ВОР {count} {noun} без номера п/п: {shown}." if not number
            else f"В ВОР {count} {noun} с одним номером {number}: {shown}.")
    with_ref = sum(1 for row in rows if _text(row.get("NППРДСО")).strip())
    if with_ref == count:
        tail = (" У каждой строки указана ссылка на пункт СО, связь с СО идёт по ней, "
                "поэтому повтор номера на связь не влияет.")
    elif with_ref:
        tail = (f" Ссылка на пункт СО указана только у {with_ref} из {count}; остальные с СО не связаны. "
                "Проверьте нумерацию и ссылки в ВОР.")
    else:
        tail = (" Ссылок на пункты СО у этих строк нет, поэтому связать их с СО нельзя. "
                "Проверьте нумерацию в ВОР и укажите ссылки.")
    return head + tail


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
        record = {
            "ТипПроблемы": "дубль номера в ВОР", "ШифрПроекта": first.get("ШифрПроекта"),
            "НомИзмПроекта": first.get("НомИзмПроекта"), "ДатаИзм": first.get("ДатаИзм"),
            "NПП": first.get("NПП"), "СтрокВОР": len(rows),
            "НаименованиеВОР": _text_from(first.get("НаименованиеРабот")),
            "Пояснение": _duplicate_vor_note(rows),
        }
        if all(_text(row.get("NППРДСО")).strip() for row in rows):
            # ссылка на СО есть у каждой строки, связь идёт по ней, номер ВОР ни на что не влияет
            record["Важность"] = IMPORTANCE_INFO
        records.append(record)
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

def summary(vor_rows: list[dict[str, Any]],
            so_rows: list[dict[str, Any]]) -> tuple[list[str], list[list[Any]]]:
    """Паспорт связи `ВОР+СО` (лист `Сводка`): сколько строк ВОР связано, сколько нет и почему.

    Только счётчики по тем же данным, что `Ошибки`: связи и суммы не меняются. Блок
    «Вывод» появляется, если в ВОР нет ни одной ссылки на СО или она есть не у всех строк.
    У `Сводки` нет аналога в стенде PQ.
    """
    vor_rows, so_rows = link_table.filtered(vor_rows, so_rows)
    numbered = link_table.by_number(vor_rows, so_rows)
    links = link_table.link_rows(vor_rows, so_rows, numbered)
    names = name_link.name_match(vor_rows, so_rows, numbered)
    records, pairs = _prepared(vor_rows, so_rows)
    records = reference_work_records(records)
    error_rows = [[record.get(name, "") for name in ERROR_COLUMNS] for record in records]
    shown = _sheet_records(records, pairs, vor_rows, so_rows)
    collapsed_rows = len(shown)

    vor_ids = {_text(row.get("ИдСтроки")) for row in vor_rows}
    with_reference = {_text(row.get("ИдСтроки")) for row in vor_rows if _text(row.get("NППРДСО")).strip()}
    so_keys = {_text(row.get("КлючСО")) for row in so_rows}
    # Связь с несуществующим пунктом СО (`пункт СО не найден`) связью не считается.
    linked_ids = {_text(link.get("ИдСтроки")) for link in links if _text(link.get("КлючСО")) in so_keys}
    linked_keys = {_text(link.get("КлючСО")) for link in links if _text(link.get("КлючСО")) in so_keys}
    by_name = {_text(record.get("ИдСтроки")) for record in names if record.get("Статус") == "по наименованию"}

    type_index = ERROR_COLUMNS.index("ТипПроблемы")
    note_index = ERROR_COLUMNS.index("Пояснение")
    counts: dict[str, int] = {}
    hinted = 0
    for row in error_rows:
        problem = _text(row[type_index])
        counts[problem] = counts.get(problem, 0) + 1
        if problem == "нет ссылки на СО" and "Возможная пара" in _text(row[note_index]):
            hinted += 1

    rows: list[list[Any]] = []
    total = len(vor_ids)
    if total and not with_reference:
        rows.append(["Вывод", "Ссылки на СО в ВОР",
                     f"нет ни в одной из {total} строк (колонки нет или она пуста): "
                     "сверка по ссылкам невозможна, замечание «нет ссылки на СО» относится ко всему документу"])
    elif total and len(with_reference) < total:
        rows.append(["Вывод", "Ссылки на СО в ВОР", f"указаны в {len(with_reference)} из {total} строк"])
    rows.extend(_conclusion(records, shown))
    rows.extend([
        ["ВОР", "Строк ВОР", total],
        ["ВОР", "Строк с заполненной ссылкой на СО", len(with_reference)],
        ["ВОР", "Связаны с пунктом СО", len(linked_ids & vor_ids)],
        ["ВОР", "из них по наименованию", len(by_name & linked_ids & vor_ids)],
        ["ВОР", "Не связаны: нет ссылки на СО", counts.get("нет ссылки на СО", 0)],
        ["ВОР", "Не связаны: работа без ссылки (справочно)", counts.get("работа без ссылки", 0)],
        ["ВОР", "из них с подсказкой пары по марке", hinted],
        ["ВОР", "Не связаны: пункт СО не найден", counts.get("пункт СО не найден", 0)],
        ["СО", "Строк СО", len(so_rows)],
        ["СО", "Пунктов СО (различных номеров)", len(so_keys)],
        ["СО", "Пунктов, на которые есть ссылки из ВОР", len(linked_keys)],
        ["СО", "Пунктов без ссылок из ВОР", len(so_keys - linked_keys)],
        ["Замечания", "Всего", len(error_rows)],
    ])
    if collapsed_rows != len(error_rows):
        rows.append(["Замечания", "Записей на листе «Ошибки» (однотипные свёрнуты)", collapsed_rows])
    for problem, count in sorted(counts.items(), key=lambda item: (-item[1], item[0].casefold())):
        rows.append(["Замечания", problem, count])
    return list(SUMMARY_COLUMNS), rows


# «Заключение» `Сводки`: что делать по типам «исправить» (для «проверить» и «справочно» — только счёт).
CONCLUSION_ADVICE = {
    "пункт СО не найден": "исправить ссылки в ВОР или добавить пункты в СО",
    "дубль номера в ВОР": "проверить нумерацию ВОР",
    "дубль номера в СО": "проверить нумерацию СО",
    "ссылка, вероятно, сдвинута": "сверить ссылки с подсказкой в пояснении",
    "проверить вручную": "сверить объёмы ВОР и СО по пункту (числа в пояснении)",
    "числа не совпали": "сверить числа в наименованиях пары",
    "групповой сдвиг ссылок": "исправить ссылки ВОР группой или сверить СО с актуальной редакцией",
}
CONCLUSION_LABEL = {IMPORTANCE_FIX: "Исправить", IMPORTANCE_CHECK: "Проверить", IMPORTANCE_INFO: "Справочно"}
CONCLUSION_NUMBERS = 6  # сколько номеров назвать у типа


def _conclusion(records: list[dict[str, Any]], shown: list[dict[str, Any]]) -> list[list[Any]]:
    """Блок «Заключение» `Сводки`: сколько замечаний каждой важности и типа и что делать в первую очередь.

    Счёт идёт по всем замечаниям построчно (`records`), а не по записям листа `Ошибки` (`shown`):
    сведённые записи не теряются из счёта. Алгоритмический текст, без ИИ.
    """
    if not records:
        return [["Заключение", "Итог", "Замечаний нет"]]
    by_importance: dict[str, dict[str, list[dict[str, Any]]]] = {key: {} for key in IMPORTANCE_ORDER}
    for record in records:
        by_importance[_record_importance(record)].setdefault(_text(record.get("ТипПроблемы")), []).append(record)
    on_sheet = {key: sum(1 for record in shown if _record_importance(record) == key) for key in IMPORTANCE_ORDER}
    rows: list[list[Any]] = [["Заключение", "Итог", (
        f"{len(records)} замечаний сведены в {len(shown)} записей листа «Ошибки»: "
        f"исправить {on_sheet[IMPORTANCE_FIX]}, проверить {on_sheet[IMPORTANCE_CHECK]}, "
        f"справочно {on_sheet[IMPORTANCE_INFO]}")]]
    for importance_name in IMPORTANCE_ORDER:
        groups = by_importance[importance_name]
        for problem, group in sorted(groups.items(), key=lambda item: (-len(item[1]), item[0].casefold())):
            text = str(len(group))
            if importance_name != IMPORTANCE_INFO:
                numbers = sorted({number for number in (_text_from(record.get("NПП")) for record in group)
                                  if number}, key=_natural_key)
                if numbers:
                    more = len(numbers) - CONCLUSION_NUMBERS
                    text += (f" (п. {', '.join(numbers[:CONCLUSION_NUMBERS])}"
                             + (f" и ещё {more}" if more > 0 else "") + ")")
            advice = CONCLUSION_ADVICE.get(problem) if importance_name == IMPORTANCE_FIX else None
            if advice:
                text += f" — {advice}"
            rows.append(["Заключение", f"{CONCLUSION_LABEL[importance_name]}: {problem}", text])
    return rows


# `Сводка`: блок, показатель, значение (число или текст вывода).
SUMMARY_COLUMNS = ("Блок", "Показатель", "Значение")

BUILDERS = {"crossing": crossing, "only_so": only_in_so, "only_vor": only_in_vor, "errors": errors,
            "summary": summary, "errors_ranked": errors_ranked}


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




