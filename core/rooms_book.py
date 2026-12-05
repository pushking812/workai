"""Книга `КЖ-ПОМ`: журнал кабелей и справочник помещений (решения 05.12).

Книга — срез журнала КЖ по помещениям: `Данные` — канонический состав журнала
(`core.kzh`) плюс помещение и статус обоих концов трассы (`core.route_rooms`),
`Сведение` — строки, концы, длина и марки по найденным помещениям, `Ошибки` —
концы трассы, которые справочник не разрешил. «Кода нет» (в тексте не нашлось
«пом. <код>») ошибкой не считается: это норма для трасс без помещений (замер
05.12 — 23,9 % строк, `docs/backlog.md`).

Сведение считается только по найденным помещениям. Строка журнала, у которой
начало и конец в одном помещении, считается там один раз; если концы в разных
помещениях, строка попадает в оба — поэтому суммы по помещениям больше объёма
журнала, а итоговой строки нет (решение владельца). Длина — числом
(`core.pivot.as_length_number`): нечисловая длина (`'87 130 84'` — склейка
позиций) в сумму не идёт, чтобы цифры не врали.
"""

from __future__ import annotations

from typing import Any, Iterable, Sequence

from core import pivot, route_rooms

# Колонки журнала (`core.kzh`), по которым разбираются помещения и считается сведение.
ROUTE_START = "Трасса|Начало"
ROUTE_END = "Трасса|Конец"
ROUTE_COLUMNS = (ROUTE_START, ROUTE_END)
LENGTH_COLUMN = "КабельПровод|ПоПроекту|ДлинаМ"
MARK_COLUMN = "КабельПровод|ПоПроекту|Марка"
CODE_COLUMN = "ОбозначениеКабеляПро"
SECTION_COLUMN = "Раздел"
# Колонки-источники строки: документ, номер таблицы и номер строки в документе.
IDENTITY = ("Документ", "Таблица", "Строка")
# Концы трассы: подпись места на `Ошибки`, колонка журнала и суффикс колонок книги.
START = "начало"
END = "конец"
PLACES: tuple[tuple[str, str, str], ...] = (
    (START, ROUTE_START, "Начала"),
    (END, ROUTE_END, "Конца"),
)
# Колонки листа `Данные`: помещение и статус каждого конца трассы.
ROOM_COLUMNS: tuple[str, ...] = ("ЗданиеНачала", "ЭтажНачала", "ПомещениеНачала",
                                 "СтатусНачала", "ЗданиеКонца", "ЭтажКонца",
                                 "ПомещениеКонца", "СтатусКонца")
# Таблица-список листа `Данные` (имя не совпадает с именем листа).
DATA_TABLE = "ДанныеКЖПОМ"
# Лист `Сведение`: найденные помещения; итоговой строки нет (двойной счёт длины).
SUMMARY_SHEET = "Сведение"
SUMMARY_COLUMNS: tuple[str, ...] = ("Здание", "Этаж", "Помещение", "Строк", "Начал",
                                    "Концов", "Длина, м", "Марок")
SUMMARY_TABLE = "СведениеПоПомещениям"
# Лист `Ошибки`: концы трассы, которые справочник не разрешил.
ERROR_HEADER: tuple[str, ...] = ("Документ", "Раздел", "Обозначение кабеля", "Место",
                                 "Трасса", "Статус", "Кандидаты")
ERROR_STATUSES = (route_rooms.MISSING, route_rooms.AMBIGUOUS)
CANDIDATES_SEPARATOR = "; "
# Марка не указана в документе — в счёте марок одна запись «марка не указана».
EMPTY_MARK = "марка не указана"


def _getter(columns: Sequence[str]):
    """Чтение значения строки по имени колонки: нет колонки — пусто."""
    where = {name: number for number, name in enumerate(columns)}

    def get(row: Sequence[Any], name: str) -> Any:
        number = where.get(name)
        if number is None or number >= len(row):
            return ""
        return row[number]

    return get


def _room(endpoint: route_rooms.Endpoint) -> route_rooms.Room | None:
    """Помещение конца трассы — только когда код нашёлся однозначно."""
    if endpoint.status == route_rooms.FOUND and endpoint.rooms:
        return endpoint.rooms[0]
    return None


def data_rows(columns: Sequence[str], rows: Iterable[Sequence[Any]],
              index: route_rooms.RoomIndex) -> tuple[list[str], list[list[Any]]]:
    """Лист `Данные`: строки журнала плюс помещение и статус обоих концов.

    Помещение пишется только у «найдено» (здание, этаж, код из справочника);
    у «неоднозначно» и «не найдено» ячейки пустые, кандидаты видны на листе
    `Ошибки`.
    """
    names = list(columns)
    get = _getter(names)
    result: list[list[Any]] = []
    for row in rows:
        values = list(row)
        extra: list[Any] = []
        for _place, column, _suffix in PLACES:
            endpoint = index.endpoint(get(values, column))
            room = _room(endpoint)
            extra.extend([room.building, room.floor, room.code]
                         if room is not None else ["", "", ""])
            extra.append(endpoint.status)
        result.append(values + extra)
    return names + list(ROOM_COLUMNS), result


def _length(total: float) -> int | float:
    """Длина для книги: целым, если дробной части нет."""
    return int(total) if float(total).is_integer() else round(total, 3)


def summary(columns: Sequence[str], rows: Iterable[Sequence[Any]]) -> list[list[Any]]:
    """Лист `Сведение`: строки, концы, длина и марки по найденным помещениям.

    Ожидает строки листа `Данные` (с колонками `ROOM_COLUMNS`). Строка журнала
    считается в помещении один раз, даже если оба конца в нём; `Начал` и
    `Концов` — число упоминаний, `Марок` — число различных марок строк этого
    помещения (пустая марка — «марка не указана»). Порядок — по зданию, этажу
    и коду помещения.
    """
    names = list(columns)
    get = _getter(names)
    stats: dict[tuple[str, str, str], dict[str, Any]] = {}
    for number, row in enumerate(rows):
        identity = tuple(get(row, name) for name in IDENTITY)
        if not any(identity):
            identity = ("#", number)
        length = pivot.as_length_number(get(row, LENGTH_COLUMN)) or 0.0
        mark = str(get(row, MARK_COLUMN) or "").strip() or EMPTY_MARK
        for place, _column, suffix in PLACES:
            if get(row, "Статус" + suffix) != route_rooms.FOUND:
                continue
            key = (str(get(row, "Здание" + suffix) or ""),
                   str(get(row, "Этаж" + suffix) or ""),
                   str(get(row, "Помещение" + suffix) or ""))
            entry = stats.setdefault(key, {"rows": set(), START: 0, END: 0,
                                           "length": 0.0, "marks": set()})
            entry[place] += 1
            entry["marks"].add(mark)
            if identity not in entry["rows"]:
                entry["rows"].add(identity)
                entry["length"] += length
    return [[key[0], key[1], key[2], len(stats[key]["rows"]), stats[key][START],
             stats[key][END], _length(stats[key]["length"]), len(stats[key]["marks"])]
            for key in sorted(stats)]


def _candidates(endpoint: route_rooms.Endpoint) -> list[str]:
    """Подписи кандидатов справочника без повторов, в порядке упоминаний."""
    labels: list[str] = []
    for mention in endpoint.mentions:
        for room in mention.candidates:
            if room.label not in labels:
                labels.append(room.label)
    return labels


def errors(columns: Sequence[str], rows: Iterable[Sequence[Any]],
           index: route_rooms.RoomIndex) -> list[list[Any]]:
    """Лист `Ошибки`: запись на конец трассы со статусом «не найдено»/«неоднозначно».

    «Кода нет» ошибкой не считается (решение владельца): такие концы в книгу не
    попадают. Строки идут в порядке журнала, внутри строки — начало, затем конец.
    """
    names = list(columns)
    get = _getter(names)
    result: list[list[Any]] = []
    for row in rows:
        for place, column, _suffix in PLACES:
            endpoint = index.endpoint(get(row, column))
            if endpoint.status not in ERROR_STATUSES:
                continue
            result.append([get(row, "Документ"), get(row, SECTION_COLUMN),
                           get(row, CODE_COLUMN), place, endpoint.text,
                           endpoint.status,
                           CANDIDATES_SEPARATOR.join(_candidates(endpoint))])
    return result
