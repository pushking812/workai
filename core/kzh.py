"""Кабельный журнал (КЖ) в книге отчёта: канонический состав колонок и строки.

Многострочную шапку КЖ разбирает парсер (`core.parsers.header_profiles`): уровни
склеиваются через `|` (`Трасса|Начало`, `КабельПровод|ПоПроекту|Марка`), блок
«Проложен» отбрасывается, пустые колонки-артефакты не сохраняются, строки-разделы
(«КЛ-6кВ») остаются в данных. Роли колонок при сохранении документа раскладывает
`core.documents_import` по справочнику синонимов (`database.KZH_SYNONYMS`).

Нестандартная шапка разбивает трассу на подколонки («Трасса|Начало|Стойка»,
«Трасса|Конец|Шкаф», «…|Порт»). Все они получают роль `Трасса|Начало` /
`Трасса|Конец`, а значения склеиваются в одну ячейку при сохранении документа
(`core.documents_import.join_roles`): колонка книги остаётся одной, как у
стандартной шапки. Дубль марки «Трасса|Конец|Марка» — только в БД.

Здесь задан канонический порядок книги КЖ — 7 колонок. Проход через трубу,
протяжной ящик, кабельный лоток и бирки (`ПроходЧерез|*`, `NКабеляИЦвеБир`,
`МаркировкаКабелей|*`)
остаются только в сохранённых данных документа (БД и отчёт по документу) и в книгу
КЖ не идут — решение пользователя. Поэтому колонки, которых нет в `KZH_ORDER`,
не дописываются и в конец: книга КЖ всегда одинаковой формы.

Строки идут в порядке файлов, таблиц и строк документа; пустые строки
пропускаются. Строка-раздел журнала («КЛ-6кВ» — объединённая ячейка на всю ширину
таблицы или одна ячейка второй колонки) в данные не идёт: её текст пишется в
колонку `Раздел` и тянется вниз до следующего раздела, как у СО
(`core.pq_model.so_table`), поэтому структура листа
`Данные` строится по разделам (`report_book.apply_section_levels`). Колонка
`ДлинаМ` пишется числом (`report_book.apply_model_formats`), остальное — текстом
как в документе.
"""

from __future__ import annotations

from typing import Any, Iterable, Mapping, Sequence

from core import database, documents_store, pivot

# Колонки-источники строки: документ, номер таблицы и номер строки в документе.
IDENTITY: tuple[str, ...] = ("Документ", "Таблица", "Строка")
# Канонические колонки книги КЖ в порядке листа `Данные` (ключи парсера).
KZH_ORDER: tuple[str, ...] = (
    "ОбозначениеКабеляПро",
    "Трасса|Начало",
    "Трасса|Конец",
    "УчастокТрассыКаб",
    "КабельПровод|ПоПроекту|Марка",
    "КабельПровод|ПоПроекту|КолЧислоИСечЖил",
    "КабельПровод|ПоПроекту|ДлинаМ",
)
# Шапка листа `Данные`: строка документа, путь раздела и колонки журнала.
SECTION = "Раздел"
# Вычисляемая колонка: уникальный код позиции кабеля в книге (см. `assign_positions`).
POSITION = "Код позиции"
# Разделитель суффикса повтора: `/` и `.` в обозначениях журнала уже заняты
# (`3061/1/1`, `5631/2.2.2`), поэтому повтор получает `#2`, `#3`.
POSITION_SUFFIX = "#"
COLUMNS: tuple[str, ...] = (
    IDENTITY + (SECTION, KZH_ORDER[0], POSITION) + KZH_ORDER[1:]
)
# Колонки журнала, которые остаются только в сохранённых данных документа и в
# книгу КЖ не идут (решение пользователя). Вместе с `KZH_ORDER` они покрывают
# весь справочник канонических имён КЖ (`database.KZH_SYNONYMS`).
KZH_DROPPED: tuple[str, ...] = (
    # Версия 12: «Марка» в блоке конца трассы — дубль марки кабеля
    # (`КабельПровод|ПоПроекту|Марка`), совпадает во всех строках журналов.
    "Трасса|Конец|Марка",
    "ПроходЧерез|Трубу|Обозначение",
    "ПроходЧерез|Трубу|ДиамПоСтаМм",
    "ПроходЧерез|Трубу|ДлинаМ",
    "ПроходЧерез|ПротяжЯщикN",
    "ПроходЧерез|КабЛотокМ",
    "NКабеляИЦвеБир",
    "МаркировкаКабелей|СторонаБирки|Лицевая",
    "МаркировкаКабелей|СторонаБирки|Оборотная",
)
# Колонки, значение которых пишется числом, а не текстом.
LENGTH_COLUMN = "КабельПровод|ПоПроекту|ДлинаМ"
LENGTH_COLUMNS = frozenset({LENGTH_COLUMN})
# Лист `Сводная` книги КЖ: раздел → тип кабеля → марка и жильность (длина, строки).
PIVOT_SHEET = "Сводная"
PIVOT_HEADERS = ("Названия строк", "Длина, м", "Строк")
# Вид узла сводной — подпись итога: «Итог по разделу …», «Итог по типу …».
PIVOT_SECTION_KIND = "разделу"
PIVOT_MARK_KIND = "типу"
# Верхние уровни сводной: комплект (только в объединённой книге, если комплектов
# несколько) и журнал (если в комплекте несколько журналов) — «Итог по журналу …».
PIVOT_KIT_KIND = "комплекту"
PIVOT_JOURNAL_KIND = "журналу"
# Ключ комплекта в строке сводной (объединённая книга передаёт его словарём).
PIVOT_KIT = "Комплект"
DOCUMENT = "Документ"
# Колонки сводной: тип кабеля — `…|Марка`, марка и жильность — `…|КолЧислоИСечЖил`.
MARK_COLUMN = "КабельПровод|ПоПроекту|Марка"
SECTION_COLUMN = "КабельПровод|ПоПроекту|КолЧислоИСечЖил"
# Марка не указана в документе — строка сводной всё равно нужна, чтобы длины не терялись.
EMPTY_SECTION = "жильность не указана"


def value(name: str, raw: Any) -> Any:
    """Значение ячейки листа `Данные`: длина — числом, остальное как в документе.

    Длина читается строго (`as_length_number`): несколько чисел в ячейке
    (`'87 130 84'`, склейка нескольких позиций) числом не считаются — значение
    остаётся текстом и видно в книге, а не превращается в 8 713 084 м.
    """
    if name in LENGTH_COLUMNS:
        number = pivot.as_length_number(raw)
        return number if number is not None else raw
    return raw


def section_name(values: Sequence[Any], *, single: bool = False) -> str:
    """Название раздела из строки журнала; пусто — строка разделом не является.

    `values` — значения по всем колонкам таблицы в её порядке. В docx раздел
    журнала — объединённая ячейка на всю ширину таблицы, поэтому парсер отдаёт
    его текст в каждой колонке (та же проверка, что при разборе шапки:
    `core.parsers.header_profiles._is_section_row`). В части журналов подпись
    набрана одной ячейкой второй колонки («КЛ-6кВ» в ЭС1) — её видит `single`.

    `single` — одиночное значение тоже раздел. Первая колонка не в счёт: там
    обозначение кабеля, и одиночное значение в ней разделом не бывает — это
    обрывок строки, а не заголовок.
    """
    filled = [str(item).strip() for item in values if str(item if item is not None else "").strip()]
    if not filled or len(set(filled)) != 1:
        return ""
    if len(filled) >= 2:
        return filled[0]
    if not single:
        return ""
    return "" if str(values[0] if values else "").strip() else filled[0]


def build(connection: Any, file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    """Колонки и строки книги КЖ по сохранённым данным документов.

    Колонки берутся из правил окна «Роли столбцов…» (`core.column_rules`), по
    умолчанию — `KZH_ORDER`; `Раздел` и `Код позиции` — вычисляемые колонки рядом
    со строкой документа. `Код позиции` есть только тогда, когда в книгу идёт
    обозначение кабеля (см. `assign_positions`). Файлы идут по возрастанию id,
    таблицы — по `table_no`, строки — по `row_index`. Пустые строки документа и
    строки, где не заполнена ни одна каноническая колонка книги, пропускаются: в
    книгу идут только данные. Строка-раздел (`section_name`) запоминается и
    передаётся в колонку `Раздел` следующих строк таблицы. Раздел ищется по всем
    колонкам таблицы (`canonical_headers`), а не только по книжным: если подпись
    набрана одной ячейкой второй колонки, она тоже раздел — при условии, что ниже
    в таблице есть данные (обрывок строки в конце разделом не считается).
    """
    roles = _book_columns(connection)
    columns = list(IDENTITY) + [SECTION] + roles
    rows: list[list[Any]] = []
    for file_id in sorted({int(i) for i in file_ids or []}):
        document = database.get_file_by_id(connection, file_id) or {}
        filename = document.get("filename") or ""
        for table in documents_store.load_tables(connection, file_id):
            headers = list(table.get("canonical_headers") or [])
            stored = documents_store.load_rows(connection, table["id"])
            # Раздел одной ячейкой засчитывается, только если ниже есть заполненные
            # строки: хвост оборванной строки (перенос «Участка трассы») — не раздел.
            last_filled = max((position for position, item in enumerate(stored)
                               if item.get("canonical")), default=-1)
            section = ""
            for position, row in enumerate(stored):
                canonical = row.get("canonical") or {}
                values = [canonical.get(name) or "" for name in roles]
                if row.get("is_empty") or not any(str(item).strip() for item in values):
                    continue
                title = section_name(
                    [canonical.get(name) or "" for name in headers or canonical],
                    single=position < last_filled)
                if title:
                    section = title
                    continue
                rows.append([filename, table["table_no"], row["row_index"], section]
                            + [value(name, item) for name, item in zip(roles, values)])
    return assign_positions(columns, rows)


def _book_columns(connection: Any) -> list[str]:
    """Колонки книги по правилам; локальный импорт — `column_rules` берёт роли отсюда."""
    from core import column_rules

    return column_rules.book_columns(connection) or list(KZH_ORDER)


def assign_positions(columns: Sequence[str], rows: Iterable[Sequence[Any]]) \
        -> tuple[list[str], list[list[Any]]]:
    """Колонки со `Код позиции` и строки с кодом позиции кабеля.

    Код — обозначение кабеля как в журнале (`3061/5`); повтор в том же документе
    получает `#2`, `#3` (порядок строк документа), поэтому у каждой позиции —
    в том числе полученной разбиением строки (`core.parsers.cable_positions`) —
    есть уникальный код. Вместе с колонкой `Документ` код уникален в книге: по
    нему относят объём, а обозначение по КЖ остаётся как в документе.

    Колонка встаёт сразу после `ОбозначениеКабеляПро`. Если правила «Роли
    столбцов…» убрали обозначение из книги, колонки нет: код — это само
    обозначение, без него нумеровать нечего (пустой столбец в книге не нужен).
    Нет колонки `Документ` — код не заполняется: уникальность по книге не проверить.
    """
    names = list(columns)
    result = [list(row) for row in rows]
    if POSITION in names:
        index = names.index(POSITION)
    elif KZH_ORDER[0] in names:
        index = names.index(KZH_ORDER[0]) + 1
        names.insert(index, POSITION)
        result = [row[:index] + [""] + row[index:] for row in result]
    else:
        return names, result
    if KZH_ORDER[0] not in names or "Документ" not in names:
        return names, result
    for (_, code), items in _position_groups(names, result).items():
        for number, row in enumerate(items, start=1):
            row[index] = code if number == 1 else code + POSITION_SUFFIX + str(number)
    return names, result


def _position_groups(names: Sequence[str], rows: Iterable[Sequence[Any]]) \
        -> dict[tuple[str, str], list[Sequence[Any]]]:
    """Строки книги по (документ, обозначение кабеля) — в порядке документа.

    Одна группировка на `Код позиции` (`#2`, `#3`) и на замечания о повторах,
    чтобы нумерация и текст не разошлись. Строки не копируются: `assign_positions`
    пишет код в те же строки книги.
    """
    design_index = names.index(KZH_ORDER[0])
    document_index = names.index("Документ")
    groups: dict[tuple[str, str], list[Sequence[Any]]] = {}
    for row in rows:
        code = str(row[design_index] or "").strip()
        if not code:
            continue
        groups.setdefault((str(row[document_index] or ""), code), []).append(row)
    return groups


def duplicate_notes(columns: Sequence[str], rows: Iterable[Sequence[Any]]) \
        -> list[tuple[str, str, str]]:
    """Замечания о повторяющихся обозначениях кабеля.

    `[(документ, обозначение, текст), …]`: обозначение в журнале не гарантированно
    уникально (позиции одной строки, кабель на нескольких участках, нумерация
    заново по щитам), поэтому в книге есть `Код позиции`, а на листе `Ошибки` —
    строка на каждый повтор: сколько позиций, из каких строк документа и чем они
    различаются.
    """
    names = list(columns)
    if KZH_ORDER[0] not in names or "Документ" not in names:
        return []
    start_index = names.index("Трасса|Начало") if "Трасса|Начало" in names else None
    route_indexes = [names.index(name) for name in
                     ("Трасса|Начало", "Трасса|Конец", "УчастокТрассыКаб") if name in names]
    notes: list[tuple[str, str, str]] = []
    for (document, code), items in _position_groups(names, rows).items():
        if len(items) < 2:
            continue
        places = ", ".join(_place(values, names) for values in items)
        reason = _repeat_reason(items, route_indexes, start_index)
        notes.append((document, code, "обозначение повторяется — %d %s (%s; %s)" % (
            len(items), positions_word(len(items)), places, reason)))
    return notes


def _repeat_reason(items: Sequence[Sequence[Any]], route_indexes: Sequence[int],
                   start_index: int | None) -> str:
    """Причина повтора: позиции строки, участки одного кабеля или разные кабели."""
    if route_indexes:
        routes = {tuple(str(values[index] or "").strip() for index in route_indexes)
                  for values in items}
        if len(routes) == 1:
            return "позиции одной строки журнала"
    if start_index is not None:
        starts = {str(values[start_index] or "").strip() for values in items}
        if len(starts) > 1:
            return "разные кабели под одним номером"
    return "один кабель на нескольких участках"


def positions_word(count: int) -> str:
    """«1 позиция», «2 позиции», «5 позиций»."""
    if count % 10 == 1 and count % 100 != 11:
        return "позиция"
    if 2 <= count % 10 <= 4 and not 12 <= count % 100 <= 14:
        return "позиции"
    return "позиций"


def _place(values: Sequence[Any], names: Sequence[str]) -> str:
    """Место строки в документе: `т. 1/74` (таблица и строка)."""
    table_index = names.index("Таблица") if "Таблица" in names else None
    row_index = names.index("Строка") if "Строка" in names else None
    if table_index is not None and row_index is not None:
        return "т. %s/%s" % (values[table_index], values[row_index])
    if row_index is not None:
        return "стр. %s" % values[row_index]
    return ""


def journal_titles(connection: Any, file_ids: Iterable[int]) -> dict[str, str]:
    """Наименование журнала по имени файла: поле «документ» штампа.

    «Структурированная кабельная система Кабельный журнал магистральный» — так
    журнал назван в штампе; это подпись уровня журнала на листе `Сводная`. Если
    штамп наименования не дал, остаётся имя файла (колонка `Документ`).
    """
    from core import kit_rows  # локальный импорт: `kit_rows` сам импортирует `kzh`

    titles: dict[str, str] = {}
    for file_id in dict.fromkeys(int(i) for i in file_ids or []):
        document = database.get_file_by_id(connection, file_id) or {}
        filename = document.get("filename") or ""
        title = kit_rows.stamp_values(document).get("документ", "")
        if filename:
            titles[filename] = " ".join(title.split()) or filename
    return titles


def _journal_names(documents: Sequence[str], titles: Mapping[str, str]) -> dict[str, str]:
    """Подписи журналов одного комплекта; одинаковые наименования — по имени файла."""
    names = {document: titles.get(document) or document for document in documents}
    counts: dict[str, int] = {}
    for name in names.values():
        counts[name] = counts.get(name, 0) + 1
    return {document: (name if counts[name] == 1 else document)
            for document, name in names.items()}


def pivot_groups(rows: Iterable[Any], columns: Sequence[str] | None = None, *,
                 titles: Mapping[str, str] | None = None) -> list[dict[str, Any]]:
    """Сводная книги КЖ: [комплект →] [журнал →] раздел → тип кабеля → марка и жильность.

    Тип — значение колонки `…|Марка` (`ВВГнг(А)-LS`, `КПСЭСнг(А)-FRHF`), марка и
    жильность — `…|КолЧислоИСечЖил` (`3х2,5`, `1x2x0,5`); длины суммируются,
    строки считаются. `rows` — строки листа `Данные` словарями или списками с
    `columns` (для объединённой книги передаются словари). Раздел (колонка
    `Раздел`) — уровень, если он заполнен; строки без марки в сводную не идут.

    Верхние уровни. Комплект (`PIVOT_KIT` в строке — так его передаёт объединённая
    книга) — уровень, если комплектов больше одного: журналы этапов не
    складываются. Журнал (колонка `Документ`) — уровень, если в комплекте больше
    одного журнала (магистральный и абонентский СКС); подпись — наименование из
    штампа (`titles`, см. `journal_titles`), иначе имя файла. Узлы дерева — как у
    `core.pivot.build_sections`: итоги считает `core.pivot._finalize`.
    """
    names = list(columns or [])
    titles = titles or {}
    records: list[Mapping[str, Any]] = []
    for row in rows or []:
        if isinstance(row, Mapping):
            records.append(row)
        elif names:
            records.append(dict(zip(names, row)))
    documents: dict[str, list[str]] = {}
    for values in records:
        kit = str(values.get(PIVOT_KIT) or "")
        listed = documents.setdefault(kit, [])
        document = str(values.get(DOCUMENT) or "")
        if document not in listed:
            listed.append(document)
    journals = {kit: _journal_names(listed, titles) for kit, listed in documents.items()}
    with_kits = len(documents) > 1
    root = pivot.new_tree(PIVOT_SECTION_KIND)
    for values in records:
        mark = str(values.get(MARK_COLUMN) or "").strip()
        if not mark:
            continue
        node = root
        kit = str(values.get(PIVOT_KIT) or "")
        if with_kits:
            node = pivot.child(node, kit or "без комплекта", PIVOT_KIT_KIND)
        if len(journals[kit]) > 1:
            node = pivot.child(node, journals[kit][str(values.get(DOCUMENT) or "")],
                               PIVOT_JOURNAL_KIND)
        section = str(values.get(SECTION) or "").strip()
        if section:
            node = pivot.child(node, section, PIVOT_SECTION_KIND)
        typ = pivot.child(node, mark, PIVOT_MARK_KIND)
        жильность = str(values.get(SECTION_COLUMN) or "").strip() or EMPTY_SECTION
        pivot.add_row(typ, жильность,
                      [pivot.as_length_number(values.get(LENGTH_COLUMN)) or 0.0, 1.0])
    return pivot.finalize_root(root)


def write_pivot_sheet(sheet: Any, groups: Sequence[Mapping[str, Any]]) -> int:
    """Лист `Сводная` книги КЖ; возвращает число строк сводной (0 — данных не было).

    Оформление и уровни — общие с книгами ВОР и СО (`core.pivot.write_sections`):
    тёмная шапка, заливки уровней, отступы, структура Excel, итоги по разделам и
    по типам кабеля, «Общий итог» в конце. Числа пишутся числами: длина —
    `#,##0.###` (целым `#,##0`), число строк — целым.
    """
    return pivot.write_sections(sheet, groups, PIVOT_HEADERS)
