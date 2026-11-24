"""Кабельный журнал (КЖ) в книге отчёта: канонический состав колонок и строки.

Многострочную шапку КЖ разбирает парсер (`core.parsers.header_profiles`): уровни
склеиваются через `|` (`Трасса|Начало`, `КабельПровод|ПоПроекту|Марка`), блок
«Проложен» отбрасывается, пустые колонки-артефакты не сохраняются, строки-разделы
(«КЛ-6кВ») остаются в данных. Роли колонок при сохранении документа раскладывает
`core.documents_import` по справочнику синонимов (`database.KZH_SYNONYMS`).

Здесь задан канонический порядок книги КЖ — 7 колонок. Проход через трубу,
протяжной ящик, кабельный лоток и бирки (`ПроходЧерез|*`, `NКабеляИЦвеБир`,
`МаркировкаКабелей|*`)
остаются только в сохранённых данных документа (БД и отчёт по документу) и в книгу
КЖ не идут — решение пользователя. Поэтому колонки, которых нет в `KZH_ORDER`,
не дописываются и в конец: книга КЖ всегда одинаковой формы.

Строки идут в порядке файлов, таблиц и строк документа; пустые строки
пропускаются. Строка-раздел журнала («КЛ-6кВ» — объединённая ячейка на всю ширину
таблицы) в данные не идёт: её текст пишется в колонку `Раздел` и тянется вниз до
следующего раздела, как у СО (`core.pq_model.so_table`), поэтому структура листа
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
COLUMNS: tuple[str, ...] = IDENTITY + (SECTION,) + KZH_ORDER
# Колонки журнала, которые остаются только в сохранённых данных документа и в
# книгу КЖ не идут (решение пользователя). Вместе с `KZH_ORDER` они покрывают
# весь справочник канонических имён КЖ (`database.KZH_SYNONYMS`).
KZH_DROPPED: tuple[str, ...] = (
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
# Колонки сводной: тип кабеля — `…|Марка`, марка и жильность — `…|КолЧислоИСечЖил`.
MARK_COLUMN = "КабельПровод|ПоПроекту|Марка"
SECTION_COLUMN = "КабельПровод|ПоПроекту|КолЧислоИСечЖил"
# Марка не указана в документе — строка сводной всё равно нужна, чтобы длины не терялись.
EMPTY_SECTION = "жильность не указана"


def value(name: str, raw: Any) -> Any:
    """Значение ячейки листа `Данные`: длина — числом, остальное как в документе."""
    if name in LENGTH_COLUMNS:
        number = pivot.as_number(raw)
        return number if number is not None else raw
    return raw


def section_name(values: Sequence[Any]) -> str:
    """Название раздела из строки журнала; пусто — строка разделом не является.

    В docx раздел журнала — объединённая ячейка на всю ширину таблицы, поэтому
    парсер отдаёт его текст в каждой колонке (та же проверка, что при разборе
    шапки: `core.parsers.header_profiles._is_section_row`). Строка с одним
    заполненным значением разделом не считается — это может быть обрывок данных.
    """
    filled = [str(item).strip() for item in values if str(item if item is not None else "").strip()]
    if len(filled) >= 2 and len(set(filled)) == 1:
        return filled[0]
    return ""


def build(connection: Any, file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    """Колонки и строки книги КЖ по сохранённым данным документов.

    Колонки берутся из правил окна «Роли столбцов…» (`core.column_rules`), по
    умолчанию — `KZH_ORDER`; `Раздел` идёт сразу после `Строка` и правилами не
    управляется (колонка вычисляемая). Файлы идут по возрастанию id, таблицы — по
    `table_no`, строки — по `row_index`. Пустые строки документа и строки, где не
    заполнена ни одна каноническая колонка книги, пропускаются: в книгу идут только
    данные. Строка-раздел (`section_name`) запоминается и передаётся в колонку
    `Раздел` следующих строк таблицы.
    """
    roles = _book_columns(connection)
    columns = list(IDENTITY) + [SECTION] + roles
    rows: list[list[Any]] = []
    for file_id in sorted({int(i) for i in file_ids or []}):
        document = database.get_file_by_id(connection, file_id) or {}
        filename = document.get("filename") or ""
        for table in documents_store.load_tables(connection, file_id):
            section = ""
            for row in documents_store.load_rows(connection, table["id"]):
                canonical = row.get("canonical") or {}
                values = [canonical.get(name) or "" for name in roles]
                if row.get("is_empty") or not any(str(item).strip() for item in values):
                    continue
                title = section_name(values)
                if title:
                    section = title
                    continue
                rows.append([filename, table["table_no"], row["row_index"], section]
                            + [value(name, item) for name, item in zip(roles, values)])
    return columns, rows


def _book_columns(connection: Any) -> list[str]:
    """Колонки книги по правилам; локальный импорт — `column_rules` берёт роли отсюда."""
    from core import column_rules

    return column_rules.book_columns(connection) or list(KZH_ORDER)


def pivot_groups(rows: Iterable[Any], columns: Sequence[str] | None = None) -> list[dict[str, Any]]:
    """Сводная книги КЖ: раздел → тип кабеля → марка и жильность (длина, строки).

    Тип — значение колонки `…|Марка` (`ВВГнг(А)-LS`, `КПСЭСнг(А)-FRHF`), марка и
    жильность — `…|КолЧислоИСечЖил` (`3х2,5`, `1x2x0,5`); длины суммируются,
    строки считаются. `rows` — строки листа `Данные` словарями или списками с
    `columns` (для объединённой книги передаются словари). Раздел (колонка
    `Раздел`) — верхний уровень, если он заполнен; строки без марки в сводную не
    идут. Узлы дерева — как у `core.pivot.build_sections`: итоги считает
    `core.pivot._finalize`.
    """
    names = list(columns or [])
    root = pivot.new_tree(PIVOT_SECTION_KIND)
    for row in rows or []:
        if isinstance(row, Mapping):
            values = row
        elif names:
            values = dict(zip(names, row))
        else:
            continue
        mark = str(values.get(MARK_COLUMN) or "").strip()
        if not mark:
            continue
        node = root
        section = str(values.get(SECTION) or "").strip()
        if section:
            node = node["Дети"].setdefault(section, pivot.new_tree(PIVOT_SECTION_KIND))
            node["Имя"] = section
        typ = node["Дети"].setdefault(mark, pivot.new_tree(PIVOT_MARK_KIND))
        typ["Имя"] = mark
        жильность = str(values.get(SECTION_COLUMN) or "").strip() or EMPTY_SECTION
        pivot.add_row(typ, жильность,
                      [pivot.as_number(values.get(LENGTH_COLUMN)) or 0.0, 1.0])
    return pivot.finalize_root(root)


def write_pivot_sheet(sheet: Any, groups: Sequence[Mapping[str, Any]]) -> int:
    """Лист `Сводная` книги КЖ; возвращает число строк сводной (0 — данных не было).

    Оформление и уровни — общие с книгами ВОР и СО (`core.pivot.write_sections`):
    тёмная шапка, заливки уровней, отступы, структура Excel, итоги по разделам и
    по типам кабеля, «Общий итог» в конце. Числа пишутся числами: длина —
    `#,##0.###` (целым `#,##0`), число строк — целым.
    """
    return pivot.write_sections(sheet, groups, PIVOT_HEADERS)
