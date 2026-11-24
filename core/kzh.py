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
пропускаются. Колонка `ДлинаМ` пишется числом (`report_book.apply_model_formats`),
остальное — текстом как в документе.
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
# Шапка листа `Данные`.
COLUMNS: tuple[str, ...] = IDENTITY + KZH_ORDER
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
# Лист `Сводная` книги КЖ: тип кабеля -> марка и жильность -> длина и число строк.
PIVOT_SHEET = "Сводная"
PIVOT_HEADERS = ("Тип кабеля", "Марка и жильность", "Длина, м", "Строк")
PIVOT_WIDTHS = (40, 34, 14, 10)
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


def build(connection: Any, file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    """Колонки и строки книги КЖ по сохранённым данным документов.

    Колонки берутся из правил окна «Роли столбцов…» (`core.column_rules`), по
    умолчанию — `KZH_ORDER`. Файлы идут по возрастанию id, таблицы — по `table_no`,
    строки — по `row_index`. Пустые строки документа и строки, где не заполнена
    ни одна каноническая колонка книги, пропускаются: в книгу идут только данные.
    """
    roles = _book_columns(connection)
    columns = list(IDENTITY) + roles
    rows: list[list[Any]] = []
    for file_id in sorted({int(i) for i in file_ids or []}):
        document = database.get_file_by_id(connection, file_id) or {}
        filename = document.get("filename") or ""
        for table in documents_store.load_tables(connection, file_id):
            for row in documents_store.load_rows(connection, table["id"]):
                canonical = row.get("canonical") or {}
                values = [canonical.get(name) or "" for name in roles]
                if row.get("is_empty") or not any(str(item).strip() for item in values):
                    continue
                rows.append([filename, table["table_no"], row["row_index"]]
                            + [value(name, item) for name, item in zip(roles, values)])
    return columns, rows


def _book_columns(connection: Any) -> list[str]:
    """Колонки книги по правилам; локальный импорт — `column_rules` берёт роли отсюда."""
    from core import column_rules

    return column_rules.book_columns(connection) or list(KZH_ORDER)


def pivot_groups(rows: Iterable[Any], columns: Sequence[str] | None = None) -> list[dict[str, Any]]:
    """Сводная книги КЖ: тип кабеля → марка и жильность → длина и число строк.

    Тип — значение колонки `…|Марка` (`ВВГнг(А)-LS`, `КПСЭСнг(А)-FRHF`), марка и
    жильность — `…|КолЧислоИСечЖил` (`3х2,5`, `1x2x0,5`); длины суммируются,
    строки считаются. `rows` — строки листа `Данные` словарями или списками с
    `columns` (для объединённой книги передаются словари). Строки без марки в
    сводную не идут.
    """
    names = list(columns or [])
    groups: dict[str, dict[str, list[Any]]] = {}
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
        section = str(values.get(SECTION_COLUMN) or "").strip() or EMPTY_SECTION
        entry = groups.setdefault(mark, {}).setdefault(section, [0.0, 0])
        entry[0] += pivot.as_number(values.get(LENGTH_COLUMN)) or 0.0
        entry[1] += 1
    result: list[dict[str, Any]] = []
    for mark in sorted(groups, key=str.lower):
        items = [(name, *groups[mark][name]) for name in sorted(groups[mark], key=str.lower)]
        result.append({"Группа": mark, "Строки": items})
    return result


def write_pivot_sheet(sheet: Any, groups: Sequence[Mapping[str, Any]]) -> int:
    """Лист `Сводная` книги КЖ; возвращает число строк марок (0 — данных не было).

    Строка типа — заголовок группы, марки — уровень структуры 1: сводная
    сворачивается до списка типов, как в книгах ВОР и СО. Длина пишется числом,
    число строк — целым; дат в сводной нет, поэтому локаль не нужна.
    """
    from openpyxl.styles import Font

    from core import workbook

    sheet.append(list(PIVOT_HEADERS))
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    count = 0
    for group in groups:
        sheet.append([group["Группа"], None, None, None])
        for name, length, rows_count in group["Строки"]:
            sheet.append([None, name, length, rows_count])
            number = sheet.max_row
            sheet.row_dimensions[number].outline_level = 1
            _pivot_number(sheet.cell(row=number, column=3), length, workbook.NUMBER_FORMAT)
            _pivot_number(sheet.cell(row=number, column=4), rows_count, workbook.INTEGER_FORMAT)
            count += 1
    if count:
        sheet.sheet_properties.outlinePr.summaryBelow = False
        sheet.sheet_format.outlineLevelRow = 1
    for index, width in enumerate(PIVOT_WIDTHS, 1):
        sheet.column_dimensions[workbook.col_letter(index - 1)].width = width
    sheet.freeze_panes = "A2"
    return count


def _pivot_number(cell: Any, value: Any, integer_format: str) -> None:
    """Формат числа сводной: целому — `#,##0`, иначе `#,##0.###` (как в листе `Сводная`)."""
    try:
        number = float(value)
    except (TypeError, ValueError):
        return
    from core import workbook

    cell.number_format = integer_format if number.is_integer() else workbook.NUMBER_FORMAT
