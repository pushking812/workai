"""Общие части книг отчётов: листы `Метаданные`, `Данные`, `Ошибки`.

Книги комплекта (`core.kit_report`) и объединённые книги (`core.report_merge`)
собираются openpyxl с нуля — без шаблонов Power Query, поэтому ни запросов, ни
соединений, ни M-кода в отчётах нет. Общая часть вынесена сюда, чтобы оформление
всех отчётов было одинаковым: жирная шапка, таблица-список на листе `Данные`,
форматы дат и чисел (локаль проекта — только ru_RU).

Значения пишутся значениями, а не текстом: даты — `DD.MM.YYYY`, количества —
`#,##0.############`, целым — `#,##0` (иначе Excel оставляет запятую на конце).

Две типизации ячеек, потому что источники разные:

* `model_value`/`model_format` — книги комплекта и объединённые книги типов с
  моделью (ВОР, СО, КЖ): вывод модели Python (`core.pq_model`, `core.kzh`), где
  количества уже числа, `ДопКолВО`/`Масса1ЕдКг` — текст с единицами, а `ДатаИзм` —
  серийный номер Excel. Поэтому тип ячейки берётся по значению, а не по имени
  колонки;
* `typed`/`format_code` — объединённые книги типов без модели (СВОР и прочие):
  строки документов (`canonical`), наборы колонок заданы явно (`DATE_COLUMNS`,
  `NUMBER_COLUMNS`).
"""

from __future__ import annotations

import datetime as dt
import re
from typing import Any, Sequence

from core import pivot, workbook

SHEET_META = "Метаданные"
SHEET_DATA = "Данные"
SHEET_PIVOT = "Сводная"
SHEET_ERRORS = "Ошибки"
# Паспорт связи книги `ВОР+СО` (`core.pq_model.sheets.summary`); не путать со `Сводной`.
SHEET_SUMMARY = "Сводка"
# Замечаний нет — так пишется лист `Ошибки` (объединённые книги и книги ВОР/СО).
NO_ERRORS = "Замечаний нет"
# Столбцы объединённых книг, которые пишутся значениями, а не текстом.
DATE_COLUMNS = frozenset({"ДатаИзм"})
NUMBER_COLUMNS = frozenset({"КолВо", "ДопКолВО", "Масса1ЕдКг", "СО_КолВо", "СО_Справочно"})


def safe(name: Any) -> str:
    """Имя файла из типа отчёта: без символов, запрещённых в именах файлов."""
    cleaned = re.sub(r'[\\/:*?"<>|\s]+', "_", str(name or "")).strip("_")
    return cleaned or "отчет"


def typed(name: str, value: Any) -> Any:
    """Значение ячейки листа `Данные`: дата и количества — значениями, не текстом."""
    if name in DATE_COLUMNS:
        day = pivot.as_date(value)
        return day if day is not None else value
    if name in NUMBER_COLUMNS:
        number = pivot.as_number(value)
        return number if number is not None else value
    return value


def format_code(name: str, value: Any) -> str | None:
    """Код формата ячейки листа `Данные`: дата `DD.MM.YYYY`, количества — числом."""
    if name in DATE_COLUMNS:
        return workbook.DATE_FORMAT
    if name in NUMBER_COLUMNS:
        number = pivot.as_number(value)
        if number is None:
            return None
        return (workbook.INTEGER_FORMAT if float(number).is_integer()
                else workbook.NUMBER_FORMAT)
    return None


def _apply(sheet: Any, header: Sequence[str], rows_count: int, code_for) -> None:
    """Форматы по колонкам листа: `code_for(имя, значение)` -> код формата или None."""
    for index, name in enumerate(header, 1):
        for number in range(2, rows_count + 2):
            cell = sheet.cell(row=number, column=index)
            if cell.value is None:
                continue
            code = code_for(name, cell.value)
            if code:
                cell.number_format = code


def apply_formats(sheet: Any, header: Sequence[str], rows_count: int) -> None:
    """Форматы листа `Данные` объединённой книги: дата `DD.MM.YYYY`, количества числом."""
    _apply(sheet, header, rows_count, format_code)


def model_value(name: str, value: Any) -> Any:
    """Значение листа `Данные` из вывода модели: `ДатаИзм` — датой, остальное как есть."""
    if name in DATE_COLUMNS:
        day = pivot.as_date(value)
        return day if day is not None else value
    return value


def model_format(name: str, value: Any) -> str | None:
    """Формат ячейки модели: дата `DD.MM.YYYY`, числа — числом (`INTEGER_FORMAT` целым).

    Тип берётся по значению: модель уже разобрала количества, а `ДопКолВО` и
    `Масса1ЕдКг` остаются текстом с единицами — их форматом числа не трогаем.
    """
    if name in DATE_COLUMNS and isinstance(value, (dt.date, dt.datetime)):
        return workbook.DATE_FORMAT
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    return (workbook.INTEGER_FORMAT if float(value).is_integer()
            else workbook.NUMBER_FORMAT)


def apply_model_formats(sheet: Any, header: Sequence[str], rows_count: int) -> None:
    """Форматы листа `Данные` книги комплекта: даты и числа значениями."""
    _apply(sheet, header, rows_count, model_format)


def ref(column_count: int, row_count: int) -> str:
    """Диапазон таблицы-списка: шапка плюс `row_count` строк данных."""
    from openpyxl.utils import get_column_letter

    return "A1:%s%d" % (get_column_letter(max(column_count, 1)), row_count + 1)


def add_data_table(sheet: Any, column_count: int, row_count: int, name: str) -> None:
    """Таблица-список листа (заливка строк как у `Данные`); имя не совпадает с листом.

    Таблица из одной шапки не открывается в Excel (`0x800A03EC`), поэтому лист
    всегда держит хотя бы одну строку данных (`row_count >= 1`).
    """
    from openpyxl.worksheet.table import Table, TableStyleInfo

    table = Table(displayName=name, ref=ref(column_count, max(row_count, 1)))
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    sheet.add_table(table)


def bold_header(sheet: Any) -> None:
    """Жирная шапка листа — общий вид всех листов отчёта."""
    from openpyxl.styles import Font

    for cell in sheet[1]:
        cell.font = Font(bold=True)


def wrap_line_breaks(sheet: Any) -> int:
    """Перенос текста в ячейках, где значение набрано в несколько строк.

    Такие значения приходят из таблицы внутри ячейки документа (состав
    комплекта «… в составе:»): строки состава остаются строками. Остальные
    ячейки не трогаются — вид книг не меняется.
    """
    from openpyxl.styles import Alignment

    wrapped = 0
    for row in sheet.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and "\n" in cell.value:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                wrapped += 1
    return wrapped


# Колонка пути разделов листа `Данные` (`core.pq_model`): уровни через « | ».
SECTION_COLUMN = "Раздел"
# Excel не поддерживает больше 7 уровней структуры.
SECTION_MAX_LEVEL = 7


def section_level(value: Any) -> int:
    """Уровень раздела по пути колонки `Раздел`: «Оборудование | Шкафы» -> 2."""
    parts = [part for part in str(value or "").split("|") if part.strip()]
    return min(len(parts), SECTION_MAX_LEVEL)


def apply_section_levels(sheet: Any, header: Sequence[str], rows_count: int) -> int:
    """Структура листа `Данные`: строки сворачиваются по уровням разделов.

    Уровень строки — число уровней в пути `Раздел`: строки одного раздела
    складываются в группу, вложенные — на уровень глубже. Заголовок группы
    стоит выше строк (`summaryBelow=false`), как в листе `Сводная`. У книги
    без колонки `Раздел` (КЖ, «Связь_ВОР_СО» без разметки) лист не меняется.
    Возвращает самый глубокий выставленный уровень (0 — структуры нет).
    """
    header = list(header or [])
    if SECTION_COLUMN not in header:
        return 0
    column = header.index(SECTION_COLUMN) + 1
    deepest = 0
    for number in range(2, max(rows_count, 1) + 2):
        level = section_level(sheet.cell(row=number, column=column).value)
        if level:
            sheet.row_dimensions[number].outline_level = level
            deepest = max(deepest, level)
    if deepest:
        sheet.sheet_properties.outlinePr.summaryBelow = False
        sheet.sheet_format.outlineLevelRow = deepest
    return deepest

