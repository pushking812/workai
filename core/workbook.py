"""Правка книги как zip-архива: листы и таблицы, блок Power Query не теряется.

openpyxl для книг с запросами не годится: он стирает блок Power Query. Поэтому
книга правится как архив — те же приёмы, что в `core/query_builder.py` (список
файлов, справочник колонок, `Параметры`) и при записи листа `Ошибки` отчёта
ВОР+СО значениями из модели Python (`core/pq_model/sheets.py`).
"""

from __future__ import annotations

import datetime as dt
import os
import re
import zipfile
from typing import Any, Iterable, Mapping, Sequence
from xml.sax.saxutils import escape, unescape

DATE_STYLE = 1  # индекс стиля «дата» в шаблонах (им оформлен столбец ДатаИзм)
_BAD_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f]")
_ROW = re.compile(r'<row\b[^>]*\br="(\d+)"[^>]*?(?:/>|>.*?</row>)', re.DOTALL)
_TABLE_COLUMN = re.compile(r"<tableColumn\b[^>]*/>")
_TABLE_REF = re.compile(r'(<table\b[^>]*?\bref=")[^"]*(")')
_FILTER_REF = re.compile(r'(<autoFilter\b[^>]*?\bref=")[^"]*(")')


class WorkbookError(Exception):
    """В книге нет нужного листа или таблицы, либо книгу не удалось записать."""


def col_letter(index: int) -> str:
    """Номер столбца (с нуля) в букву: 0 -> A, 26 -> AA."""
    letters = ""
    index += 1
    while index:
        index, rest = divmod(index - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


def excel_serial(value: Any) -> int | None:
    """Дата -> серийный номер Excel: дата, строка «гггг-мм-дд» или готовое число."""
    if isinstance(value, (dt.datetime, dt.date)):
        day = value.date() if isinstance(value, dt.datetime) else value
        return (day - dt.date(1899, 12, 30)).days
    try:
        return (dt.date.fromisoformat(str(value)[:10]) - dt.date(1899, 12, 30)).days
    except ValueError:
        pass  # не дата: возможно, номер уже посчитан
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def _kind_of(value: Any) -> str:
    """Вид значения по его типу: `date`, `number` или `text`."""
    if isinstance(value, (dt.datetime, dt.date)):
        return "date"
    if isinstance(value, bool):
        return "text"
    if isinstance(value, (int, float)):
        return "number"
    return "text"


def _text_cell(ref: str, value: Any) -> str:
    text = escape(_BAD_XML.sub("", str(value)))
    return f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'


def cell(ref: str, kind: str, value: Any, date_style: int = DATE_STYLE) -> str:
    """Ячейка листа: `kind` — `text`, `int`, `number`, `date` или `auto` (по значению)."""
    if value is None or value == "":
        return ""
    if kind == "auto":
        kind = _kind_of(value)
    if kind == "date":
        serial = excel_serial(value)
        return f'<c r="{ref}" s="{date_style}"><v>{serial}</v></c>' if serial else ""
    if kind in ("int", "number"):
        try:
            number = float(value) if kind == "number" else int(value)
        except (TypeError, ValueError):
            pass  # не число (например, «Изм.X») — пишем как текст
        else:
            if isinstance(number, float) and not number.is_integer():
                return f'<c r="{ref}"><v>{number}</v></c>'
            return f'<c r="{ref}"><v>{int(number)}</v></c>'
    return _text_cell(ref, value)


def sheet_path(zf: zipfile.ZipFile, sheet_name: str) -> str:
    """Путь файла листа в архиве книги."""
    workbook_xml = zf.read("xl/workbook.xml").decode("utf-8")
    match = re.search(r'<sheet\b[^>]*\bname="%s"[^>]*/>' % re.escape(escape(sheet_name)), workbook_xml)
    if not match:
        raise WorkbookError(f"В книге нет листа «{sheet_name}»")
    rid = re.search(r'\br:id="([^"]+)"', match.group(0)).group(1)
    rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    for rel in re.findall(r"<Relationship\b[^>]*/>", rels):
        if re.search(r'\bId="%s"' % re.escape(rid), rel):
            target = re.search(r'\bTarget="([^"]+)"', rel).group(1)
            return target.lstrip("/") if target.startswith("/") else "xl/" + target
    raise WorkbookError(f"Не найден файл листа «{sheet_name}»")


def table_path(zf: zipfile.ZipFile, sheet_file: str, table_name: str) -> str:
    """Путь файла таблицы `table_name` на листе `sheet_file`."""
    rels_name = "xl/worksheets/_rels/%s.rels" % os.path.basename(sheet_file)
    if rels_name not in zf.namelist():
        raise WorkbookError(f"На листе нет таблицы «{table_name}»")
    rels = zf.read(rels_name).decode("utf-8")
    for target in re.findall(r'\bTarget="([^"]*tables/[^"]+)"', rels):
        path = "xl/" + target.replace("../", "")
        head = zf.read(path).decode("utf-8")
        if re.search(r'<table\b[^>]*\bname="%s"' % re.escape(table_name), head):
            return path
    raise WorkbookError(f"На листе нет таблицы «{table_name}»")


def table_columns(table_xml: str) -> list[str]:
    """Имена столбцов таблицы по её XML."""
    block = re.search(r"<tableColumns\b.*?</tableColumns>", table_xml, re.DOTALL)
    if not block:
        return []
    return [unescape(name) for name in re.findall(r'<tableColumn\b[^>]*?\bname="([^"]*)"', block.group(0))]


def table_header_row(table_xml: str) -> int:
    """Номер строки заголовка таблицы (начало её диапазона)."""
    match = re.search(r'<table\b[^>]*?\bref="[A-Z]+(\d+):', table_xml)
    if not match:
        raise WorkbookError("Не удалось прочитать диапазон таблицы")
    return int(match.group(1))


def add_date_style(styles_xml: str) -> tuple[str, int]:
    """Добавляет в стили книги формат «дата» и возвращает (xml, индекс нового стиля).

    Шаблон после пересохранения в Excel может потерять свой стиль даты или
    иметь на этом индексе другой формат, поэтому свой стиль добавляем всегда.
    """
    match = re.search(r'<cellXfs count="(\d+)"\s*>(.*?)</cellXfs>', styles_xml, re.S)
    if not match:
        return styles_xml, DATE_STYLE
    count = int(match.group(1))
    xf = '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    return (styles_xml[:match.start()] + f'<cellXfs count="{count + 1}">' + match.group(2) + xf
            + "</cellXfs>" + styles_xml[match.end():]), count


def _row_value(item: Any, key: str, index: int) -> Any:
    """Значение строки: словарь по имени поля или список по номеру столбца."""
    if isinstance(item, Mapping):
        return item.get(key)
    return item[index] if index < len(item) else None


def rewrite_sheet(
    xml: str,
    columns: Sequence[str],
    header_row: int,
    rows: Iterable[Any],
    kinds: Mapping[str, str] | None = None,
    keys: Mapping[str, str] | None = None,
    date_style: int = DATE_STYLE,
    widths: Mapping[int, int] | None = None,
    widths_from: int = 5,
) -> str:
    """Лист: строки до `header_row` остаются, дальше шапка `columns` и строки `rows`.

    `kinds` — вид значения по имени столбца (по умолчанию `auto`), `keys` — имя
    поля строки, если оно отличается от имени столбца, `widths` — ширины
    добавляемых столбцов начиная с `widths_from`.
    """
    columns = list(columns)
    rows = list(rows)
    kinds = kinds or {}
    keys = keys or {}
    kept = [
        match.group(0) for match in _ROW.finditer(xml)
        if int(re.search(r'\br="(\d+)"', match.group(0)).group(1)) < header_row
    ]
    span = f'spans="1:{len(columns)}"'
    header = "".join(cell(f"{col_letter(i)}{header_row}", "text", name) for i, name in enumerate(columns))
    body = [f'<row r="{header_row}" {span}>{header}</row>']
    for offset, item in enumerate(rows, 1):
        number = header_row + offset
        cells = "".join(
            cell(f"{col_letter(i)}{number}", kinds.get(name, "auto"),
                 _row_value(item, keys.get(name, name), i), date_style)
            for i, name in enumerate(columns)
        )
        body.append(f'<row r="{number}" {span}>{cells}</row>')
    sheet_data = "<sheetData>" + "".join(kept) + "".join(body) + "</sheetData>"
    xml = re.sub(r"<sheetData\b.*?</sheetData>|<sheetData\s*/>", lambda _m: sheet_data,
                 xml, count=1, flags=re.DOTALL)
    last = f"{col_letter(len(columns) - 1)}{header_row + len(rows)}"
    xml = re.sub(r'<dimension\b[^>]*/>', f'<dimension ref="A1:{last}"/>', xml, count=1)
    if widths:
        extra = "".join(
            f'<col min="{i + 1}" max="{i + 1}" width="{widths.get(i, 14)}" customWidth="1"/>'
            for i in range(widths_from, len(columns))
        )
        xml = re.sub(r"</cols>", lambda _m: extra + "</cols>", xml, count=1)
    return xml


def rewrite_table(xml: str, columns: Sequence[str], header_row: int, last_row: int) -> str:
    """Таблица: новый диапазон и автофильтр; столбцы шаблона сохраняются как есть.

    У таблиц-запросов (`tableType="queryTable"`) в столбцах лежат `queryTableFieldId`
    и `xr3:uid` — их нельзя терять, поэтому блок `<tableColumns>` переписывается
    только когда набор или порядок столбцов действительно другой.
    """
    columns = list(columns)
    ref = f"A{header_row}:{col_letter(len(columns) - 1)}{last_row}"
    xml = _TABLE_REF.sub(lambda m: m.group(1) + ref + m.group(2), xml, count=1)
    xml = _FILTER_REF.sub(lambda m: m.group(1) + ref + m.group(2), xml, count=1)
    if columns == table_columns(xml):
        return xml
    by_name: dict[str, str] = {}
    for item in _TABLE_COLUMN.findall(xml):
        match = re.search(r'\bname="([^"]*)"', item)
        if match:
            by_name.setdefault(unescape(match.group(1)), item)
    numbers = [int(x) for x in re.findall(r'<tableColumn\b[^>]*?\bid="(\d+)"', xml)] or [0]
    top = max(numbers)
    parts = []
    for name in columns:
        item = by_name.get(name)
        if item is None:
            top += 1
            item = f'<tableColumn id="{top}" name="{escape(name, {chr(34): "&quot;"})}"/>'
        parts.append(item)
    return re.sub(r"<tableColumns\b.*?</tableColumns>",
                  f'<tableColumns count="{len(columns)}">{"".join(parts)}</tableColumns>',
                  xml, count=1, flags=re.DOTALL)


def fill_table(
    path: str,
    sheet: str,
    table: str,
    columns: Sequence[str],
    rows: Iterable[Any],
    kinds: Mapping[str, str] | None = None,
) -> None:
    """В книге `path` заменяет строки таблицы `table` (лист `sheet`) на `rows`.

    `rows` — словари с ключами-именами столбцов или списки значений в порядке
    `columns`. Файл перезаписывается целиком, остальные части книги не меняются.
    """
    if not os.path.isfile(path):
        raise WorkbookError(f"Книга не найдена: {path}")
    rows = list(rows)
    tmp = path + ".tmp"
    try:
        with zipfile.ZipFile(path) as src:
            sheet_file = sheet_path(src, sheet)
            table_file = table_path(src, sheet_file, table)
            table_xml = src.read(table_file).decode("utf-8")
            header_row = table_header_row(table_xml)
            styles_xml, date_style = (add_date_style(src.read("xl/styles.xml").decode("utf-8"))
                                      if "xl/styles.xml" in src.namelist() else (None, DATE_STYLE))
            replaced = {
                sheet_file: rewrite_sheet(src.read(sheet_file).decode("utf-8"), columns, header_row,
                                          rows, kinds, date_style=date_style),
                table_file: rewrite_table(table_xml, columns, header_row, header_row + len(rows)),
            }
            if styles_xml is not None:
                replaced["xl/styles.xml"] = styles_xml
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    if info.filename in replaced:
                        data = replaced[info.filename].encode("utf-8")
                    dst.writestr(info, data)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
