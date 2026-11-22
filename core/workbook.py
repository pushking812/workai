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
# Код формата даты. В файле книги коды только латиницей: проверено на Excel 2016
# (ru-RU) — код «ДД.ММ.ГГГГ» выводится буквально («ДД46162,ММ,ГГГГ»), а
# ``DD.MM.YYYY`` даёт 20.05.2026. Локаль проекта — только ru_RU.
DATE_FORMAT = "DD.MM.YYYY"
# Числовые форматы (локаль ru_RU): у дробей запятая и пробел между группами.
# Целым нужен отдельный код: с дробной частью Excel оставляет запятую на конце
# (проверено на Excel 2016: формат `#,##0.###` и число 10 дают «10,»).
NUMBER_FORMAT = "#,##0.############"
INTEGER_FORMAT = "#,##0"
_BAD_XML = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f]")
_ROW = re.compile(r'<row\b[^>]*\br="(\d+)"[^>]*?(?:/>|>.*?</row>)', re.DOTALL)
_TABLE_COLUMN = re.compile(r"<tableColumn\b[^>]*/>")
_TABLE_REF = re.compile(r'(<table\b[^>]*?\bref=")[^"]*(")')
_FILTER_REF = re.compile(r'(<autoFilter\b[^>]*?\bref=")[^"]*(")')
_SHEET = re.compile(r'<sheet\b[^>]*?\bname="([^"]*)"[^>]*/>')
_DEFINED_NAME = re.compile(r"<definedName\b([^>]*)>([^<]*)</definedName>")
_NAME_ATTR = re.compile(r'\bname="([^"]*)"')
_RANGE_TAIL = re.compile(r"(\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+)$")
_REFRESH_ON_LOAD = re.compile(r'\s+refreshOnLoad="[^"]*"')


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


def _text_cell(ref: str, value: Any, style: int | None = None) -> str:
    text = escape(_BAD_XML.sub("", str(value)))
    attr = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{attr} t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'


def cell(ref: str, kind: str, value: Any, date_style: int = DATE_STYLE,
         style: int | None = None) -> str:
    """Ячейка листа: `kind` — `text`, `int`, `number`, `date` или `auto` (по значению).

    `style` — индекс стиля из `xl/styles.xml` (`add_style`); по умолчанию стиль книги.
    """
    if value is None or value == "":
        return ""
    if kind == "auto":
        kind = _kind_of(value)
    if kind == "date":
        serial = excel_serial(value)
        index = style if style is not None else date_style
        return f'<c r="{ref}" s="{index}"><v>{serial}</v></c>' if serial else ""
    if kind in ("int", "number"):
        try:
            number = float(value) if kind == "number" else int(value)
        except (TypeError, ValueError):
            pass  # не число (например, «Изм.X») — пишем как текст
        else:
            attr = f' s="{style}"' if style else ""
            if isinstance(number, float) and not number.is_integer():
                return f'<c r="{ref}"{attr}><v>{number}</v></c>'
            return f'<c r="{ref}"{attr}><v>{int(number)}</v></c>'
    return _text_cell(ref, value, style)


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


_NUM_FMTS = re.compile(r'<numFmts count="(\d+)"([^>]*)>(.*?)</numFmts>', re.S)
_NUM_FMT = re.compile(r'<numFmt\b[^>]*?numFmtId="(\d+)"[^>]*?formatCode="([^"]*)"[^>]*/>')
_STYLE_SHEET = re.compile(r"<styleSheet\b[^>]*>")


def register_number_format(styles_xml: str, code: str) -> tuple[str, int]:
    """Регистрирует код формата в `xl/styles.xml` и возвращает (xml, numFmtId).

    Свои коды начинаются с 164 (0–163 — встроенные). Если код уже есть, берётся
    его идентификатор: лист, который пишется несколько раз, не плодит форматы.
    """
    match = _NUM_FMTS.search(styles_xml)
    if not match:
        # openpyxl пишет пустой блок парным тегом без содержимого: `<numFmts count="0"/>`
        empty = re.search(r'<numFmts count="0"\s*/>', styles_xml)
        block = f'<numFmts count="1"><numFmt numFmtId="164" formatCode="{escape(code)}"/></numFmts>'
        if empty:
            return styles_xml[:empty.start()] + block + styles_xml[empty.end():], 164
        head = _STYLE_SHEET.search(styles_xml)
        if not head:
            raise WorkbookError("В книге нет блока стилей (xl/styles.xml)")
        return styles_xml[:head.end()] + block + styles_xml[head.end():], 164
    for fmt_id, fmt_code in _NUM_FMT.findall(match.group(3)):
        if unescape(fmt_code) == code:
            return styles_xml, int(fmt_id)
    same = [int(fmt_id) for fmt_id, _code in _NUM_FMT.findall(match.group(3))]
    new_id = max([163] + same) + 1
    item = f'<numFmt numFmtId="{new_id}" formatCode="{escape(code)}"/>'
    block = (f'<numFmts count="{int(match.group(1)) + 1}"{match.group(2)}>'
             f'{match.group(3)}{item}</numFmts>')
    return styles_xml[:match.start()] + block + styles_xml[match.end():], new_id


def add_date_style(styles_xml: str) -> tuple[str, int]:
    """Добавляет в стили книги формат даты `DATE_FORMAT`; возвращает (xml, индекс стиля).

    Шаблон после пересохранения в Excel может потерять свой стиль даты или
    иметь на этом индексе другой формат, поэтому свой стиль добавляем всегда.
    Код формата — русскими буквами: латинский в русском Excel выводится текстом.
    """
    match = re.search(r'<cellXfs count="(\d+)"\s*>(.*?)</cellXfs>', styles_xml, re.S)
    if not match:
        return styles_xml, DATE_STYLE
    styles_xml, fmt_id = register_number_format(styles_xml, DATE_FORMAT)
    match = re.search(r'<cellXfs count="(\d+)"\s*>(.*?)</cellXfs>', styles_xml, re.S)
    count = int(match.group(1))
    xf = (f'<xf numFmtId="{fmt_id}" fontId="0" fillId="0" borderId="0" xfId="0" '
          'applyNumberFormat="1"/>')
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


def sheet_index(workbook_xml: str, sheet: str) -> int | None:
    """Номер листа в книге (с нуля) — то, что Excel кладёт в `localSheetId`."""
    names = [unescape(match.group(1)) for match in _SHEET.finditer(workbook_xml)]
    return names.index(sheet) if sheet in names else None


def absolute_range(ref: str) -> str:
    """`A1:L11` -> `$A$1:$L$11`: так диапазон записывается в имени книги."""
    return ":".join("$" + re.sub(r"([A-Z]+)(\d+)", r"\1$\2", part) for part in ref.split(":"))


def sync_external_name(workbook_xml: str, sheet: str, ref: str) -> str:
    """Имя внешнего диапазона запроса (`ExternalData_N`) листа приводит к диапазону таблицы.

    У таблицы-запроса Excel сверяет имя `ExternalData_N` (`localSheetId` = номер
    листа) с диапазоном таблицы. Разошлись — при открытии книгу «лечат», выбрасывают
    часть `queryTables/queryTableN.xml`, а COM отдаёт 0x800A03EC. Имя листа в
    значении (с кавычками, если нужно) берётся из книги, меняется только диапазон.
    """
    index = sheet_index(workbook_xml, sheet)
    if index is None:
        return workbook_xml

    def replace(match: re.Match) -> str:
        attrs, value = match.group(1), match.group(2)
        if ('name="ExternalData_' not in attrs or f'localSheetId="{index}"' not in attrs
                or "!" not in value):
            return match.group(0)
        return match.group(0).replace(value, _RANGE_TAIL.sub(absolute_range(ref), value), 1)

    return _DEFINED_NAME.sub(replace, workbook_xml)


def defined_name(workbook_xml: str, name: str) -> str | None:
    """Значение имени книги `name` (например, маркера версии шаблона); None, если имени нет."""
    for match in _DEFINED_NAME.finditer(workbook_xml):
        found = _NAME_ATTR.search(match.group(1))
        if found and unescape(found.group(1)) == name:
            return unescape(match.group(2))
    return None


def with_defined_name(workbook_xml: str, name: str, value: str) -> str:
    """`workbook.xml` с именем книги `name` = `value` (константа); прежнее значение заменяется.

    Имя нужно для маркера версии шаблона: оно живёт в самой книге и переходит в каждую
    её копию. Атрибуты существующего имени (например, `hidden`) сохраняются, меняется
    только значение. Новый блок `<definedNames>` ставится перед `<calcPr>` — так
    требует порядок элементов в `xl/workbook.xml`.
    """
    value = escape(value)
    pattern = re.compile(r'<definedName\b[^>]*?\bname="%s"[^>]*>[^<]*</definedName>'
                         % re.escape(escape(name)))

    def replace(match: re.Match) -> str:
        element = match.group(0)
        return element[:element.index(">") + 1] + value + "</definedName>"

    if pattern.search(workbook_xml):
        return pattern.sub(replace, workbook_xml, count=1)
    element = f'<definedName name="{escape(name)}">{value}</definedName>'
    if "</definedNames>" in workbook_xml:
        return workbook_xml.replace("</definedNames>", element + "</definedNames>", 1)
    block = f"<definedNames>{element}</definedNames>"
    for anchor in ("<calcPr", "</workbook>"):
        if anchor in workbook_xml:
            return workbook_xml.replace(anchor, block + anchor, 1)
    raise WorkbookError("в xl/workbook.xml нет ни <calcPr>, ни </workbook>")


def get_defined_name(path: str, name: str) -> str | None:
    """Значение имени книги по файлу; None, если книги или имени нет."""
    if not os.path.isfile(path):
        raise WorkbookError(f"Книга не найдена: {path}")
    with zipfile.ZipFile(path) as src:
        if "xl/workbook.xml" not in src.namelist():
            return None
        return defined_name(src.read("xl/workbook.xml").decode("utf-8"), name)


def set_defined_name(path: str, name: str, value: str) -> bool:
    """Ставит имя книги `name` со значением `value`; True, если файл изменился.

    Правится только `xl/workbook.xml` — книга остаётся рабочим архивом с блоком
    Power Query (openpyxl его теряет).
    """
    if not os.path.isfile(path):
        raise WorkbookError(f"Книга не найдена: {path}")
    tmp = path + ".tmp"
    try:
        with zipfile.ZipFile(path) as src:
            if "xl/workbook.xml" not in src.namelist():
                raise WorkbookError(f"В книге нет xl/workbook.xml: {path}")
            before = src.read("xl/workbook.xml").decode("utf-8")
            after = with_defined_name(before, name, value)
            if after == before:
                return False
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    if info.filename == "xl/workbook.xml":
                        data = after.encode("utf-8")
                    dst.writestr(info, data)
        os.replace(tmp, path)
        return True
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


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
    `columns`. Файл перезаписывается целиком; кроме листа и таблицы правится имя
    внешнего диапазона запроса этого листа (`sync_external_name`), иначе Excel
    не открывает книгу.
    """
    if not os.path.isfile(path):
        raise WorkbookError(f"Книга не найдена: {path}")
    # таблица из одной шапки: Excel такую книгу не открывает — держим одну пустую строку
    rows = list(rows) or [{}]
    tmp = path + ".tmp"
    try:
        with zipfile.ZipFile(path) as src:
            sheet_file = sheet_path(src, sheet)
            table_file = table_path(src, sheet_file, table)
            table_xml = src.read(table_file).decode("utf-8")
            header_row = table_header_row(table_xml)
            last_row = header_row + len(rows)
            styles_xml, date_style = (add_date_style(src.read("xl/styles.xml").decode("utf-8"))
                                      if "xl/styles.xml" in src.namelist() else (None, DATE_STYLE))
            replaced = {
                sheet_file: rewrite_sheet(src.read(sheet_file).decode("utf-8"), columns, header_row,
                                          rows, kinds, date_style=date_style),
                table_file: rewrite_table(table_xml, columns, header_row, last_row),
            }
            if "xl/workbook.xml" in src.namelist():
                book_xml = src.read("xl/workbook.xml").decode("utf-8")
                synced = sync_external_name(book_xml, sheet,
                                            f"A{header_row}:{col_letter(len(columns) - 1)}{last_row}")
                if synced != book_xml:
                    replaced["xl/workbook.xml"] = synced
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


def disable_refresh_on_load(path: str) -> bool:
    """Выключает автообновление запросов при открытии книги (`refreshOnLoad` в `xl/connections.xml`).

    Собранная книга уже содержит строки результатов, посчитанные моделью Python,
    поэтому Excel открывает её сразу и без предупреждений о подключениях. Сами
    запросы, соединения и M-код остаются: «Обновить все» в Excel по-прежнему
    пересчитает книгу. Возвращает `True`, если что-то изменилось.
    """
    if not os.path.isfile(path):
        raise WorkbookError(f"Книга не найдена: {path}")
    tmp = path + ".tmp"
    try:
        with zipfile.ZipFile(path) as src:
            if "xl/connections.xml" not in src.namelist():
                return False
            before = src.read("xl/connections.xml").decode("utf-8")
            after = _REFRESH_ON_LOAD.sub("", before)
            if after == before:
                return False
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    if info.filename == "xl/connections.xml":
                        data = after.encode("utf-8")
                    dst.writestr(info, data)
        os.replace(tmp, path)
        return True
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


SHEET_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
TABLE_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"
SHEET_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
TABLE_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"
_XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def _max_index(names: Iterable[str], pattern: str) -> int:
    """Наибольший номер по шаблону `pattern` (в нём одна группа для номера) среди файлов архива."""
    regex = re.compile(pattern % r"(\d+)")
    numbers = [int(match.group(1)) for name in names if (match := regex.match(name))]
    return max(numbers or [0])


def _has_sheet(path: str, sheet: str) -> bool:
    """Есть ли в книге лист `sheet`."""
    with zipfile.ZipFile(path) as zf:
        workbook_xml = zf.read("xl/workbook.xml").decode("utf-8")
    return bool(re.search(r'<sheet\b[^>]*\bname="%s"' % re.escape(escape(sheet)), workbook_xml))


def _extend_empty_table(path: str, sheet: str, table: str) -> bool:
    """Добавляет таблице `table` пустую строку, если в ней только шапка.

    Книгу с таблицей из одной строки заголовка Excel не открывает (COM отдаёт
    0x800A03EC «Невозможно получить свойство Open класса Workbooks»), поэтому в
    таблице всегда есть хотя бы одна строка данных — пустая, пока её не заполнит Python.
    """
    tmp = path + ".tmp"
    try:
        with zipfile.ZipFile(path) as src:
            sheet_file = sheet_path(src, sheet)
            table_file = table_path(src, sheet_file, table)
            table_xml = src.read(table_file).decode("utf-8")
            header_row = table_header_row(table_xml)
            ref = re.search(r'<table\b[^>]*?\bref="[A-Z]+(\d+):[A-Z]+(\d+)"', table_xml)
            if not ref or int(ref.group(2)) > header_row:
                return False
            columns = table_columns(table_xml)
            replaced = {
                sheet_file: rewrite_sheet(src.read(sheet_file).decode("utf-8"), columns, header_row, [{}]),
                table_file: rewrite_table(table_xml, columns, header_row, header_row + 1),
            }
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    if info.filename in replaced:
                        data = replaced[info.filename].encode("utf-8")
                    dst.writestr(info, data)
        os.replace(tmp, path)
        return True
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def has_sheet(path: str, sheet: str) -> bool:
    """Есть ли в книге лист `sheet` (книга правится как zip, openpyxl не нужен)."""
    if not os.path.isfile(path):
        raise WorkbookError(f"Книга не найдена: {path}")
    return _has_sheet(path, sheet)


def ensure_table(path: str, sheet: str, table: str, columns: Sequence[str]) -> bool:
    """Добавляет лист `sheet` с таблицей `table` (шапка `columns` и пустая строка 2), если их нет.

    Возвращает True, если лист добавлен или дополнен пустой строкой (таблицу из одной
    шапки Excel не открывает). Остальное в книге не меняется: запросы Power Query, листы
    и таблицы остаются как есть. Нужно для листа `ДанныеДокументов`, который читает Power
    Query вместо CSV (этап 4): шаблоны `*.xlsx` в `.gitignore`, поэтому лист добавляется
    воспроизводимо этим кодом, а не руками в Excel.
    """
    columns = list(columns)
    if not columns:
        raise WorkbookError("Не заданы столбцы нового листа")
    if not os.path.isfile(path):
        raise WorkbookError(f"Книга не найдена: {path}")
    if _has_sheet(path, sheet):
        # лист есть: следим, чтобы таблица не осталась из одной шапки
        return _extend_empty_table(path, sheet, table)
    tmp = path + ".tmp"
    try:
        with zipfile.ZipFile(path) as src:
            names = src.namelist()
            workbook_xml = src.read("xl/workbook.xml").decode("utf-8")
            sheet_no = _max_index(names, r"xl/worksheets/sheet%s\.xml$") + 1
            table_no = _max_index(names, r"xl/tables/table%s\.xml$") + 1
            sheet_file = f"xl/worksheets/sheet{sheet_no}.xml"
            table_file = f"xl/tables/table{table_no}.xml"
            sheet_rels = "xl/worksheets/_rels/%s.rels" % os.path.basename(sheet_file)
            table_ids = [int(x) for x in re.findall(r'<table\b[^>]*?\bid="(\d+)"', "".join(
                src.read(name).decode("utf-8") for name in names
                if re.match(r"xl/tables/table\d+\.xml$", name)))]
            table_id = max(table_ids or [0]) + 1
            workbook_ids = [int(x) for x in re.findall(r'<sheet\b[^>]*?\bsheetId="(\d+)"', workbook_xml)]
            sheet_id = max(workbook_ids or [0]) + 1
            rels_xml = src.read("xl/_rels/workbook.xml.rels").decode("utf-8")
            rel_ids = [int(x) for x in re.findall(r'\bId="rId(\d+)"', rels_xml)]
            rel_id = "rId%d" % (max(rel_ids or [0]) + 1)

            span = f'spans="1:{len(columns)}"'
            head = "".join(cell(f"{col_letter(i)}1", "text", name) for i, name in enumerate(columns))
            # строка 2 — пустая: таблицу из одной шапки Excel не открывает
            last = f"{col_letter(len(columns) - 1)}2"
            new_sheet = (_XML_HEAD + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
                         ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                         f'<dimension ref="A1:{last}"/>'
                         '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'
                         '<sheetFormatPr defaultRowHeight="15"/>'
                         f'<sheetData><row r="1" {span}>{head}</row><row r="2" {span}/></sheetData>'
                         '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
                         '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>'
                         '</worksheet>')
            table_columns = "".join(
                '<tableColumn id="%d" name="%s"/>' % (i, escape(name, {chr(34): "&quot;"}))
                for i, name in enumerate(columns, 1))
            new_table = (_XML_HEAD + '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
                         f' id="{table_id}" name="{escape(table)}" displayName="{escape(table)}"'
                         f' ref="A1:{last}" totalsRowShown="0"><autoFilter ref="A1:{last}"/>'
                         f'<tableColumns count="{len(columns)}">{table_columns}</tableColumns>'
                         '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0"'
                         ' showRowStripes="1" showColumnStripes="0"/></table>')
            new_sheet_rels = (_XML_HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
                               f'relationships"><Relationship Id="rId1" Type="{TABLE_REL}"'
                               f' Target="../tables/table{table_no}.xml"/></Relationships>')
            replaced = {
                "xl/workbook.xml": workbook_xml.replace(
                    "</sheets>",
                    f'<sheet name="{escape(sheet)}" sheetId="{sheet_id}" r:id="{rel_id}"/></sheets>', 1),
                "xl/_rels/workbook.xml.rels": rels_xml.replace(
                    "</Relationships>",
                    f'<Relationship Id="{rel_id}" Type="{SHEET_REL}"'
                    f' Target="worksheets/sheet{sheet_no}.xml"/></Relationships>', 1),
                "[Content_Types].xml": src.read("[Content_Types].xml").decode("utf-8").replace(
                    "</Types>",
                    f'<Override PartName="/{sheet_file}" ContentType="{SHEET_CT}"/>'
                    f'<Override PartName="/{table_file}" ContentType="{TABLE_CT}"/></Types>', 1),
            }
            added = {sheet_file: new_sheet.encode("utf-8"), table_file: new_table.encode("utf-8"),
                     sheet_rels: new_sheet_rels.encode("utf-8")}
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    if info.filename in replaced:
                        data = replaced[info.filename].encode("utf-8")
                    dst.writestr(info, data)
                for name, data in added.items():
                    dst.writestr(name, data)
        os.replace(tmp, path)
        return True
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


_STYLES_FONTS = re.compile(r'<fonts count="(\d+)"([^>]*)>(.*?)</fonts>', re.S)
_STYLES_FILLS = re.compile(r'<fills count="(\d+)"([^>]*)>(.*?)</fills>', re.S)
_STYLES_XFS = re.compile(r'<cellXfs count="(\d+)"([^>]*)>(.*?)</cellXfs>', re.S)


def add_style(styles_xml: str, *, bold: bool = False, italic: bool = False,
              fill: str | None = None, horizontal: str | None = None,
              indent: int = 0, vertical: str = "top",
              color: str | None = None,
              num_fmt: str | None = None) -> tuple[str, int]:
    """Добавляет в `xl/styles.xml` шрифт, заливку, выравнивание и формат числа.

    Возвращает (xml, индекс стиля). Нужно листу, который Python пишет значениями
    (`write_values_sheet`): книгу правим как zip, поэтому оформление добавляем
    сами, а не через openpyxl. `fill` — цвет RGB вида `FFDDEBF7` (заливка
    сплошная), `color` — цвет текста, `num_fmt` — код числового формата.
    """
    tone = ('<color rgb="%s"/>' % color) if color else '<color theme="1"/>'
    font = ("<font>%s%s<sz val=\"11\"/>%s<name val=\"Calibri\"/><family val=\"2\"/></font>"
            % ("<b/>" if bold else "", "<i/>" if italic else "", tone))
    match = _STYLES_FONTS.search(styles_xml)
    if not match:
        raise WorkbookError("В книге нет блока шрифтов (xl/styles.xml)")
    font_id = int(match.group(1))
    styles_xml = (styles_xml[:match.start()]
                  + f'<fonts count="{font_id + 1}"{match.group(2)}>{match.group(3)}{font}</fonts>'
                  + styles_xml[match.end():])

    fill_id = 0
    if fill:
        match = _STYLES_FILLS.search(styles_xml)
        if not match:
            raise WorkbookError("В книге нет блока заливок (xl/styles.xml)")
        fill_id = int(match.group(1))
        new_fill = ('<fill><patternFill patternType="solid"><fgColor rgb="%s"/>'
                    '<bgColor indexed="64"/></patternFill></fill>' % fill)
        styles_xml = (styles_xml[:match.start()]
                      + f'<fills count="{fill_id + 1}"{match.group(2)}>{match.group(3)}{new_fill}</fills>'
                      + styles_xml[match.end():])

    num_fmt_id = 0
    if num_fmt:
        styles_xml, num_fmt_id = register_number_format(styles_xml, num_fmt)
    match = _STYLES_XFS.search(styles_xml)
    if not match:
        raise WorkbookError("В книге нет блока форматов ячеек (xl/styles.xml)")
    style_id = int(match.group(1))
    alignment = ""
    if horizontal or indent or vertical != "top":
        parts = [f'vertical="{vertical}"']
        if horizontal:
            parts.insert(0, f'horizontal="{horizontal}"')
        if indent:
            parts.append(f'indent="{indent}"')
        alignment = "<alignment %s/>" % " ".join(parts)
    xf = ('<xf numFmtId="%d" fontId="%d" fillId="%d" borderId="0" xfId="0"'
          ' applyFont="1" applyFill="%d" applyNumberFormat="%d" applyAlignment="1">%s</xf>'
          % (num_fmt_id, font_id, fill_id, 1 if fill else 0, 1 if num_fmt else 0, alignment))
    styles_xml = (styles_xml[:match.start()]
                  + f'<cellXfs count="{style_id + 1}"{match.group(2)}>{match.group(3)}{xf}</cellXfs>'
                  + styles_xml[match.end():])
    return styles_xml, style_id


_COLS_BLOCK = re.compile(r"<cols\b.*?</cols>|<cols\s*/>", re.S)
_SHEET_PR = re.compile(r"<sheetPr\b[^>]*?/>|<sheetPr\b[^>]*?>.*?</sheetPr>", re.S)
_OUTLINE_PR = re.compile(r"<outlinePr\b[^>]*?/>")


def _outline_sheet_pr(xml: str) -> str:
    """`sheetPr` с `outlinePr summaryBelow="0"`: строка-заголовок группы стоит выше строк группы."""
    found = _SHEET_PR.search(xml)
    if not found:
        return xml.replace("<dimension", '<sheetPr><outlinePr summaryBelow="0"/></sheetPr><dimension', 1)
    block = found.group(0)
    if _OUTLINE_PR.search(block):
        new = _OUTLINE_PR.sub('<outlinePr summaryBelow="0"/>', block, count=1)
    elif block.endswith("/>"):
        new = block[:-2] + '><outlinePr summaryBelow="0"/></sheetPr>'
    else:
        head = block.split(">", 1)[0] + ">"
        new = head + '<outlinePr summaryBelow="0"/>' + block[len(head):]
    return xml[:found.start()] + new + xml[found.end():]


def write_values_sheet(
    path: str,
    sheet: str,
    rows: Sequence[Mapping[str, Any]],
    style_plan: Mapping[str, Mapping[str, Any]] | None = None,
    widths: Sequence[int] | None = None,
    header_height: float | None = None,
) -> None:
    """Лист книги заменяется значениями с уровнями «Структуры».

    Строка — словарь `{"cells": [(вид, значение[, имя стиля]), ...], "style": имя,
    "level": n, "height": h}`; `вид` — `text` или `number`. `style_plan` — имя
    стиля -> параметры `add_style` (`bold`, `italic`, `fill`, `horizontal`,
    `indent`). Ширины берутся из `widths`, высота шапки — `header_height`.
    Остальные листы, таблицы и блок Power Query не трогаются: книга правится как zip.
    """
    if not os.path.isfile(path):
        raise WorkbookError(f"Книга не найдена: {path}")
    rows = list(rows)
    if not rows:
        raise WorkbookError("Нет строк для листа")
    tmp = path + ".tmp"
    try:
        with zipfile.ZipFile(path) as src:
            sheet_file = sheet_path(src, sheet)
            sheet_xml = src.read(sheet_file).decode("utf-8")
            styles_xml = src.read("xl/styles.xml").decode("utf-8")
            styles: dict[str, int] = {}
            for name, options in (style_plan or {}).items():
                styles_xml, styles[name] = add_style(styles_xml, **options)
            body = []
            width = max(len(row.get("cells") or ()) for row in rows)
            span = f'spans="1:{width}"'
            for number, row in enumerate(rows, 1):
                attrs = []
                level = int(row.get("level") or 0)
                if level:
                    attrs.append(f'outlineLevel="{level}"')
                height = row.get("height") or (header_height if number == 1 else None)
                if height:
                    attrs.append(f'ht="{height}" customHeight="1"')
                cells = []
                for index, spec in enumerate(row.get("cells") or ()):
                    kind, value = spec[0], spec[1]
                    style_name = spec[2] if len(spec) > 2 else row.get("style")
                    style_id = styles.get(style_name) if style_name else None
                    cells.append(cell(f"{col_letter(index)}{number}", kind, value, style=style_id))
                body.append(f'<row r="{number}" {span}{"".join(" " + a for a in attrs)}>'
                            f'{"".join(cells)}</row>')
            sheet_xml = re.sub(r"<sheetData\b.*?</sheetData>|<sheetData\s*/>",
                               lambda _m: "<sheetData>" + "".join(body) + "</sheetData>",
                               sheet_xml, count=1, flags=re.DOTALL)
            last = f"{col_letter(width - 1)}{len(rows)}"
            sheet_xml = re.sub(r"<dimension\b[^>]*/>", f'<dimension ref="A1:{last}"/>', sheet_xml, count=1)
            sheet_xml = _outline_sheet_pr(sheet_xml)
            if widths:
                cols = "".join(
                    f'<col min="{i + 1}" max="{i + 1}" width="{value}" customWidth="1"/>'
                    for i, value in enumerate(widths))
                block = f"<cols>{cols}</cols>"
                if _COLS_BLOCK.search(sheet_xml):
                    sheet_xml = _COLS_BLOCK.sub(lambda _m: block, sheet_xml, count=1)
                else:
                    sheet_xml = sheet_xml.replace("<sheetData", block + "<sheetData", 1)
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    if info.filename == sheet_file:
                        data = sheet_xml.encode("utf-8")
                    elif info.filename == "xl/styles.xml":
                        data = styles_xml.encode("utf-8")
                    dst.writestr(info, data)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


_RELATION = re.compile(r"<Relationship\b[^>]*/>")
_REL_TYPE = re.compile(r'Type="([^"]+)"')
_REL_TARGET = re.compile(r'Target="([^"]+)"')
_CONNECTION = re.compile(r"<connection\b.*?</connection>", re.S)
_PIVOT_CACHES = re.compile(r"<pivotCaches\b.*?</pivotCaches>", re.S)
# Отношения, которые относятся к сводной на модели данных (её части снимаем).
_PIVOT_REL_SUFFIXES = ("/pivotTable", "/slicer", "/timeline")
_XML_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def _rels_part(rels_name: str) -> str:
    """`xl/worksheets/_rels/sheet1.xml.rels` -> `xl/worksheets/sheet1.xml`."""
    return rels_name.replace("/_rels/", "/")[: -len(".rels")]


def _part_of(part: str, target: str) -> str:
    """Путь части по `Target` отношения (относительно папки части)."""
    if target.startswith("/"):
        return target.lstrip("/")
    return os.path.normpath(os.path.join(os.path.dirname(part), target)).replace("\\", "/")


def drop_data_model(path: str) -> list[str]:
    """Убирает из книги сводную на модели данных и саму модель.

    Лист `Сводная` пишет Python значениями (`core/pivot.py`), поэтому части
    `pivotTables/*`, `pivotCache/*`, `xl/model/item.data`, `xl/metadata.xml` и
    соединение `ThisWorkbookDataModel` больше не нужны. Без них Excel не тянет
    модель при открытии и не пытается перестроить удалённую сводную; запросы
    Power Query, их соединения и `.pq` остаются. Возвращает список снятых частей.
    """
    if not os.path.isfile(path):
        raise WorkbookError(f"Книга не найдена: {path}")
    tmp = path + ".tmp"
    try:
        with zipfile.ZipFile(path) as src:
            names = src.namelist()
            data = {name: src.read(name) for name in names}
        drop: set[str] = set()
        for name in names:
            if not (name.startswith("xl/worksheets/_rels/") and name.endswith(".rels")):
                continue
            part = _rels_part(name)
            keep, pivot_parts = [], []
            for rel in _RELATION.findall(data[name].decode("utf-8")):
                kind = _REL_TYPE.search(rel).group(1)
                target = _part_of(part, _REL_TARGET.search(rel).group(1))
                (pivot_parts if kind.endswith(_PIVOT_REL_SUFFIXES) else keep).append(
                    target if kind.endswith(_PIVOT_REL_SUFFIXES) else rel)
            if not pivot_parts:
                continue
            drop.update(pivot_parts)
            if keep:
                data[name] = (_XML_HEAD + '<Relationships xmlns="%s">%s</Relationships>'
                              % (_XML_NS, "".join(keep))).encode("utf-8")
            else:
                drop.add(name)
        for part in [name for name in drop if name.startswith("xl/pivotTables/")]:
            rels = "xl/pivotTables/_rels/%s.rels" % os.path.basename(part)
            if rels in data:
                for rel in _RELATION.findall(data[rels].decode("utf-8")):
                    drop.add(_part_of(part, _REL_TARGET.search(rel).group(1)))
                drop.add(rels)
        drop.update(name for name in names if name.startswith("xl/model/"))
        if "xl/metadata.xml" in data:
            drop.add("xl/metadata.xml")

        # книга: список кэшей сводной и отношения на снятые части
        book = data["xl/workbook.xml"].decode("utf-8")
        data["xl/workbook.xml"] = _PIVOT_CACHES.sub("", book, count=1).encode("utf-8")
        rels_name = "xl/_rels/workbook.xml.rels"
        rels = data[rels_name].decode("utf-8")
        keep = [rel for rel in _RELATION.findall(rels)
                if _part_of("xl/workbook.xml", _REL_TARGET.search(rel).group(1)) not in drop]
        data[rels_name] = (_XML_HEAD + '<Relationships xmlns="%s">%s</Relationships>'
                           % (_XML_NS, "".join(keep))).encode("utf-8")

        # соединение модели (ThisWorkbookDataModel); соединения запросов остаются
        if "xl/connections.xml" in data:
            text = data["xl/connections.xml"].decode("utf-8")
            data["xl/connections.xml"] = _CONNECTION.sub(
                lambda match: "" if ('name="ThisWorkbookDataModel"' in match.group(0)
                                     or 'command="Model"' in match.group(0)) else match.group(0),
                text).encode("utf-8")

        # типы содержимого: убираем снятые части и расширение .data
        types = data["[Content_Types].xml"].decode("utf-8")
        for part in drop:
            types = re.sub(r'<Override PartName="/%s"[^>]*/>' % re.escape(part), "", types)
        if not any(name.endswith(".data") and name not in drop for name in names):
            types = re.sub(r'<Default Extension="data"[^>]*/>', "", types)
        data["[Content_Types].xml"] = types.encode("utf-8")

        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
            for info in src.infolist():
                if info.filename in drop:
                    continue
                dst.writestr(info, data[info.filename])
        os.replace(tmp, path)
        return sorted(drop)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
