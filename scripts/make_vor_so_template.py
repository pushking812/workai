"""Собирает `PQ/ВОР+СО/шаблон ВОР+СО.xlsx` (основа - пакет `PQ/ВОР/шаблон ВОР.xlsx`, его листы и запросы убираются).

Книга ВОР+СО не обрабатывает данные: она читает готовые таблицы `ФайлBinary` из книг ВОР и СО
(`Excel.Workbook(File.Contents(...))`), а пути берёт из таблицы `Параметры`. Листы:
- `Параметры` - таблица `Параметры` (Папка, ФайлВОР, ФайлСО). Папка - формула с путём этой книги,
  поэтому пути относительные: три файла в одной папке работают после копирования;
- `Пересечение`, `Только_в_СО`, `Только_в_ВОР`, `Связь_ВОР_СО` - таблицы сверки.
Запросы: `ПутьВОР`, `ПутьСО`, `ВОР_Строки`, `СО_Строки` (чтение книг) из `PQ/ВОР+СО/запросы/`; `ВОР_СвязьСО` и
`fnOnlyAllowedChars` берутся из `PQ/ВОР/запросы/` (источник заменяется на `ВОР_Строки`); запросы сверки - из `PQ/ВОР+СО/запросы/`.
Загрузку в модель данных и сводную таблицу пользователь добавляет в шаблоне вручную (в Excel).

Запуск (нужны пакеты проекта, например из venv): `python -I -X utf8 scripts/make_vor_so_template.py`.
Книга-источник не меняется. Код запросов записывается через `scripts/pq_sync.py import --add --prune`.
Догнать столбцы уже собранной книги (запрос стал отдавать больше колонок) без пересборки:
`--columns [<книга>]` — меняются только определения столбцов таблиц-запросов, шапка, ширины и `ExternalData_1`;
модель данных, сводная, стили и строки остаются (пересборка их стирает).
"""

from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
import uuid
import zipfile
from xml.sax.saxutils import escape, unescape

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
sys.path.insert(0, os.path.join(ROOT, "scripts"))

from core import query_builder as qb  # noqa: E402
from core import versions  # noqa: E402

SOURCE = os.path.join("PQ", "ВОР", "шаблон ВОР.xlsx")
TARGET = os.path.join("PQ", "ВОР+СО", "шаблон ВОР+СО.xlsx")
VOR_QUERIES = os.path.join("PQ", "ВОР", "запросы")
OWN_QUERIES = os.path.join("PQ", "ВОР+СО", "запросы")
WORK = os.path.join("data", "_vor_so_pq")

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
# Пространство имён идентификаторов таблиц, которые Excel пишет сам (`xr3:uid`).
XR3 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
# Постоянный namespace для `uuid5`: uid таблицы не должен меняться от сборки к сборке.
UID_NAMESPACE = uuid.UUID("6f1d0f9a-3f7e-4b6a-9a0e-2d6b7c1f8e33")


def _table_uid(name: str) -> str:
    """Идентификатор таблицы книги: тот же, что Excel хранит в `xr3:uid` (GUID в скобках)."""
    return "{%s}" % str(uuid.uuid5(UID_NAMESPACE, name)).upper()

SO_REF = ["ИмяФайла", "Таблица", "Строка", "Раздел", "Комплект", "NПП", "НаименованиеИТехХар", "ЕдИзм", "КолВо", "Примечание"]

PARAMS_SHEET = "Параметры"
PARAMS_COLUMNS = ["Папка", "ФайлВОР", "ФайлСО"]
PARAMS_DEFAULTS = ["", "ВОР.xlsx", "СО.xlsx"]
# Папка: путь к каталогу этой книги (CELL("filename") пуст, пока книга не сохранена)
FOLDER_FORMULA = 'LEFT(CELL("filename",A1),FIND("[",CELL("filename",A1))-1)'
PARAMS_HINTS = [
    "Книга читает готовые таблицы ФайлBinary из книг ВОР и СО. Сначала обновите и сохраните книги ВОР и СО, потом обновляйте эту книгу.",
    "Папка - формула (путь этой книги, книга должна быть сохранена). Если книги ВОР и СО лежат в другой папке, впишите путь вместо формулы.",
    "Ошибка про уровни конфиденциальности (Formula.Firewall): Данные - Получить данные - Параметры запроса - Конфиденциальность - Игнорировать уровни.",
]

# Таблицы запросов (лист и таблица называются как запрос): имя -> (столбцы, ширины)
QUERY_SHEETS: dict[str, tuple[list[str], list[int]]] = {
    "Пересечение": (["ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "NППСО", "СО_Наименование", "СтрокВОР", "СтрокСО", "Связь", "КлючСО"],
                    [28, 14, 12, 12, 60, 10, 10, 34, 60]),
    # `Только_в_СО.pq` отдаёт все колонки `СО_Строки`: `Table.ReorderColumns` только ставит
    # перечисленные вперёд, остальные остаются на своих местах — шапка листа = шапка `ФайлBinary` книги СО.
    "Только_в_СО": (["ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица", "Строка", "Раздел",
                     "РазделНПП", "Комплект", "NПП", "НаименованиеИТехХар", "ТипМаркаОбозначение", "КодПродукции", "Поставщик",
                     "ЕдИзм", "КолВо", "Масса1ЕдКг", "Примечание", "Проверка", "КлючСО"],
                    [46, 28, 14, 12, 50, 9, 8, 50, 14, 12, 10, 60, 14, 14, 14, 10, 10, 14, 30, 14, 60]),
    "Только_в_ВОР": (["ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица", "Строка", "Раздел", "NПП",
                      "НаименованиеРабот", "ЕдИзм", "КолВо", "ДопКолВО", "NППСО", "Причина", "КлючСО"],
                     [46, 28, 14, 12, 50, 9, 8, 50, 10, 60, 10, 10, 20, 12, 24, 60]),
    "Связь_ВОР_СО": (["ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица", "Строка", "Раздел", "NПП",
                      "НаименованиеРабот", "ЕдИзм", "КолВо", "ДопКолВО", "NППСО", "КлючСО",
                      *("СО_" + c for c in SO_REF),
                      "ВОР_СтрокГруппы", "СО_СтрокГруппы", "СО_УчтеноОдинРаз", "ВОР_УчтеноОдинРаз", "СтатусПары", "ОценкаПары", "ЭтоПара", "СО_Справочно", "Сравнимо"],
                     [46, 28, 14, 12, 50, 9, 8, 50, 10, 60, 10, 10, 20, 12, 60,
                      50, 9, 8, 40, 12, 10, 60, 10, 10, 30, 12, 12, 12, 16, 16, 10, 8]),
    "Ошибки": (["ТипПроблемы", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "NПП", "СтрокВОР", "СтрокСО",
                "НаименованиеВОР", "НаименованиеСО", "ОценкаПары", "Пояснение", "КлючСО"],
               [28, 28, 14, 12, 10, 10, 10, 60, 60, 10, 70, 60]),
}
# Запросы без листа (только соединение): читаемые таблицы ВОР и СО и связь ВОР -> СО
CONNECTION_ONLY = ["ВОР_Строки", "СО_Строки", "ВОР_СвязьСОСтрогая", "ВОР_СвязьСО", "СвязьПоИмени", "ВОР_СвязьИтог"]


def _cell(ref: str, value: str) -> str:
    return f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{escape(value)}</t></is></c>'


def _row(number: int, values: list[str]) -> str:
    cells = "".join(_cell(f"{qb._col_letter(i)}{number}", v) for i, v in enumerate(values))
    return f'<row r="{number}" spans="1:{len(values)}">{cells}</row>'


def _cols(widths: list[int], styles: dict[int, int] | None = None) -> str:
    """Ширины столбцов; `styles` - номер столбца (с 1) -> индекс стиля (формат даты для ДатаИзм)."""
    styles = styles or {}
    return "<cols>" + "".join(
        f'<col min="{i}" max="{i}" width="{w}" customWidth="1"' + (f' style="{styles[i]}"' if i in styles else "") + "/>"
        for i, w in enumerate(widths, 1)) + "</cols>"


def _worksheet(sheetdata: str, dimension: str, cols: str, tab_selected: bool = False) -> str:
    selected = ' tabSelected="1"' if tab_selected else ""
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<worksheet xmlns="{NS}" xmlns:r="{REL}"><dimension ref="{dimension}"/>'
            f'<sheetViews><sheetView{selected} workbookViewId="0">'
            '<selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>'
            f'<sheetFormatPr defaultRowHeight="15"/>{cols}<sheetData>{sheetdata}</sheetData>'
            '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>'
            '<tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>')


def _add_date_cell_style(styles_xml: str) -> tuple[str, int]:
    """Добавляет стиль ячейки с форматом даты (`numFmtId="14"`) и возвращает (xml, индекс).

    Excel переносит формат первой строки данных на все строки результата, поэтому у
    `ДатаИзм` в шаблоне важна именно ячейка со стилем даты: пользовательский код
    «DD.MM.YYYY» (numFmtId 164) Excel сохраняет латиницей, и проверка шаблона его не
    видит. Индекс — номер нового `xf` в `cellXfs` (нумерация с нуля).
    """
    block = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', styles_xml, re.S)
    if not block:
        raise SystemExit("в xl/styles.xml книги нет блока cellXfs")
    count = int(block.group(1))
    xf = '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    updated = (styles_xml[:block.start()] + f'<cellXfs count="{count + 1}">' + block.group(2) + xf
               + "</cellXfs>" + styles_xml[block.end():])
    return updated, count


def _add_date_dxf(styles_xml: str) -> tuple[str, int]:
    """Добавляет в стили дифференциальный формат «дата» (для dataDxfId столбцов таблицы) и возвращает (xml, индекс)."""
    dxf = '<dxf><numFmt numFmtId="14" formatCode="dd/mm/yyyy"/></dxf>'
    m = re.search(r'<dxfs count="(\d+)"\s*/>', styles_xml)
    if m:
        return styles_xml[:m.start()] + f'<dxfs count="1">{dxf}</dxfs>' + styles_xml[m.end():], 0
    m = re.search(r'<dxfs count="(\d+)"\s*>(.*?)</dxfs>', styles_xml, re.S)
    if m:
        count = len(re.findall(r"<dxf>|<dxf\s", m.group(2)))
        return (styles_xml[:m.start()] + f'<dxfs count="{count + 1}">{m.group(2)}{dxf}</dxfs>'
                + styles_xml[m.end():]), count
    block = f'<dxfs count="1">{dxf}</dxfs>'
    m = re.search(r"<tableStyles\b|<colors\b|<extLst\b|</styleSheet>", styles_xml)
    return styles_xml[:m.start()] + block + styles_xml[m.start():], 0


def _query_table(table_id: int, name: str, columns: list[str], date_dxf: int) -> str:
    n, last = len(columns), qb._col_letter(len(columns) - 1)
    cols = "".join(f'<tableColumn id="{i}" uniqueName="{i}" name="{escape(c)}" queryTableFieldId="{i}"'
                   + (f' dataDxfId="{date_dxf}"' if c == "ДатаИзм" else "") + "/>"
                   for i, c in enumerate(columns, 1))
    # `xr3:uid` — идентификатор таблицы, который Excel пишет сам при сохранении книги с
    # таблицами-запросами; без него книга открывается, но Excel считает таблицу «чужой».
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<table xmlns="{NS}" xmlns:xr3="{XR3}" xr3:uid="{_table_uid(name)}" id="{table_id}" '
            f'name="{name}" displayName="{name}" ref="A1:{last}2" '
            'tableType="queryTable" totalsRowShown="0">'
            f'<autoFilter ref="A1:{last}2"/><tableColumns count="{n}">{cols}</tableColumns>'
            '<tableStyleInfo name="TableStyleMedium7" showFirstColumn="0" showLastColumn="0" '
            'showRowStripes="1" showColumnStripes="0"/></table>')


def _query_table_part(connection_id: int, columns: list[str]) -> str:
    n = len(columns)
    fields = "".join(f'<queryTableField id="{i}" name="{escape(c)}" tableColumnId="{i}"/>' for i, c in enumerate(columns, 1))
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<queryTable xmlns="{NS}" name="ExternalData_1" connectionId="{connection_id}" autoFormatId="0" '
            'applyNumberFormats="1" applyBorderFormats="0" applyFontFormats="1" applyPatternFormats="1" '
            'applyAlignmentFormats="0" applyWidthHeightFormats="0">'
            f'<queryTableRefresh preserveSortFilterLayout="0" nextId="{n + 1}"><queryTableFields count="{n}">{fields}'
            '</queryTableFields></queryTableRefresh></queryTable>')


def _connection(connection_id: int, name: str) -> str:
    return (f'<connection id="{connection_id}" keepAlive="1" name="Запрос — {name}" '
            f'description="Соединение с запросом &quot;{name}&quot; в книге." type="5" refreshedVersion="6" '
            f'background="1" saveData="1"><dbPr connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;'
            f'Location={name}" command="SELECT * FROM [{name}]"/></connection>')


def _rels(target: str) -> str:
    kind = "queryTable" if "queryTable" in target else "table"
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'<Relationship Id="rId1" Type="{REL}/{kind}" Target="{target}"/></Relationships>')


def _query_sheet(files: dict[str, bytes], n: int, name: str, columns: list[str], widths: list[int],
                 table_id: int, query_table_no: int, connection_id: int, date_style: int, date_dxf: int) -> None:
    """Лист `name` с таблицей запроса: шапка и пустая строка (данные запишет Excel при обновлении).

    Столбец ДатаИзм (тип date в запросе) получает формат даты, иначе Excel показывает число.
    """
    last = qb._col_letter(len(columns) - 1)
    widths = widths + [14] * (len(columns) - len(widths))
    # Шапка — общими строками (как пишет Excel): у листов-таблиц запроса текст хранится
    # в `sharedStrings.xml`, а не inline; иначе шапка не читается ни Excel-инструментами, ни тестами.
    files["xl/sharedStrings.xml"], indexes = _shared_strings(
        _text_of(files["xl/sharedStrings.xml"]), list(columns))
    head = "".join(f'<c r="{qb._col_letter(i)}1" t="s"><v>{indexes[name]}</v></c>'
                   for i, name in enumerate(columns))
    date_cols = {i: date_style for i, c in enumerate(columns, 1) if c == "ДатаИзм"}
    # Excel переносит формат первой строки данных на все строки результата, поэтому стиль задаём и в ячейке второй строки
    row2 = "".join(f'<c r="{qb._col_letter(i - 1)}2" s="{s}"/>' for i, s in date_cols.items())
    sheet = _worksheet(f'<row r="1" spans="1:{len(columns)}">{head}</row>'
                       + f'<row r="2" spans="1:{len(columns)}">{row2}</row>', f"A1:{last}2",
                       _cols(widths, date_cols))
    files[f"xl/worksheets/sheet{n}.xml"] = sheet.encode("utf-8")
    files[f"xl/worksheets/_rels/sheet{n}.xml.rels"] = _rels(f"../tables/table{table_id}.xml").encode("utf-8")
    files[f"xl/tables/table{table_id}.xml"] = _query_table(table_id, name, columns, date_dxf).encode("utf-8")
    files[f"xl/tables/_rels/table{table_id}.xml.rels"] = _rels(f"../queryTables/queryTable{query_table_no}.xml").encode("utf-8")
    files[f"xl/queryTables/queryTable{query_table_no}.xml"] = _query_table_part(connection_id, columns).encode("utf-8")


def _params_sheet(files: dict[str, bytes], n: int, table_id: int) -> None:
    """Лист «Параметры»: таблица `Параметры` (A1:C2), в A2 формула папки; ниже подсказки."""
    cells = (f'<c r="A2" t="str"><f>{escape(FOLDER_FORMULA)}</f><v></v></c>'
             + "".join(_cell(f"{qb._col_letter(i)}2", v) for i, v in enumerate(PARAMS_DEFAULTS) if i > 0))
    rows = _row(1, PARAMS_COLUMNS) + f'<row r="2" spans="1:3">{cells}</row>'
    for i, hint in enumerate(PARAMS_HINTS):
        rows += _row(4 + i, [hint])
    sheet = _worksheet(rows, "A1:C6", _cols([60, 18, 18]), tab_selected=True)
    files[f"xl/worksheets/sheet{n}.xml"] = sheet.encode("utf-8")
    files[f"xl/worksheets/_rels/sheet{n}.xml.rels"] = _rels(f"../tables/table{table_id}.xml").encode("utf-8")
    columns = "".join(f'<tableColumn id="{i}" name="{c}"/>' for i, c in enumerate(PARAMS_COLUMNS, 1))
    files[f"xl/tables/table{table_id}.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<table xmlns="{NS}" id="{table_id}" name="{PARAMS_SHEET}" displayName="{PARAMS_SHEET}" ref="A1:C2" totalsRowShown="0">'
        f'<autoFilter ref="A1:C2"/><tableColumns count="3">{columns}</tableColumns>'
        '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" '
        'showRowStripes="1" showColumnStripes="0"/></table>').encode("utf-8")


def _rel_map(text: str) -> dict[str, str]:
    """Id -> Target из файла связей (порядок атрибутов в теге не важен)."""
    result: dict[str, str] = {}
    for tag in re.findall(r"<Relationship\b[^>]*/>", text):
        ident, target = re.search(r'Id="([^"]+)"', tag), re.search(r'Target="([^"]+)"', tag)
        if ident and target:
            result[ident.group(1)] = target.group(1)
    return result


def _sheet_parts(files: dict[str, bytes]) -> dict[str, tuple[str, str, str]]:
    """Имя листа -> (лист, таблица, queryTable) в путях пакета."""
    book_rels = _rel_map(files["xl/_rels/workbook.xml.rels"].decode("utf-8"))
    parts: dict[str, tuple[str, str, str]] = {}
    for tag in re.findall(r"<sheet\b[^>]*/>", files["xl/workbook.xml"].decode("utf-8")):
        name = re.search(r'name="([^"]+)"', tag).group(1)
        target = book_rels[re.search(r'r:id="([^"]+)"', tag).group(1)]
        sheet = target if target.startswith("xl/") else "xl/" + target.lstrip("/")
        sheet_rels = sheet.replace("worksheets/", "worksheets/_rels/") + ".rels"
        tables = [t for t in _rel_map(files[sheet_rels].decode("utf-8")).values()
                  if t.startswith("../tables/")] if sheet_rels in files else []
        if not tables:
            continue
        table = "xl/" + tables[0][len("../"):]
        table_rels = table.replace("tables/", "tables/_rels/") + ".rels"
        queries = [t for t in _rel_map(files[table_rels].decode("utf-8")).values()
                   if t.startswith("../queryTables/")] if table_rels in files else []
        if queries:
            parts[name] = (sheet, table, "xl/" + queries[0][len("../"):])
    return parts


def _attribute(item: str, name: str, value: int | str) -> str:
    """Атрибут готового тега: есть — заменить значение, нет — добавить перед `/>`."""
    if re.search(rf'\b{name}="[^"]*"', item):
        return re.sub(rf'\b{name}="[^"]*"', f'{name}="{value}"', item, count=1)
    return f'{item[:-2]} {name}="{value}"/>'


def _table_columns(block: str, columns: list[str]) -> str:
    """Блок `tableColumns` в порядке `columns`; известные столбцы сохраняют прочие атрибуты."""
    old = {re.search(r'name="([^"]+)"', item).group(1): item
           for item in re.findall(r"<tableColumn\b[^>]*/>", block)}
    items = []
    for number, name in enumerate(columns, 1):
        item = old.get(name) or (f'<tableColumn id="{number}" uniqueName="{number}"'
                                 f' name="{escape(name)}" queryTableFieldId="{number}"/>')
        for attribute in ("id", "uniqueName", "queryTableFieldId"):
            item = _attribute(item, attribute, number)
        items.append(item)
    return f'<tableColumns count="{len(columns)}">' + "".join(items) + "</tableColumns>"


def _query_fields(block: str, columns: list[str]) -> str:
    """Блок `queryTableFields` в порядке `columns` (номера идут по порядку)."""
    old = {re.search(r'name="([^"]+)"', item).group(1): item
           for item in re.findall(r"<queryTableField\b[^>]*/>", block)}
    items = []
    for number, name in enumerate(columns, 1):
        item = old.get(name) or (f'<queryTableField id="{number}" name="{escape(name)}"'
                                 f' tableColumnId="{number}"/>')
        for attribute in ("id", "tableColumnId"):
            item = _attribute(item, attribute, number)
        items.append(item)
    return f'<queryTableFields count="{len(columns)}">' + "".join(items) + "</queryTableFields>"


def _text_of(value: bytes | str) -> str:
    """Содержимое части пакета текстом: `sharedStrings.xml` в `files` бывает и байтами, и строкой."""
    return value.decode("utf-8") if isinstance(value, (bytes, bytearray)) else value


def _shared_strings(text: str, values: list[str]) -> tuple[str, dict[str, int]]:
    """Индексы строк в `sharedStrings.xml`; недостающие дописываются в конец."""
    items = re.findall(r"<si>.*?</si>", text, re.DOTALL)
    plain: dict[str, int] = {}
    for index, item in enumerate(items):
        match = re.fullmatch(r"<si><t[^>]*>(.*?)</t></si>", item, re.DOTALL)
        if match:
            plain[unescape(match.group(1))] = index
    indexes: dict[str, int] = {}
    for value in values:
        if value not in plain:
            plain[value] = len(items)
            items.append(f'<si><t xml:space="preserve">{escape(value)}</t></si>')
        indexes[value] = plain[value]
    text = re.sub(r"<si>.*</si>", lambda _m: "".join(items), text, flags=re.DOTALL)
    if not re.search(r"<si>", text):
        # пустой `sharedStrings.xml` из сборщика записан как самозакрытый тег
        text = re.sub(r"<sst\b([^>]*)/>", lambda m: f"<sst{m.group(1)}>" + "".join(items) + "</sst>",
                      text, count=1)
    return re.sub(r'count="\d+" uniqueCount="\d+"', f'count="{len(items)}" uniqueCount="{len(items)}"',
                  text, count=1), indexes


def _sync_sheet(text: str, columns: list[str], widths: list[int],
                indexes: dict[str, int]) -> tuple[str, int]:
    """Шапка листа и ширины по `columns`; строки данных и формат даты остаются как были."""
    last = qb._col_letter(len(columns) - 1)
    rows = [int(r) for r in re.findall(r'<row r="(\d+)"', text)]
    last_row = max(rows) if rows else 1
    styled = re.search(r'<col\b[^>]*\bstyle="(\d+)"', text)
    date_style = int(styled.group(1)) if styled else None
    widths = list(widths) + [14] * (len(columns) - len(widths))
    cell_style = f' s="{date_style}"' if date_style else ""
    col_style = f' style="{date_style}"' if date_style else ""
    cells = "".join(
        f'<c r="{qb._col_letter(i - 1)}1"' + (cell_style if name == "ДатаИзм" else "")
        + f' t="s"><v>{indexes[name]}</v></c>' for i, name in enumerate(columns, 1))
    cols = "".join(
        f'<col min="{i}" max="{i}" width="{width}"' + (col_style if name == "ДатаИзм" else "")
        + ' customWidth="1"/>' for i, (name, width) in enumerate(zip(columns, widths), 1))
    head = re.search(r'<row r="1"[^>]*>', text)
    extra = re.sub(r'\s(?:r|spans)="[^"]*"', "", head.group(0)[len("<row"):-1]).strip() if head else ""
    row = (f'<row r="1" spans="1:{len(columns)}"' + (f" {extra}" if extra else "") + f">{cells}</row>")
    text = re.sub(r'<row r="1"[^>]*>.*?</row>', lambda _m: row, text, count=1, flags=re.DOTALL)
    text = re.sub(r"<cols>.*?</cols>", lambda _m: f"<cols>{cols}</cols>", text, count=1, flags=re.DOTALL)
    return re.sub(r'<dimension ref="[^"]*"/>', f'<dimension ref="A1:{last}{last_row}"/>', text, count=1), last_row


def sync_columns(target: str, sheets: dict[str, tuple[list[str], list[int]]] | None = None) -> list[str]:
    """Догоняет шапки таблиц-запросов книги до `QUERY_SHEETS` без пересборки книги.

    Пересборка (`build`) стирает модель данных и сводную, которые пользователь добавил
    вручную; здесь меняются только определения столбцов таблицы и запроса, ячейки шапки,
    ширины, `dimension` и имя `ExternalData_1`. Строки данных, стили (в том числе ячейка
    даты во 2-й строке) и код запросов остаются как были. Возвращает имена догнанных листов.
    """
    sheets = sheets or QUERY_SHEETS
    with zipfile.ZipFile(target) as src:
        order = [item.filename for item in src.infolist()]
        files = {name: src.read(name) for name in order}
    parts = _sheet_parts(files)

    def _current(name: str) -> list[str]:
        return re.findall(r'<tableColumn\b[^>]*\bname="([^"]+)"', files[parts[name][1]].decode("utf-8"))

    known = {name: (list(columns), list(widths)) for name, (columns, widths) in sheets.items()
             if name in parts and _current(name) != list(columns)}
    if not known:
        return []
    files["xl/sharedStrings.xml"], indexes = _shared_strings(
        files["xl/sharedStrings.xml"].decode("utf-8"), [c for columns, _w in known.values() for c in columns])
    changed: list[str] = []
    for name in known:
        columns, widths = known[name]
        sheet_path, table_path, query_path = parts[name]
        text, last_row = _sync_sheet(files[sheet_path].decode("utf-8"), columns, widths, indexes)
        files[sheet_path] = text.encode("utf-8")
        last = qb._col_letter(len(columns) - 1)
        table = re.sub(r"<tableColumns\b[^>]*>.*?</tableColumns>",
                       lambda m: _table_columns(m.group(0), columns),
                       files[table_path].decode("utf-8"), flags=re.DOTALL)
        for tag in ("table", "autoFilter"):
            table = re.sub(rf'(<{tag}\b[^>]*\bref=")[^"]*(")', rf'\g<1>A1:{last}{last_row}\g<2>', table, count=1)
        files[table_path] = table.encode("utf-8")
        query = re.sub(r"<queryTableFields\b[^>]*>.*?</queryTableFields>",
                       lambda m: _query_fields(m.group(0), columns),
                       files[query_path].decode("utf-8"), flags=re.DOTALL)
        query = re.sub(r'\bnextId="\d+"', f'nextId="{len(columns) + 1}"', query, count=1)
        files[query_path] = query.encode("utf-8")
        changed.append(name)
    ranges = {name: f"{name}!$A$1:${qb._col_letter(len(known[name][0]) - 1)}$2" for name in changed}

    def _rename(match: re.Match) -> str:
        header = match.group(2).split("!")[0]
        if header not in ranges:
            return match.group(0)
        return (f'<definedName name="ExternalData_1" localSheetId="{match.group(1)}" hidden="1">'
                f"{ranges[header]}</definedName>")

    files["xl/workbook.xml"] = re.sub(
        r'<definedName name="ExternalData_1" localSheetId="(\d+)" hidden="1">([^<]*)</definedName>',
        _rename, files["xl/workbook.xml"].decode("utf-8")).encode("utf-8")
    tmp = target + ".new"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for name in order:
            dst.writestr(name, files[name])
    os.replace(tmp, target)
    return changed


def build() -> None:
    with zipfile.ZipFile(SOURCE) as src:
        order = [i.filename for i in src.infolist()]
        files = {n: src.read(n) for n in order}
    text = lambda n: files[n].decode("utf-8")  # noqa: E731

    # --- все листы шаблона ВОР убираем вместе с таблицами, запросами таблиц и соединениями ---
    wb0 = text("xl/workbook.xml")
    rels0 = text("xl/_rels/workbook.xml.rels")
    removed_parts: list[str] = []
    for sheet_name in re.findall(r'<sheet name="([^"]*)"', wb0):
        rid = re.search(rf'<sheet name="{re.escape(sheet_name)}"[^>]*r:id="(rId\d+)"', wb0).group(1)
        rel_tag = re.search(rf'<Relationship\b[^>]*Id="{rid}"[^>]*/>', rels0).group(0)
        sheet_file = "xl/" + re.search(r'Target="([^"]*)"', rel_tag).group(1)
        rels0 = rels0.replace(rel_tag, "")
        removed_parts.append(sheet_file)
        sheet_rels = sheet_file.replace("worksheets/", "worksheets/_rels/") + ".rels"
        for table in re.findall(r'Target="\.\./tables/([^"]*)"', text(sheet_rels)):
            removed_parts.append(f"xl/tables/{table}")
            table_rels = f"xl/tables/_rels/{table}.rels"
            if table_rels in files:
                removed_parts.append(table_rels)
                for qt in re.findall(r'Target="\.\./queryTables/([^"]*)"', text(table_rels)):
                    removed_parts.append(f"xl/queryTables/{qt}")
        removed_parts.append(sheet_rels)
    wb0 = re.sub(r"<sheets>.*?</sheets>", "<sheets></sheets>", wb0, flags=re.DOTALL)
    wb0 = re.sub(r"<definedNames>.*?</definedNames>", "<definedNames></definedNames>", wb0, flags=re.DOTALL)
    types0 = text("[Content_Types].xml")
    for part in removed_parts:
        files.pop(part, None)
        types0 = re.sub(rf'<Override\b[^>]*PartName="/{re.escape(part)}"[^>]*/>', "", types0)
    files["[Content_Types].xml"] = types0.encode("utf-8")
    files["xl/_rels/workbook.xml.rels"] = rels0.encode("utf-8")
    # тестовые строки шаблона ВОР в книге не нужны, все новые листы пишут текст в ячейках
    files["xl/sharedStrings.xml"] = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                                     f'<sst xmlns="{NS}" count="0" uniqueCount="0"/>').encode("utf-8")
    files["xl/connections.xml"] = re.sub(r"(<connections\b[^>]*>).*(</connections>)", r"\1\2", text("xl/connections.xml"),
                                         flags=re.DOTALL).encode("utf-8")
    files["xl/workbook.xml"] = wb0.encode("utf-8")

    # --- Параметры (лист 10, таблица 10) и листы с таблицами запросов ---
    styles_xml, date_style = _add_date_cell_style(text("xl/styles.xml"))
    styles_xml, date_dxf = _add_date_dxf(styles_xml)
    files["xl/styles.xml"] = styles_xml.encode("utf-8")
    _params_sheet(files, 10, 10)
    sheet_no, table_id, qt_no, conn_id = 11, 11, 7, 22
    new_sheets: list[tuple[str, int]] = [(PARAMS_SHEET, 10)]
    connections = ""
    defined: dict[str, str] = {}
    for name, (columns, widths) in QUERY_SHEETS.items():
        _query_sheet(files, sheet_no, name, columns, widths, table_id, qt_no, conn_id, date_style, date_dxf)
        connections += _connection(conn_id, name)
        defined[name] = f"{name}!$A$1:${qb._col_letter(len(columns) - 1)}$2"
        new_sheets.append((name, sheet_no))
        sheet_no, table_id, qt_no, conn_id = sheet_no + 1, table_id + 1, qt_no + 1, conn_id + 1
    for name in CONNECTION_ONLY:
        connections += _connection(conn_id, name)
        conn_id += 1
    files["xl/connections.xml"] = text("xl/connections.xml").replace("</connections>", connections + "</connections>").encode("utf-8")

    # --- workbook.xml: листы, имена ExternalData_1 (localSheetId - номер листа по порядку), пересчёт формулы папки ---
    wb = text("xl/workbook.xml")
    names: list[str] = []
    sheet_tags: list[str] = []
    rels = text("xl/_rels/workbook.xml.rels")
    for i, (name, number) in enumerate(new_sheets):
        rid = f"rId{100 + i}"
        names.append(name)
        sheet_tags.append(f'<sheet name="{name}" sheetId="{number}" r:id="{rid}"/>')
        rels = rels.replace("</Relationships>",
                            f'<Relationship Id="{rid}" Type="{REL}/worksheet" Target="worksheets/sheet{number}.xml"/></Relationships>')
    defined_xml = "".join(
        f'<definedName name="ExternalData_1" localSheetId="{names.index(name)}" hidden="1">{ref}</definedName>'
        for name, ref in defined.items())
    wb = wb.replace("<sheets></sheets>", "<sheets>" + "".join(sheet_tags) + "</sheets>")
    wb = wb.replace("<definedNames></definedNames>", f"<definedNames>{defined_xml}</definedNames>")
    # активный лист и первый видимый - из шаблона ВОР (там 8 листов): номера вне диапазона Excel не открывает
    wb = re.sub(r'\s(firstSheet|activeTab)="\d+"', "", wb)
    wb = re.sub(r"<calcPr\b[^>]*/>", '<calcPr calcId="162913" fullCalcOnLoad="1"/>', wb)
    files["xl/workbook.xml"] = wb.encode("utf-8")

    # --- связи пакета, типы содержимого, свойства; calcChain не нужен ---
    files.pop("xl/calcChain.xml", None)
    rels = re.sub(r'<Relationship\b[^>]*calcChain[^>]*/>', "", rels)
    files["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")
    types = re.sub(r'<Override\b[^>]*calcChain[^>]*/>', "", text("[Content_Types].xml"))
    overrides = ""
    for _name, number in new_sheets:
        overrides += (f'<Override PartName="/xl/worksheets/sheet{number}.xml" ContentType="application/vnd.openxmlformats-'
                      'officedocument.spreadsheetml.worksheet+xml"/>')
    for t in range(10, table_id):
        overrides += (f'<Override PartName="/xl/tables/table{t}.xml" ContentType="application/vnd.openxmlformats-'
                      'officedocument.spreadsheetml.table+xml"/>')
    for q in range(7, qt_no):
        overrides += (f'<Override PartName="/xl/queryTables/queryTable{q}.xml" ContentType="application/vnd.openxmlformats-'
                      'officedocument.spreadsheetml.queryTable+xml"/>')
    files["[Content_Types].xml"] = types.replace("</Types>", overrides + "</Types>").encode("utf-8")
    app = text("docProps/app.xml")
    app = re.sub(r"<vt:i4>\d+</vt:i4>", f"<vt:i4>{len(names)}</vt:i4>", app, count=1)
    app = re.sub(r"<TitlesOfParts>.*?</TitlesOfParts>",
                 lambda _m: f'<TitlesOfParts><vt:vector size="{len(names)}" baseType="lpstr">'
                            + "".join(f"<vt:lpstr>{nm}</vt:lpstr>" for nm in names) + "</vt:vector></TitlesOfParts>",
                 app, flags=re.DOTALL)
    files["docProps/app.xml"] = app.encode("utf-8")

    os.makedirs(os.path.dirname(TARGET), exist_ok=True)
    out_order = order + [n for n in files if n not in order]
    with zipfile.ZipFile(TARGET, "w", zipfile.ZIP_DEFLATED) as dst:
        for name in out_order:
            if name in files:
                value = files[name]
                dst.writestr(name, value.encode("utf-8") if isinstance(value, str) else value)
    # версия шаблона живёт в книге: сборка сверяет её с core.versions.TEMPLATE_VERSION
    versions.stamp_template(TARGET)


def prepare_queries() -> str:
    """Запросы книги ВОР+СО собираются в одну папку для импорта.

    `ВОР_СвязьСО` и `fnOnlyAllowedChars` - код шаблона ВОР без копии: у связи источник `ФайлBinary` заменяется
    на `ВОР_Строки` (таблица ВОР, прочитанная из книги). Остальное - из `PQ/ВОР+СО/запросы/`.
    """
    shutil.rmtree(WORK, ignore_errors=True)
    os.makedirs(WORK)

    def read(path: str) -> str:
        with open(path, encoding="utf-8-sig") as f:
            return f.read()

    def write(name: str, code: str) -> None:
        with open(os.path.join(WORK, name + ".pq"), "w", encoding="utf-8") as f:
            f.write(code)

    link = read(os.path.join(VOR_QUERIES, "ВОР_СвязьСО.pq"))
    link, replaced = re.subn(r'(?<![\w"])ФайлBinary(?![\w"])', "ВОР_Строки", link)
    if not replaced:
        raise SystemExit("В ВОР_СвязьСО нет ссылки на ФайлBinary: источник не заменён")
    write("ВОР_СвязьСОСтрогая", link)  # ВОР_СвязьСО (второй проход без даты) - в OWN_QUERIES
    write("fnOnlyAllowedChars", read(os.path.join(VOR_QUERIES, "fnOnlyAllowedChars.pq")))
    for name in os.listdir(OWN_QUERIES):
        if name.endswith(".pq"):
            shutil.copy(os.path.join(OWN_QUERIES, name), os.path.join(WORK, name))
    return WORK


def main() -> int:
    global TARGET
    args = [arg for arg in sys.argv[1:] if not arg.startswith("--")]
    if "--columns" in sys.argv:
        # догнать столбцы существующей книги: модель, сводная, стили и строки остаются
        target = args[0] if args else TARGET
        changed = sync_columns(target)
        print("Столбцы обновлены:", target, "—", ", ".join(changed) if changed else "нечего менять")
        return 0
    if args:  # другой файл результата: шаблон со сводной таблицей остаётся нетронутым
        TARGET = args[0]
    build()
    print("Книга собрана:", TARGET)
    queries = prepare_queries()
    cmd = [sys.executable, "-I", "-X", "utf8", os.path.join("scripts", "pq_sync.py"), "import", queries, TARGET,
           "--add", "--prune"]
    code = subprocess.call(cmd)
    shutil.rmtree(WORK, ignore_errors=True)
    if code == 0 and "--pivot" in sys.argv:
        # Сводная таблица создаётся в настоящем Excel (COM): сам запускает и закрывает свой Excel.
        tmp = TARGET + ".pivot.xlsx"
        code = subprocess.call(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                                os.path.join("scripts", "add_pivot.ps1"), "-Workbook", TARGET, "-Out", tmp])
        if code == 0:
            os.replace(tmp, TARGET)
    folder = os.path.dirname(TARGET)
    for leftover in (os.path.join(folder, "шаблон ВОР+СО.bak.xlsx"), os.path.join(folder, "_import_report.xlsx")):
        if os.path.exists(leftover):
            os.remove(leftover)
    return code


if __name__ == "__main__":
    raise SystemExit(main())
