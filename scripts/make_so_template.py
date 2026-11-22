"""Собирает `PQ/СО/шаблон СО.xlsx` из `PQ/ВОР/шаблон ВОР.xlsx`.

Шаблон СО — копия шаблона ВОР, в которой:
- лист и таблица списка файлов называются `СписокСО` (пустая заготовка, строки пишет приложение);
- справочник колонок содержит роли СО (см. SO_ROLES) с известными написаниями шапок;
- итоговая таблица `ФайлBinary` перестроена под колонки СО;
- запросы заменены кодом из `PQ/СО/запросы/` (запросы ВОР со ссылками на чертежи, листами и
  номерами пунктов СО не нужны: значения столбцов не преобразуются).

Запуск: `python -I -X utf8 scripts/make_so_template.py`. Книга-источник не меняется.
Код запросов затем записывается через `scripts/pq_sync.py import --add --prune`.
"""

from __future__ import annotations

import os
import re
import subprocess
import sys
import zipfile
from xml.sax.saxutils import escape, unescape

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from core import query_builder as qb  # noqa: E402
from core import versions, workbook  # noqa: E402

SOURCE = os.path.join("PQ", "ВОР", "шаблон ВОР.xlsx")
TARGET = os.path.join("PQ", "СО", "шаблон СО.xlsx")
QUERIES = os.path.join("PQ", "СО", "запросы")

# Роли СО и написания шапок, известные на сегодня (в шапках CSV они встречаются как есть).
SO_VARIANTS: dict[str, list[str]] = {
    "NПП": ["№ п/п", "Поз."],
    "НаименованиеИТехХар": ["Наименование и техническая характеристика"],
    "ТипМаркаОбозначение": ["Тип, марка, обозначение документа, опросного листа"],
    "КодПродукции": ["Код продукции", "Код оборудования, изделия, материала"],
    "Поставщик": ["Поставщик", "Завод-изготовитель"],
    "ЕдИзм": ["Единица измерения", "Ед. изме- ре- ния", "Ед. Изм."],
    "КолВо": ["Кол-во", "Коли- чест- во"],
    "Масса1ЕдКг": ["Масса 1 ед., кг", "Масса единицы, кг"],
    "Примечание": ["Примечание", "Приме- чание", "Прим."],
}
SO_ROLES = list(SO_VARIANTS)

# Столбцы итоговой таблицы `ФайлBinary` (запрос задаёт тот же порядок).
OUTPUT_COLUMNS = ["ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица",
                  "Строка", "Раздел", "РазделНПП", "Комплект", *SO_ROLES, "Проверка", "КлючСО"]

SST_EMPTY = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
             '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0" uniqueCount="0"/>')


def _tables_of(zf: zipfile.ZipFile, sheet_file: str) -> list[tuple[str, str]]:
    """Таблицы листа: [(имя, путь в архиве)]."""
    rels_name = "xl/worksheets/_rels/%s.rels" % os.path.basename(sheet_file)
    if rels_name not in zf.namelist():
        return []
    result: list[tuple[str, str]] = []
    for target in re.findall(r'Target="([^"]*tables/[^"]+)"', zf.read(rels_name).decode("utf-8")):
        path = "xl/" + target.replace("../", "")
        match = re.search(r'<table\b[^>]*\bname="([^"]*)"', zf.read(path).decode("utf-8"))
        if match:
            result.append((unescape(match.group(1)), path))
    return result


def _query_table(zf: zipfile.ZipFile, table_file: str) -> str | None:
    """Файл queryTable таблицы-запроса (нет у обычной таблицы)."""
    rels_name = "xl/tables/_rels/%s.rels" % os.path.basename(table_file)
    if rels_name not in zf.namelist():
        return None
    match = re.search(r'Target="([^"]*queryTables/[^"]+)"', zf.read(rels_name).decode("utf-8"))
    return "xl/" + match.group(1).replace("../", "") if match else None



def _shared_strings(xml: str) -> list[str]:
    items = re.findall(r"<si>(.*?)</si>", xml, re.DOTALL)
    return [unescape("".join(re.findall(r"<t\b[^>]*>(.*?)</t>", item, re.DOTALL))) for item in items]


def _inline(xml: str, strings: list[str]) -> str:
    def repl(m: re.Match) -> str:
        text = escape(strings[int(m.group(3))])
        return f'<c{m.group(1)}{m.group(2)} t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'

    return re.sub(r'<c\b([^>]*?)\s+t="s"([^>]*)><v>(\d+)</v></c>', repl, xml)


def _row(number: int, values: list[str], span: int) -> str:
    cells = "".join(qb._cell(f"{qb._col_letter(i)}{number}", "text", v) for i, v in enumerate(values))
    return f'<row r="{number}" spans="1:{span}">{cells}</row>'


def _cols(widths: list[int]) -> str:
    return "<cols>" + "".join(
        f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths, 1)) + "</cols>"


def build() -> None:
    with zipfile.ZipFile(SOURCE) as src:
        order = [i.filename for i in src.infolist()]
        files = {n: src.read(n) for n in order}

        # Номера частей меняются после пересохранения шаблона в Excel: листы и таблицы ищем по именам.
        def table_of(sheet_file: str, name: str | None = None) -> str:
            tables = _tables_of(src, sheet_file)
            for table_name, path in tables:
                if name is None or table_name == name:
                    return path
            raise SystemExit("в книге нет таблицы %s на листе %s" % (name, sheet_file))

        list_sheet = workbook.sheet_path(src, "СписокВОР")
        list_table = table_of(list_sheet, "СписокВОР")
        roles_sheet = workbook.sheet_path(src, "Справочники")
        roles_table = table_of(roles_sheet)
        pairs_sheet = workbook.sheet_path(src, "СправочникКолонок")
        pairs_table = table_of(pairs_sheet)
        files_sheet = workbook.sheet_path(src, "СписокФайлов")
        out_sheet = workbook.sheet_path(src, "ФайлBinary")
        out_table = table_of(out_sheet, "ФайлBinary")
        out_qtable = _query_table(src, out_table)
    text = lambda n: files[n].decode("utf-8")  # noqa: E731

    # Строки шаблона лежат в sharedStrings: переводим все листы в inlineStr, sst очищаем
    strings = _shared_strings(text("xl/sharedStrings.xml")) if "xl/sharedStrings.xml" in files else []
    for name in [n for n in order if re.match(r"xl/worksheets/sheet\d+\.xml$", n)]:
        if 't="s"' in text(name):
            files[name] = _inline(text(name), strings).encode("utf-8")
    if "xl/sharedStrings.xml" in files:
        files["xl/sharedStrings.xml"] = SST_EMPTY.encode("utf-8")

    # --- СписокСО: лист и таблица списка файлов ---
    sheet1 = text(list_sheet)
    sheet1 = re.sub(r' topLeftCell="[^"]*"', "", sheet1)
    sheet1 = re.sub(r'<selection\b[^>]*/>', '<selection activeCell="A1" sqref="A1"/>', sheet1)
    sheet1 = sheet1.replace("\\ВОР<", "\\СО<")
    files[list_sheet] = qb._rewrite_sheet(sheet1, 15, [{}]).encode("utf-8")
    table1 = text(list_table).replace('name="СписокВОР"', 'name="СписокСО"').replace(
        'displayName="СписокВОР"', 'displayName="СписокСО"')
    files[list_table] = qb._rewrite_table(table1, 15, 1, 16).encode("utf-8")

    # Кэш запроса СписокФайлов: пути из шаблона ВОР в шаблоне СО не нужны
    files[files_sheet] = re.sub(
        r'<row r="2"[^>]*?(?:/>|>.*?</row>)', '<row r="2" spans="1:1"/>', text(files_sheet),
        count=1, flags=re.DOTALL).encode("utf-8")

    # --- Справочник колонок: таблица ролей (Справочники) и результат запроса (СправочникКолонок) ---
    columns = "".join(f'<tableColumn id="{i}" name="{r}"/>' for i, r in enumerate(SO_ROLES, 1))
    table3 = re.sub(r"<tableColumns\b.*?</tableColumns>",
                    lambda _m: f'<tableColumns count="{len(SO_ROLES)}">{columns}</tableColumns>',
                    text(roles_table), count=1, flags=re.DOTALL)
    sheet3 = re.sub(r"<cols>.*?</cols>", lambda _m: _cols([24, 40, 46, 36, 28, 26, 10, 26, 22]),
                    text(roles_sheet), count=1, flags=re.DOTALL)
    sheet3, table3 = qb._rewrite_reference(sheet3, table3, 1, SO_ROLES, SO_VARIANTS)
    files[roles_sheet], files[roles_table] = sheet3.encode("utf-8"), table3.encode("utf-8")

    pairs = [(role, v) for i in range(max(len(v) for v in SO_VARIANTS.values()))
             for role, v in ((r, SO_VARIANTS[r][i]) for r in SO_ROLES if i < len(SO_VARIANTS[r]))]
    last4 = len(pairs) + 1
    rows4 = [_row(1, ["Роль", "Вариант"], 2)] + [_row(n, [r, v], 2) for n, (r, v) in enumerate(pairs, 2)]
    sheet4 = re.sub(r"<sheetData>.*?</sheetData>", lambda _m: "<sheetData>" + "".join(rows4) + "</sheetData>",
                    text(pairs_sheet), count=1, flags=re.DOTALL)
    sheet4 = re.sub(r'<dimension\b[^>]*/>', f'<dimension ref="A1:B{last4}"/>', sheet4, count=1)
    sheet4 = re.sub(r'<selection\b[^>]*/>', '<selection activeCell="A1" sqref="A1"/>', sheet4)
    files[pairs_sheet] = sheet4.encode("utf-8")
    table4 = re.sub(r'(<table\b[^>]*?\bref=")[^"]*(")', lambda m: m.group(1) + f"A1:B{last4}" + m.group(2),
                    re.sub(r'(<autoFilter\b[^>]*?\bref=")[^"]*(")', lambda m: m.group(1) + f"A1:B{last4}" + m.group(2),
                           text(pairs_table), count=1), count=1)
    files[pairs_table] = table4.encode("utf-8")

    # --- ФайлBinary: итоговая таблица запроса ---
    n = len(OUTPUT_COLUMNS)
    last = qb._col_letter(n - 1)
    head = _row(1, OUTPUT_COLUMNS, n)
    # Формат даты: dxf на столбце таблицы и стиль ячейки первой строки (Excel переносит их на результат запроса)
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from make_vor_so_template import _add_date_dxf  # noqa: E402
    styles, date_style = qb._add_date_style(text("xl/styles.xml"))
    styles, date_dxf = _add_date_dxf(styles)
    files["xl/styles.xml"] = styles.encode("utf-8")
    date_col = qb._col_letter(OUTPUT_COLUMNS.index("ДатаИзм"))
    sheet9 = text(out_sheet)
    widths = [46, 14, 14, 12, 50, 9, 8, 50, 40, 22, 18, 12, 12, 14, 30, 60][:n]
    widths += [14] * (n - len(widths))
    sheet9 = re.sub(r"<cols>.*?</cols>", lambda _m: _cols(widths), sheet9, count=1, flags=re.DOTALL)
    sheet9 = re.sub(r"<sheetData>.*?</sheetData>",
                    lambda _m: f'<sheetData>{head}<row r="2" spans="1:{n}"><c r="{date_col}2" s="{date_style}"/></row></sheetData>', sheet9, count=1, flags=re.DOTALL)
    sheet9 = re.sub(r'<dimension\b[^>]*/>', f'<dimension ref="A1:{last}2"/>', sheet9, count=1)
    sheet9 = re.sub(r'<selection\b[^>]*/>', '<selection activeCell="A1" sqref="A1"/>', sheet9)
    files[out_sheet] = sheet9.encode("utf-8")
    table_id = re.search(r'<table\b[^>]*?\bid="(\d+)"', text(out_table)).group(1)
    tcols = "".join(f'<tableColumn id="{i}" uniqueName="{i}" name="{c}" queryTableFieldId="{i}"'
                    + (f' dataDxfId="{date_dxf}"' if c == "ДатаИзм" else "") + "/>"
                    for i, c in enumerate(OUTPUT_COLUMNS, 1))
    files[out_table] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'id="{table_id}" name="ФайлBinary" '
        f'displayName="ФайлBinary" ref="A1:{last}2" tableType="queryTable" totalsRowShown="0">'
        f'<autoFilter ref="A1:{last}2"/><tableColumns count="{n}">{tcols}</tableColumns>'
        '<tableStyleInfo name="TableStyleMedium7" showFirstColumn="0" showLastColumn="0" '
        'showRowStripes="1" showColumnStripes="0"/></table>').encode("utf-8")
    if out_qtable:
        fields = "".join(f'<queryTableField id="{i}" name="{c}" tableColumnId="{i}"/>'
                         for i, c in enumerate(OUTPUT_COLUMNS, 1))
        qtable = re.sub(r"<queryTableFields\b.*?</queryTableFields>",
                        lambda _m: f'<queryTableFields count="{n}">{fields}</queryTableFields>',
                        text(out_qtable), count=1, flags=re.DOTALL)
        qtable = re.sub(r'\bnextId="\d+"', f'nextId="{n + 1}"', qtable, count=1)
        files[out_qtable] = qtable.encode("utf-8")

    # --- книга: имена листов, диапазоны скрытых имён, calcChain (формул больше нет) ---
    wb = text("xl/workbook.xml").replace('name="СписокВОР"', 'name="СписокСО"')
    wb = re.sub(r"СправочникКолонок!\$A\$1:\$B\$\d+", f"СправочникКолонок!$A$1:$B${last4}", wb)
    wb = re.sub(r"ФайлBinary!\$A\$1:\$[A-Z]+\$\d+", f"ФайлBinary!$A$1:${last}$2", wb)
    files["xl/workbook.xml"] = wb.encode("utf-8")
    files["docProps/app.xml"] = text("docProps/app.xml").replace("<vt:lpstr>СписокВОР<", "<vt:lpstr>СписокСО<").encode("utf-8")
    # calcChain — кэш формул: в источниках его может не быть (книгу пересобирал pyOpenVBA)
    files.pop("xl/calcChain.xml", None)
    rels = re.sub(r'<Relationship\b[^>]*calcChain[^>]*/>', "", text("xl/_rels/workbook.xml.rels"))
    files["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")
    types = re.sub(r'<Override\b[^>]*calcChain[^>]*/>', "", text("[Content_Types].xml"))
    files["[Content_Types].xml"] = types.encode("utf-8")

    os.makedirs(os.path.dirname(TARGET), exist_ok=True)
    with zipfile.ZipFile(TARGET, "w", zipfile.ZIP_DEFLATED) as dst:
        for name in order:
            if name in files:
                dst.writestr(name, files[name])
    # версия шаблона живёт в книге: сборка сверяет её с core.versions.TEMPLATE_VERSION
    versions.stamp_template(TARGET)


def main() -> int:
    build()
    print("Книга собрана:", TARGET)
    cmd = [sys.executable, "-I", "-X", "utf8", os.path.join("scripts", "pq_sync.py"), "import",
           QUERIES, TARGET, "--add", "--prune"]
    code = subprocess.call(cmd)
    for leftover in (os.path.join("PQ", "СО", "шаблон СО.bak.xlsx"), os.path.join("PQ", "СО", "_import_report.xlsx")):
        if os.path.exists(leftover):
            os.remove(leftover)
    return code


if __name__ == "__main__":
    raise SystemExit(main())
