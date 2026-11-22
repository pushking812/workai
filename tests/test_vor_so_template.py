"""Книга ВОР+СО ВОР+СО: структура пакета после `make_vor_so_template.build()` (без импорта запросов)."""

from __future__ import annotations

import importlib
import os
import re
import sys
import xml.etree.ElementTree as ET
import zipfile

import pytest

from core import workbook as xlsx
from core.pq_model import sheets as pq_sheets

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SOURCE = os.path.join(ROOT, "PQ", "ВОР", "шаблон ВОР.xlsx")
WORKING = os.path.join(ROOT, "PQ", "ВОР+СО", "шаблон ВОР+СО.xlsx")

pytestmark = pytest.mark.skipif(not os.path.isfile(SOURCE), reason="нет шаблона ВОР (xlsx в .gitignore)")


@pytest.fixture()
def book(tmp_path, monkeypatch):
    monkeypatch.syspath_prepend(os.path.join(ROOT, "scripts"))
    monkeypatch.chdir(ROOT)
    module = importlib.import_module("make_vor_so_template")
    target = str(tmp_path / "общая.xlsx")
    monkeypatch.setattr(module, "TARGET", target)
    module.build()
    with zipfile.ZipFile(target) as z:
        yield module, z


def test_all_parts_are_well_formed(book):
    _module, z = book
    for name in z.namelist():
        if name.endswith((".xml", ".rels")):
            ET.fromstring(z.read(name))


def test_sheets_and_tables(book):
    module, z = book
    wb = z.read("xl/workbook.xml").decode("utf-8")
    names = re.findall(r'<sheet name="([^"]+)"', wb)
    assert names == ["Параметры", "Пересечение", "Только_в_СО", "Только_в_ВОР", "Связь_ВОР_СО", "Ошибки"]
    assert len(names) == len(set(names))
    tables = {}
    for name in z.namelist():
        if re.match(r"xl/tables/table\d+\.xml$", name):
            head = z.read(name).decode("utf-8")
            tables[re.search(r' name="([^"]+)"', head).group(1)] = head
    # списков СписокВОР/СписокСО и таблиц шаблона ВОР в общей книге нет
    assert set(tables) == {"Параметры", *module.QUERY_SHEETS}
    ids = re.findall(r'<table\b[^>]*? id="(\d+)"', "".join(tables.values()))
    assert len(ids) == len(set(ids))


def test_parameters_table(book):
    module, z = book
    names = re.findall(r'<sheet name="([^"]+)" sheetId="(\d+)"', z.read("xl/workbook.xml").decode("utf-8"))
    sheet_no = dict(names)["Параметры"]
    sheet = z.read(f"xl/worksheets/sheet{sheet_no}.xml").decode("utf-8")
    table = next(z.read(n).decode("utf-8") for n in z.namelist()
                 if re.match(r"xl/tables/table\d+\.xml$", n) and 'name="Параметры"' in z.read(n).decode("utf-8"))
    for column in module.PARAMS_COLUMNS:
        assert f'name="{column}"' in table
    assert 'ref="A1:C2"' in table
    assert "CELL(" in sheet and "ВОР.xlsx" in sheet and "СО.xlsx" in sheet
    assert 'fullCalcOnLoad="1"' in z.read("xl/workbook.xml").decode("utf-8")


def test_connections_and_defined_names(book):
    module, z = book
    connections = z.read("xl/connections.xml").decode("utf-8")
    connection_ids = re.findall(r'<connection id="(\d+)"', connections)
    assert len(connection_ids) == len(set(connection_ids))
    for name in [*module.QUERY_SHEETS, *module.CONNECTION_ONLY]:
        assert f"Location={name}" in connections
    wb = z.read("xl/workbook.xml").decode("utf-8")
    sheets = re.findall(r'<sheet name="([^"]+)"', wb)
    local_ids = [int(i) for i in re.findall(r'<definedName name="ExternalData_1" localSheetId="(\d+)"', wb)]
    assert len(local_ids) == len(set(local_ids))
    assert all(0 <= i < len(sheets) for i in local_ids)
    for qt in (n for n in z.namelist() if n.startswith("xl/queryTables/")):
        assert re.search(r'connectionId="(\d+)"', z.read(qt).decode("utf-8")).group(1) in connection_ids
    content_types = z.read("[Content_Types].xml").decode("utf-8")
    for name in z.namelist():
        if re.match(r"xl/(worksheets/sheet|tables/table|queryTables/queryTable)\d+\.xml$", name):
            assert "/" + name in content_types


def test_query_columns_match_result_queries(book):
    """Столбцы заготовок таблиц совпадают с `Колонки` в M-коде запросов сверки."""
    module, _z = book
    code = open(os.path.join(ROOT, "PQ", "ВОР+СО", "запросы", "Только_в_ВОР.pq"), encoding="utf-8").read()
    columns = re.search(r"Колонки = \{(.*?)\},", code, re.DOTALL).group(1)
    assert re.findall(r'"([^"]+)"', columns) == module.QUERY_SHEETS["Только_в_ВОР"][0]
    code = open(os.path.join(ROOT, "PQ", "ВОР+СО", "запросы", "Ошибки.pq"), encoding="utf-8").read()
    columns = re.search(r"Колонки = \{(.*?)\},", code, re.DOTALL).group(1)
    assert re.findall(r'"([^"]+)"', columns) == module.QUERY_SHEETS["Ошибки"][0]


def test_link_query_has_pair_columns(book):
    """Новые столбцы Связь_ВОР_СО есть и в листе шаблона, и в M-коде запроса."""
    module, _z = book
    code = open(os.path.join(ROOT, "PQ", "ВОР+СО", "запросы", "Связь_ВОР_СО.pq"), encoding="utf-8").read()
    for column in ("ВОР_СтрокГруппы", "СО_СтрокГруппы", "СО_УчтеноОдинРаз", "ВОР_УчтеноОдинРаз", "СтатусПары", "ОценкаПары", "ЭтоПара"):
        assert column in module.QUERY_SHEETS["Связь_ВОР_СО"][0]
        assert f'"{column}"' in code


def test_builder_columns_match_python_sheets(book):
    """Заготовки таблиц сборщика = колонки модели Python (`Пересечение`, `Только_в_СО`)."""
    module, _z = book
    assert module.QUERY_SHEETS["Пересечение"][0] == list(pq_sheets.CROSSING_COLUMNS)
    assert module.QUERY_SHEETS["Только_в_СО"][0] == list(pq_sheets.ONLY_SO_COLUMNS)
    for name, (columns, widths) in module.QUERY_SHEETS.items():
        assert len(widths) <= len(columns), name   # недостающие ширины сборщик добивает сам


def _sheet(target: str, sheet: str) -> tuple[list[str], str]:
    """Тексты ячеек 1-й строки листа и XML листа."""
    with zipfile.ZipFile(target) as z:
        text = z.read(xlsx.sheet_path(z, sheet)).decode("utf-8")
        strings = re.findall(r"<si><t[^>]*>(.*?)</t></si>",
                             z.read("xl/sharedStrings.xml").decode("utf-8"), re.DOTALL)
    header = [strings[int(i)] for i in re.findall(r'<c r="[A-Z]+1"[^>]*t="s"><v>(\d+)</v></c>', text)]
    return header, text


def _table(target: str, sheet: str) -> str:
    with zipfile.ZipFile(target) as z:
        sheet_file = xlsx.sheet_path(z, sheet)
        return z.read(xlsx.table_path(z, sheet_file, sheet)).decode("utf-8")


@pytest.mark.skipif(not os.path.isfile(WORKING), reason="нет шаблона ВОР+СО (xlsx в .gitignore)")
def test_working_template_columns_match_queries():
    """Рабочий шаблон отдаёт столько же столбцов, сколько запросы и модель Python."""
    assert _sheet(WORKING, "Пересечение")[0] == list(pq_sheets.CROSSING_COLUMNS)
    assert _sheet(WORKING, "Только_в_СО")[0] == list(pq_sheets.ONLY_SO_COLUMNS)


def _query(target: str, sheet: str) -> str:
    """XML queryTable листа (часть, которая связывает таблицу с запросом)."""
    with zipfile.ZipFile(target) as z:
        table = os.path.basename(xlsx.table_path(z, xlsx.sheet_path(z, sheet), sheet))
        rels = z.read(f"xl/tables/_rels/{table}.rels").decode("utf-8")
        return z.read("xl/queryTables/" + re.search(r'Target="\.\./queryTables/([^"]+)"', rels).group(1)).decode("utf-8")


@pytest.fixture()
def stale_book(tmp_path, monkeypatch):
    """Книга, собранная до правки запросов: `Пересечение` без `Связь`, `Только_в_СО` из 15 колонок."""
    monkeypatch.syspath_prepend(os.path.join(ROOT, "scripts"))
    monkeypatch.chdir(ROOT)
    module = importlib.import_module("make_vor_so_template")
    target = str(tmp_path / "старая.xlsx")
    monkeypatch.setattr(module, "TARGET", target)
    full = {name: (list(columns), list(widths)) for name, (columns, widths) in module.QUERY_SHEETS.items()}
    stale = dict(full)
    stale["Пересечение"] = ([c for c in full["Пересечение"][0] if c != "Связь"], full["Пересечение"][1][:8])
    stale["Только_в_СО"] = (["ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица", "Строка",
                            "Раздел", "Комплект", "NПП", "НаименованиеИТехХар", "ЕдИзм", "КолВо", "Примечание", "КлючСО"],
                           [46, 28, 14, 12, 50, 9, 8, 50, 12, 10, 60, 10, 10, 30, 60])
    monkeypatch.setattr(module, "QUERY_SHEETS", stale)
    module.build()
    monkeypatch.setattr(module, "QUERY_SHEETS", full)
    return module, target, full


def test_sync_columns_catches_up_stale_book(stale_book):
    """`sync_columns` догоняет шапки старой книги, не трогая строки и ячейку даты 2-й строки."""
    module, target, full = stale_book
    assert "Связь" not in _table(target, "Пересечение")
    assert len(re.findall(r"<queryTableField\b", _query(target, "Только_в_СО"))) == 15
    assert module.sync_columns(target) == ["Пересечение", "Только_в_СО"]
    assert module.sync_columns(target) == []          # повтор ничего не меняет
    for name in ("Пересечение", "Только_в_СО"):
        columns = full[name][0]
        last = xlsx.col_letter(len(columns) - 1)
        header, text = _sheet(target, name)
        assert header == columns
        header_row = re.search(r'<row r="1".*?</row>', text, re.DOTALL).group(0)
        assert "style=" not in header_row   # у ячейки <c> формат задаёт s, style бывает только у <col>
        assert f'<c r="{xlsx.col_letter(columns.index("ДатаИзм"))}1" s="' in header_row
        assert f'<tableColumns count="{len(columns)}">' in _table(target, name)
        assert f'ref="A1:{last}2"' in _table(target, name)
        assert f'<dimension ref="A1:{last}2"/>' in text
        assert f'<queryTableFields count="{len(columns)}">' in _query(target, name)
        assert f'nextId="{len(columns) + 1}"' in _query(target, name)
        # ячейка даты во 2-й строке на месте: на ней держится формат даты (test_template_dates)
        date_cell = xlsx.col_letter(columns.index("ДатаИзм")) + "2"
        assert f'<c r="{date_cell}" s="' in text
    with zipfile.ZipFile(target) as z:
        book = z.read("xl/workbook.xml").decode("utf-8")
    assert "Только_в_СО!$A$1:$U$2" in book and "Пересечение!$A$1:$I$2" in book
