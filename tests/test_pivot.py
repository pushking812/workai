"""Лист `Сводная` без сводной таблицы (`core/pivot.py`).

Проверяется то, ради чего сводная переведена на Python: объём ВОР и `СуммаСО`
работы стоят в одной строке работы, объём СО — в материалах и строках СО,
значения — числа (не текст DAX), группы строк разделяются по комплектам, а
группировка пишется «Структурой» Excel (`outlineLevel`) без самого Excel.
"""

from __future__ import annotations

import os
import zipfile

import openpyxl

from core import pivot, workbook
from core.pq_model import link_table


def _link(work, material, vor=0.0, so=0.0, npp="1.1", status="единственная",
          reference=None, comparable=1, project="П-1", so_row=1, unit="шт."):
    """Строка таблицы связи (`Связь_ВОР_СО`) для тестов."""
    row = {name: None for name in link_table.COLUMNS}
    row.update({
        "ШифрПроекта": project, "НомИзмПроекта": 1, "ДатаИзм": "2026-05-20",
        "ИмяФайла": "ВОР.docx", "Таблица": "Таблица_1", "Строка": so_row,
        "NПП": so_row, "НаименованиеРабот": work, "ЕдИзм": unit, "КолВо": vor,
        "ДопКолВО": 0, "NППСО": npp, "КлючСО": "%s|%s" % (project, npp),
        "СО_ИмяФайла": "СО.docx" if npp else "", "СО_Таблица": "Таблица_2",
        "СО_Строка": so_row if npp else None, "СО_Раздел": "", "СО_Комплект": "",
        "СО_NПП": npp, "СО_НаименованиеИТехХар": material, "СО_ЕдИзм": unit,
        "СО_КолВо": so, "СО_Примечание": "", "ВОР_СтрокГруппы": 1,
        "СО_СтрокГруппы": 1 if npp else 0,
        "СО_УчтеноОдинРаз": 1 if so else 0, "ВОР_УчтеноОдинРаз": 1 if vor else 0,
        "СтатусПары": status, "ОценкаПары": 1, "ЭтоПара": 1 if npp else 0,
        "СО_Справочно": reference, "Сравнимо": comparable,
    })
    return row


def test_vor_and_so_volumes_are_in_the_work_row():
    """`СуммаВОР` и `СуммаСО` работы — в одной строке работы, не текстом."""
    rows = [
        _link("Работа", "Материал A", vor=2, so=2),
        _link("Работа", "Материал B", vor=3, so=0, npp="", status="нет аналога (другая единица)",
              comparable=0, so_row=2),
    ]
    work = pivot.build(rows)[0]["Работы"][0]
    assert work["НаименованиеРабот"] == "Работа"
    assert work["СуммаВОР"] == 5
    assert work["СуммаСО"] == 2  # подытог работы: только материалы со сравнением
    assert [item["СО_НаименованиеИТехХар"] for item in work["Материалы"]] == ["Материал A", "Материал B"]
    assert [item["СуммаСО"] for item in work["Материалы"]] == [2.0, None]


def test_share_rows_become_details():
    """Один материал — несколько пунктов СО: пункты выносятся строками (колонки `ПунктыСО` нет)."""
    rows = [
        _link("Работа", "Кабель", vor=100, so=60, npp="2.1", so_row=5),
        _link("Работа", "Кабель", vor=0, so=40, npp="2.2", so_row=6),
    ]
    material = pivot.build(rows)[0]["Работы"][0]["Материалы"][0]
    assert material["СуммаСО"] == 100
    assert [item["СО_NПП"] for item in material["Детали"]] == ["2.1", "2.2"]
    assert "ПунктыСО" not in pivot.HEADERS


def test_reference_volume_counted_once_per_so_row():
    """`СправочноСО` — полный объём СО, по одной строке СО (дубли не суммируются)."""
    rows = [
        _link("Работа", "Герметик", vor=1, so=0, npp="2.12", reference=0.5, so_row=4),
        _link("Работа", "Герметик", vor=1, so=0, npp="2.12", reference=0.5, so_row=4),
    ]
    material = pivot.build(rows)[0]["Работы"][0]["Материалы"][0]
    assert material["СправочноСО"] == 0.5
    assert material["СтатусСвязи"] == "единственная"


def test_statuses_are_distinct():
    """`СтатусСвязи` — различные статусы пары через `" | "`."""
    rows = [
        _link("Работа", "Материал", vor=1, so=0.5, npp="3.1", status="доля по КолВо", so_row=1),
        _link("Работа", "Материал", vor=0, so=0.5, npp="3.2", status="доля по КолВо", so_row=2),
        _link("Работа", "Материал", vor=0, so=0.5, npp="3.3", status="по объёму", so_row=3),
    ]
    material = pivot.build(rows)[0]["Работы"][0]["Материалы"][0]
    assert material["СтатусСвязи"] == "доля по КолВо | по объёму"
    assert len(material["Детали"]) == 3


def test_kit_key_splits_kits_of_one_project():
    """Разные комплекты одного шифра не сливаются, когда ключ группы — комплект."""
    rows = [
        _link("Работа", "Материал", vor=1, so=1, project="П-1"),
        {**_link("Работа", "Материал", vor=2, so=2, project="П-1"),
         "НомИзмПроекта": 0, "ДатаИзм": "2023-06-19"},
    ]
    assert len(pivot.build(rows)) == 1  # по умолчанию ключ — шифр
    groups = pivot.build(rows, key_columns=pivot.KIT_KEY)
    assert [group["Группа"] for group in groups] == ["П-1, изм. 0, 19.06.2023",
                                                     "П-1, изм. 1, 20.05.2026"]
    assert [group["Работы"][0]["СуммаВОР"] for group in groups] == [2.0, 1.0]


def test_numbers_are_values_not_text():
    """Количества — числа с форматом `# ##0.############`, а не текст DAX."""
    assert pivot.as_number("1 234,5") == 1234.5
    values = pivot.sheet_rows(pivot.build([_link("Работа", "Материал", vor=0.0035, so=1)]))
    work = values[1]["cells"]
    assert work[1] == ("number", 0.0035, "work_amount")
    assert work[2] == ("number", 1.0, "work_amount_int")


def test_sheet_rows_levels_for_one_project():
    """Один комплект: работа — уровень 0, материал — 1, строка СО — 2."""
    rows = [_link("Работа", "Материал", vor=1, so=1)]
    values = pivot.sheet_rows(pivot.build(rows))
    assert [cell[1] for cell in values[0]["cells"]] == list(pivot.HEADERS)
    assert [row.get("level") or 0 for row in values[1:]] == [0, 1, 2]


def test_sheet_rows_adds_group_level_for_many_groups():
    """Несколько шифров: группа — уровень 0, работа — 1, материал — 2, строка СО — 3."""
    rows = [
        _link("Работа", "Материал", vor=1, so=1, project="П-1"),
        _link("Работа", "Материал", vor=2, so=2, project="П-2"),
    ]
    values = pivot.sheet_rows(pivot.build(rows))
    assert [row.get("level") or 0 for row in values[1:]] == [0, 1, 2, 3, 0, 1, 2, 3]
    assert [values[1]["cells"][0][1], values[5]["cells"][0][1]] == ["П-1", "П-2"]


def test_sheet_rows_flat_sum_by_row():
    """ВОР/СО без пары: одна строка на наименование, сумма в нужной колонке сводной."""
    groups = pivot.build_flat([{"Группа": "П-1", "Строка": "Материал", "Объём": "2"},
                               {"Группа": "П-1", "Строка": "Материал", "Объём": 1.5}])
    values = pivot.sheet_rows_flat(groups, 2)
    assert [cell[1] for cell in values[0]["cells"]] == list(pivot.HEADERS)
    assert values[1]["cells"] == [("text", "Материал", "material"),
                                  ("text", "", None),
                                  ("number", 3.5, "number")]
    assert values[1]["level"] == 0


def test_sections_tree_with_levels_subtotals_and_total():
    """Сводная с разделами: уровни «Структуры», итоги разделов и общий итог."""
    records = [
        {"Раздел": "ОБОРУДОВАНИЕ", "Строка": "Монтаж", "Объём": 2},
        {"Раздел": "ОБОРУДОВАНИЕ | Шкафы", "Строка": "Установка", "Объём": 1},
        {"Раздел": "ПРОЧЕЕ", "Строка": " Работа ", "Объём": "3,5"},
    ]
    groups = pivot.build_sections(records)
    assert [group["Имя"] for group in groups] == ["ОБОРУДОВАНИЕ", "ПРОЧЕЕ"]
    assert groups[0]["Итог"] == [3.0] and groups[1]["Итог"] == [3.5]
    assert [child["Имя"] for child in groups[0]["Дети"]] == ["Шкафы"]
    assert groups[0]["Дети"][0]["Итог"] == [1.0]
    assert groups[0]["Дети"][0]["Вид"] == "разделу"

    rows = pivot.sheet_rows_sections(groups, ("Названия строк", "СуммаВОР"))
    assert [cell[1] for cell in rows[0]["cells"]] == ["Названия строк", "СуммаВОР"]
    labels = [row["cells"][0][1] for row in rows[1:]]
    assert labels == ["ОБОРУДОВАНИЕ", "Монтаж", "Шкафы", "Установка",
                      "Итог по разделу Шкафы", "Итог по разделу ОБОРУДОВАНИЕ",
                      "ПРОЧЕЕ", "Работа", "Итог по разделу ПРОЧЕЕ", "Общий итог"]
    assert [row.get("level") or 0 for row in rows[1:]] == [0, 1, 1, 2, 1, 0, 0, 1, 0, 0]
    assert rows[-1]["cells"][1][1] == 6.5  # общий итог по всем разделам


def test_sections_without_sections_put_items_on_top():
    """Разделов в данных нет — пункты идут верхним уровнем, итог один общий."""
    groups = pivot.build_sections([{"Раздел": "", "Строка": "Работа", "Объём": 1}])
    assert groups[0]["БезЗаголовка"] is True and groups[0]["Итог"] == [1.0]
    rows = pivot.sheet_rows_sections(groups, ("Названия строк", "Сумма"))
    assert [row["cells"][0][1] for row in rows[1:]] == ["Работа", "Общий итог"]
    assert [row.get("level") or 0 for row in rows[1:]] == [0, 0]


def test_sections_empty_records_keep_header_only():
    """Нет строк — сводная держит только шапку, итогов не пишется."""
    rows = pivot.sheet_rows_sections([], ("Названия строк", "Сумма"))
    assert len(rows) == 1 and rows[0]["cells"][0][1] == "Названия строк"


def test_write_book_fills_sheet_with_outline(tmp_path):
    """`write_book` пишет лист значениями, числами и уровнями «Структуры»."""
    path = str(tmp_path / "book.xlsx")
    book = openpyxl.Workbook()
    book.active.title = pivot.SHEET
    book.create_sheet("ДанныеДокументов")
    book.save(path)

    count = pivot.write_book(path, [_link("Работа", "Материал", vor=1, so=1)])
    assert count == 3  # работа, материал и строка СО

    book = openpyxl.load_workbook(path)
    sheet = book[pivot.SHEET]
    assert [cell.value for cell in sheet[1]] == list(pivot.HEADERS)
    assert (sheet["A2"].value, sheet["B2"].value, sheet["C2"].value) == ("Работа", 1, 1)
    assert sheet["C3"].value == 1
    assert sheet["B2"].number_format == pivot.INTEGER_FORMAT
    assert sheet["C2"].number_format == pivot.INTEGER_FORMAT
    assert sheet.row_dimensions[3].outline_level == 1
    assert sheet.row_dimensions[4].outline_level == 2
    assert book.sheetnames == [pivot.SHEET, "ДанныеДокументов"]
    book.close()

    with zipfile.ZipFile(path) as archive:
        xml = archive.read("xl/worksheets/sheet1.xml").decode("utf-8")
        styles = archive.read("xl/styles.xml").decode("utf-8")
    assert 'outlinePr summaryBelow="0"' in xml
    assert pivot.NUMBER_FORMAT in styles


def test_sections_keep_document_order_and_number_column():
    """Сводная с разделами: пункты в исходном порядке, номер пункта — колонкой `Пункт`."""
    records = [
        {"Раздел": "ОБОРУДОВАНИЕ | Шкафы", "Пункт": "2.2", "Строка": "Шкаф В", "Объём": 3},
        {"Раздел": "ОБОРУДОВАНИЕ | Шкафы", "Пункт": "2.1", "Строка": "Шкаф А", "Объём": 5},
    ]
    groups = pivot.build_sections(records)
    values = pivot.sheet_rows_sections(
        groups, (pivot.NUMBER_HEADER, pivot.ROW_HEADER, "СуммаВОР"))
    assert [cell[1] for cell in values[0]["cells"]] == [
        pivot.NUMBER_HEADER, pivot.ROW_HEADER, "СуммаВОР"]
    labels = [row["cells"][1][1] for row in values[1:]]
    # без сортировки: порядок пунктов как в документе (2.2 раньше 2.1)
    assert labels == ["ОБОРУДОВАНИЕ", "Шкафы", "Шкаф В", "Шкаф А",
                      "Итог по разделу Шкафы", "Итог по разделу ОБОРУДОВАНИЕ",
                      pivot.TOTAL_LABEL]
    assert [row["cells"][0][1] for row in values[1:]] == [
        "", "", "2.2", "2.1", "", "", ""]
    assert [row.get("level") or 0 for row in values[1:]] == [0, 1, 2, 2, 1, 0, 0]
    assert values[-1]["cells"][2] == ("number", 8.0, "work_amount_int")


def test_sections_kit_row_is_level_with_its_amount():
    """Комплект «… в составе:» — уровень со своей строкой; пункты ниже, без итога комплекта."""
    records = [
        {"Раздел": "Кабельная продукция", "Пункт": "3.1", "Комплект": "3.1",
         "Строка": "ОКЛ «Спецкаблайн» в составе:", "Объём": 1},
        {"Раздел": "Кабельная продукция", "Пункт": "3.1.1", "Комплект": "3.1",
         "Строка": "Кабель 1х2х0,5", "Объём": 10},
        {"Раздел": "Кабельная продукция", "Пункт": "3.2", "Комплект": "",
         "Строка": "Провод заземления", "Объём": 5},
    ]
    groups = pivot.build_sections(records, kit_key="Комплект", kit_in_path=True)
    values = pivot.sheet_rows_sections(
        groups, (pivot.NUMBER_HEADER, pivot.ROW_HEADER, "СуммаСО"))
    labels = [row["cells"][1][1] for row in values[1:]]
    assert labels == ["Кабельная продукция", "ОКЛ «Спецкаблайн» в составе:",
                      "Кабель 1х2х0,5", "Провод заземления",
                      "Итог по разделу Кабельная продукция", pivot.TOTAL_LABEL]
    assert [row["cells"][0][1] for row in values[1:]] == ["", "3.1", "3.1.1", "3.2", "", ""]
    assert [row.get("level") or 0 for row in values[1:]] == [0, 1, 2, 1, 0, 0]
    # своя строка комплекта со своим объёмом и без «Итог по комплекту»
    assert values[2]["cells"][2] == ("number", 1.0, "work_amount_int")
    assert values[-1]["cells"][2] == ("number", 16.0, "work_amount_int")
    assert not any(pivot.SUBTOTAL_LABEL in str(label) and "комплект" in str(label)
                   for label in labels)


# --- синтетическая книга с моделью данных и сводной --------------------------
# `PQ/ВОР+СО/шаблон ВОР+СО.xlsx` собирает Python (`make_vor_so_template.py`): модели
# данных и сводной в нём нет, их добавляет в книгу Excel вручную. Поэтому
# `drop_data_model` проверяется на книге openpyxl + догруженных частях модели.
_PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_DOC_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_SML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def _relationship(rid: str, kind: str, target: str) -> str:
    return f'<Relationship Id="{rid}" Type="{_DOC_NS}/{kind}" Target="{target}"/>'


def _rels_xml(*relationships: str) -> str:
    return f'{_XML_HEAD}<Relationships xmlns="{_PKG_NS}">{"".join(relationships)}</Relationships>'


_MODEL_PARTS: dict[str, str | bytes] = {
    "xl/model/item.data": b"PK\x03\x04data-model",
    "xl/metadata.xml": (f'{_XML_HEAD}<metadata xmlns="{_SML_NS}"><metadataTypes count="0"/>'
                        '<futureMetadata count="0"/><cellMetadata count="0"/></metadata>'),
    "xl/pivotTables/pivotTable1.xml": (
        f'{_XML_HEAD}<pivotTableDefinition xmlns="{_SML_NS}" name="Сводная1" cacheId="1"'
        ' dataCaption="Значения"/>'),
    "xl/pivotTables/_rels/pivotTable1.xml.rels": _rels_xml(
        _relationship("rId1", "pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml")),
    "xl/pivotCache/pivotCacheDefinition1.xml": (
        f'{_XML_HEAD}<pivotCacheDefinition xmlns="{_SML_NS}" xmlns:r="{_DOC_NS}" r:id="rId2"'
        ' refreshOnLoad="1" recordCount="2"><cacheSource type="worksheet">'
        '<worksheetSource ref="A1:B2" sheet="ДанныеДокументов"/></cacheSource>'
        '<cacheFields count="0"/></pivotCacheDefinition>'),
    "xl/queryTables/queryTable1.xml": (
        f'{_XML_HEAD}<queryTable xmlns="{_SML_NS}" name="Связь_ВОР_СО" connectionId="2"/>'),
    "xl/connections.xml": (
        f'{_XML_HEAD}<connections xmlns="{_SML_NS}">'
        '<connection id="1" name="ThisWorkbookDataModel" type="5" refreshedVersion="15">'
        '<dbPr command="Model"/></connection>'
        '<connection id="2" name="Связь_ВОР_СО" type="5" refreshedVersion="15"><dbPr'
        ' connection="Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Связь_ВОР_СО"'
        ' command="SELECT * FROM [Связь_ВОР_СО]"/></connection></connections>'),
}


def _sheet_rels_with_pivot(text: str) -> str:
    """К отношениям листа добавляются сводная и таблица запроса."""
    return _rels_xml(
        _relationship("rId1", "pivotTable", "../pivotTables/pivotTable1.xml"),
        _relationship("rId2", "queryTable", "../queryTables/queryTable1.xml"))


def _workbook_with_cache(text: str) -> str:
    return text.replace(
        "</sheets>",
        '</sheets><pivotCaches><pivotCache cacheId="1" r:id="rIdCache1"/></pivotCaches>', 1)


def _workbook_rels_with_model(text: str) -> str:
    extra = (_relationship("rIdCache1", "pivotCacheDefinition",
                           "pivotCache/pivotCacheDefinition1.xml")
             + _relationship("rIdConn1", "connections", "connections.xml")
             + _relationship("rIdMeta1", "sheetMetadata", "metadata.xml"))
    return text.replace("</Relationships>", extra + "</Relationships>", 1)


def _content_types_with_model(text: str) -> str:
    extra = (
        '<Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.'
        'openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/>'
        '<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.'
        'openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/>'
        '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-'
        'officedocument.spreadsheetml.sheetMetadata+xml"/>'
        '<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-'
        'officedocument.spreadsheetml.connections+xml"/>'
        '<Override PartName="/xl/queryTables/queryTable1.xml" ContentType="application/vnd.'
        'openxmlformats-officedocument.spreadsheetml.queryTable+xml"/>'
        '<Default Extension="data" ContentType="application/vnd.openxmlformats-officedocument'
        '.model+data"/>')
    return text.replace("</Types>", extra + "</Types>", 1)


def _model_book(path: str) -> str:
    """Книга как шаблон после Excel: листы, модель данных, сводная и запрос."""
    book = openpyxl.Workbook()
    book.active.title = pivot.SHEET
    sheet = book.create_sheet("ДанныеДокументов")
    sheet.append(["НаименованиеРабот", "КолВо"])
    sheet.append(["Работа", 1])
    book.save(path)
    book.close()

    edits = {
        "xl/worksheets/_rels/sheet1.xml.rels": _sheet_rels_with_pivot,
        "xl/workbook.xml": _workbook_with_cache,
        "xl/_rels/workbook.xml.rels": _workbook_rels_with_model,
        "[Content_Types].xml": _content_types_with_model,
    }
    tmp = path + ".tmp"
    with zipfile.ZipFile(path) as src:
        data = {name: src.read(name) for name in src.namelist()}
        order = [info.filename for info in src.infolist()]
    for name, payload in _MODEL_PARTS.items():
        data[name] = payload.encode("utf-8") if isinstance(payload, str) else payload
    for name, change in edits.items():
        current = data.get(name, _rels_xml().encode("utf-8")).decode("utf-8")
        data[name] = change(current).encode("utf-8")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for name in order:
            dst.writestr(name, data.pop(name))
        for name, payload in data.items():
            dst.writestr(name, payload)
    os.replace(tmp, path)
    return path


def test_drop_data_model_keeps_queries(tmp_path):
    """Снятие модели: части пивота и модели уходят, запросы и таблицы остаются."""
    target = _model_book(str(tmp_path / "book.xlsx"))
    dropped = workbook.drop_data_model(target)
    assert "xl/model/item.data" in dropped
    assert "xl/pivotTables/pivotTable1.xml" in dropped
    assert "xl/pivotCache/pivotCacheDefinition1.xml" in dropped  # по отношениям сводной
    assert "xl/pivotTables/_rels/pivotTable1.xml.rels" in dropped
    assert "xl/metadata.xml" in dropped

    with zipfile.ZipFile(target) as archive:
        names = archive.namelist()
        types = archive.read("[Content_Types].xml").decode("utf-8")
        book_xml = archive.read("xl/workbook.xml").decode("utf-8")
        connections = archive.read("xl/connections.xml").decode("utf-8")
    assert not [name for name in names if "pivot" in name or name.startswith("xl/model/")]
    assert "xl/metadata.xml" not in names
    assert "pivotCacheDefinition" not in types and 'Extension="data"' not in types
    assert "<pivotCaches" not in book_xml
    assert "xl/queryTables/queryTable1.xml" in names
    assert "ThisWorkbookDataModel" not in connections
    assert "Microsoft.Mashup.OleDb.1" in connections  # соединения запросов на месте

    book = openpyxl.load_workbook(target)
    assert pivot.SHEET in book.sheetnames
    book.close()
