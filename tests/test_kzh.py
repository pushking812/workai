"""Книга КЖ: канонический состав журнала (7 колонок) и сборка книги.

Многострочную шапку КЖ парсер склеивает в ключи (`Трасса|Начало`,
`КабельПровод|ПоПроекту|Марка`), блок «Проложен» отбрасывает. Книга КЖ берёт
только `core.kzh.KZH_ORDER`: проход через трубу, протяжной ящик и бирки остаются
только в сохранённых данных документа. Здесь же проверяется, что КЖ попадает в
«Сформировать отчеты» и получает книгу Python-сборки с версиями.
"""

from __future__ import annotations

import datetime as dt
import os

import openpyxl
import pytest

from api.controller import Controller
from core import database, documents_import, documents_store, kit_report, kit_rows, kzh, pivot, versions
from core import cable_link
from core.parsers.header_profiles import ParsedTable

KIT_CODE = "ЕСТ-ПМ-80825-Р-1-ЭС1"

# Шапки, которые парсер отдаёт для КЖ (все варианты 22 файлов из
# `data/exports/headers/headers_КЖ.xlsx`): cable_basic, cable_section (короткие
# имена «ПоПроекту|…» — та же колонка) и cable_pipes с проходом через трубу и
# бирками.
CABLE_BASIC = [
    "ОбозначениеКабеляПро", "Трасса|Начало", "Трасса|Конец",
    "КабельПровод|ПоПроекту|Марка", "КабельПровод|ПоПроекту|КолЧислоИСечЖил",
    "КабельПровод|ПоПроекту|ДлинаМ",
]
CABLE_SECTION = [
    "ОбозначениеКабеляПро", "Трасса|Начало", "Трасса|Конец", "УчастокТрассыКаб",
    "ПоПроекту|Марка", "ПоПроекту|КолЧислоИСечЖил", "ПоПроекту|ДлинаМ",
]
CABLE_PIPES = [
    "ОбозначениеКабеляПро", "Трасса|Начало", "Трасса|Конец",
    "ПроходЧерез|Трубу|Обозначение", "ПроходЧерез|Трубу|ДиамПоСтаМм",
    "ПроходЧерез|Трубу|ДлинаМ", "ПроходЧерез|ПротяжЯщикN",
    "КабельПровод|ПоПроекту|Марка", "КабельПровод|ПоПроекту|КолЧислоИСечЖил",
    "КабельПровод|ПоПроекту|ДлинаМ",
    "NКабеляИЦвеБир", "МаркировкаКабелей|СторонаБирки|Лицевая",
    "МаркировкаКабелей|СторонаБирки|Оборотная",
]
CABLE_SECTION_CANONICAL = [
    "ОбозначениеКабеляПро", "Трасса|Начало", "Трасса|Конец", "УчастокТрассыКаб",
    "КабельПровод|ПоПроекту|Марка", "КабельПровод|ПоПроекту|КолЧислоИСечЖил",
    "КабельПровод|ПоПроекту|ДлинаМ",
]
# Первый столбец разорван переносом («Обозна- чение кабеля, провода»): парсер
# отдаёт `ОбознаЧениеКабПро`. Роль находится по варианту справочника (версия 9).
WRAPPED_HEADER = [
    "ОбознаЧениеКабПро", "Трасса|Начало", "Трасса|УчастокТрассыКаб", "Трасса|Конец",
    "КабельПровод|ПоПроекту|Марка", "КабельПровод|ПоПроекту|КолЧислоИСечЖил",
    "КабельПровод|ПоПроекту|ДлинаМ",
]
WRAPPED_CANONICAL = [
    "ОбозначениеКабеляПро", "Трасса|Начало", "УчастокТрассыКаб", "Трасса|Конец",
    "КабельПровод|ПоПроекту|Марка", "КабельПровод|ПоПроекту|КолЧислоИСечЖил",
    "КабельПровод|ПоПроекту|ДлинаМ",
]
# «Участок трассы кабеля» под группой «Трасса» и кабельный лоток в «Проход через».
TRASS_HEADER = [
    "ОбозначениеКабеляПро", "Трасса|Начало", "Трасса|УчастокТрассыКаб", "Трасса|Конец",
    "ПроходЧерез|КабЛотокМ",
]
TRASS_CANONICAL = [
    "ОбозначениеКабеляПро", "Трасса|Начало", "УчастокТрассыКаб", "Трасса|Конец",
    "ПроходЧерез|КабЛотокМ",
]
# Шапка с подколонками трассы (журналы ИСЦ, СКС, СЧ — версия словаря 12): все
# подколонки получают роль `Трасса|Начало`/`Трасса|Конец`, а «Марка» в блоке
# конца — отдельная роль только для БД (`kzh.KZH_DROPPED`). Значения подколонок
# склеиваются в одну ячейку (`documents_import.join_roles`).
SUB_TRACE_HEADER = [
    "ОбозначениеКабеляПро",
    "Трасса|Начало|СтойкаИсц", "Трасса|Начало|ПатчПанельКом", "Трасса|Начало|Порт",
    "Трасса|Конец|Шкаф", "Трасса|Конец|ПатчПанельОптКро", "Трасса|Конец|Порт",
    "Трасса|Конец|Марка",
    "КабельПровод|ПоПроекту|Марка", "КабельПровод|ПоПроекту|КолЧислоИСечЖил",
    "КабельПровод|ПоПроекту|ДлинаМ",
]
SUB_TRACE_CANONICAL = [
    "ОбозначениеКабеляПро",
    "Трасса|Начало", "Трасса|Начало", "Трасса|Начало",
    "Трасса|Конец", "Трасса|Конец", "Трасса|Конец", "Трасса|Конец|Марка",
    "КабельПровод|ПоПроекту|Марка", "КабельПровод|ПоПроекту|КолЧислоИСечЖил",
    "КабельПровод|ПоПроекту|ДлинаМ",
]
# Журналы СКС I этапа (ЕСТ-ПМ-80825-Р-1-СКС, 17.12): у блока «Кабель, провод» нет
# уровня «по проекту» — марка и длина раньше оставались без роли.
SKS_STAGE1_HEADER = [
    "ОбозначениеКабеляПро",
    "Трасса|Начало|Стойка", "Трасса|Начало|ПатчПанельКроПан", "Трасса|Начало|ПортПлинт",
    "Трасса|Конец|Помещение", "Трасса|Конец|ПатчПанельРоз", "Трасса|Конец|ПортПлинт",
    "УчастокТрассыКабПро",
    "КабельПровод|Марка", "КабельПровод|КолЧислоИСечЖил", "КабельПровод|ДлинаМ",
]
SKS_STAGE1_CANONICAL = [
    "ОбозначениеКабеляПро",
    "Трасса|Начало", "Трасса|Начало", "Трасса|Начало",
    "Трасса|Конец", "Трасса|Конец", "Трасса|Конец",
    "УчастокТрассыКаб",
    "КабельПровод|ПоПроекту|Марка", "КабельПровод|ПоПроекту|КолЧислоИСечЖил",
    "КабельПровод|ПоПроекту|ДлинаМ",
]


def _add_cable(connection, name="kzh.doc", table_no=1, rows=None, title=""):
    """Документ КЖ в БД: шапка журнала и строки с каноническими ролями.

    `title` — наименование документа в штампе (`stamp_raw["values"]["документ"]`).
    """
    stamp_raw = ('{"values": {"документ": "%s", "стадия": "Р", "лист": "16.1"}}' % title
                 if title else None)
    file_id = database.add_file(
        connection, "h_" + name, f"/x/{KIT_CODE}/ИЗМ0/{name}", name,
        {"doc_code": f"{KIT_CODE}.КЖ", "doc_type": "КЖ", "revision": "0",
         "revision_date": "2026-05-20", "stamp_status": "OK", "stamp_raw": stamp_raw},
    )
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": table_no,
        "headers": list(CABLE_PIPES),
        "canonical_headers": list(CABLE_PIPES),
        "rows": rows if rows is not None else [],
    }])
    return file_id


@pytest.fixture()
def cable(tmp_path):
    """КЖ с тремя строками: данные, пустая строка и строка только с трубой."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        file_id = _add_cable(connection, rows=[
            {"row_index": 1, "cells": ["1"], "is_empty": False, "canonical": {
                "ОбозначениеКабеляПро": "12000/24-В2",
                "Трасса|Начало": "шкаф ТССМ-1",
                "Трасса|Конец": "шкаф АИИС КУЭ",
                "КабельПровод|ПоПроекту|Марка": "ОККМнг(А)-HF-2х4Е3-(2,7)",
                "КабельПровод|ПоПроекту|ДлинаМ": "335",
                "ПроходЧерез|Трубу|Обозначение": "Т-1",
                "NКабеляИЦвеБир": "1 красная",
            }},
            {"row_index": 2, "cells": [""], "is_empty": True, "canonical": {}},
            {"row_index": 3, "cells": ["3"], "is_empty": False, "canonical": {
                "ПроходЧерез|Трубу|ДиамПоСтаМм": "25",
            }},
        ])
    finally:
        connection.close()
    return db, file_id


def _add_so(connection, name="со.doc"):
    """Документ СО комплекта: кабель той же марки и жильности, что в журнале."""
    file_id = database.add_file(
        connection, "h_" + name, f"/x/{KIT_CODE}/ИЗМ0/{name}", name,
        {"doc_code": f"{KIT_CODE}.СО", "doc_type": "СО", "revision": "0",
         "revision_date": "2026-05-20", "stamp_status": "OK"},
    )
    canonical = {"NПП": "1", "НаименованиеИТехХар": "Кабель ВВГнг(А)-LS",
                 "ТипМаркаОбозначение": "ВВГнг(А)-LS 3х2,5", "ЕдИзм": "м", "КолВо": "10"}
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": ["Поз.", "Наименование и техническая характеристика",
                    "Тип, марка, обозначение", "Ед. изм.", "Кол-во"],
        "canonical_headers": ["NПП", "НаименованиеИТехХар", "ТипМаркаОбозначение",
                              "ЕдИзм", "КолВо"],
        "rows": [{"row_index": 1,
                  "cells": ["1", "Кабель ВВГнг(А)-LS", "ВВГнг(А)-LS 3х2,5", "м", "10"],
                  "canonical": canonical}],
    }])
    return file_id


def _run(db, func, *args):
    connection = database.init_db(db)
    try:
        return func(connection, *args)
    finally:
        connection.close()


def test_order_is_cable_columns_only():
    """Порядок книги — `Раздел`, `Код позиции` и 7 колонок журнала; остальные канонические имена отброшены."""
    assert kzh.KZH_ORDER == tuple(CABLE_SECTION_CANONICAL)
    assert list(kzh.COLUMNS) == (list(kzh.IDENTITY) + [kzh.SECTION, kzh.KZH_ORDER[0], kzh.POSITION]
                                 + list(kzh.KZH_ORDER)[1:])
    assert kzh.SECTION not in kzh.KZH_ORDER
    assert kzh.POSITION not in kzh.KZH_ORDER
    assert set(kzh.KZH_ORDER) | set(kzh.KZH_DROPPED) == set(database.KZH_SYNONYMS)
    for name in kzh.KZH_DROPPED:
        assert name not in kzh.COLUMNS


@pytest.mark.parametrize("headers, expected", [
    (CABLE_BASIC, CABLE_BASIC),
    (CABLE_SECTION, CABLE_SECTION_CANONICAL),
    (CABLE_PIPES, CABLE_PIPES),
    (WRAPPED_HEADER, WRAPPED_CANONICAL),
    (TRASS_HEADER, TRASS_CANONICAL),
    (SUB_TRACE_HEADER, SUB_TRACE_CANONICAL),
    (SKS_STAGE1_HEADER, SKS_STAGE1_CANONICAL),
])
def test_parser_headers_map_to_known_roles(headers, expected):
    """Все шапки КЖ из 22 файлов разбираются без «заголовков без роли»."""
    canonical, unresolved = documents_import.canonical_columns(headers)
    assert canonical == expected
    assert unresolved == []
    assert set(canonical) <= set(kzh.KZH_ORDER) | set(kzh.KZH_DROPPED)


def test_rows_follow_canonical_order_and_skip_empty(cable):
    """Строки — в порядке `KZH_ORDER`, пустые и «только с трубой» пропущены."""
    db, file_id = cable
    columns, rows = _run(db, kzh.build, [file_id])
    assert columns == list(kzh.COLUMNS)
    assert len(rows) == 1
    row = dict(zip(columns, rows[0]))
    assert (row["Документ"], row["Таблица"], row["Строка"]) == ("kzh.doc", 1, 1)
    assert row["ОбозначениеКабеляПро"] == "12000/24-В2"
    # Код позиции — то же обозначение, пока оно не повторяется в документе.
    assert row[kzh.POSITION] == "12000/24-В2"
    assert columns.index(kzh.POSITION) == columns.index("ОбозначениеКабеляПро") + 1
    assert row["Трасса|Начало"] == "шкаф ТССМ-1"
    assert row["Трасса|Конец"] == "шкаф АИИС КУЭ"
    assert row["КабельПровод|ПоПроекту|Марка"] == "ОККМнг(А)-HF-2х4Е3-(2,7)"
    assert row["УчастокТрассыКаб"] == ""
    # длина — число, а не текст: по ней считают суммы
    assert row["КабельПровод|ПоПроекту|ДлинаМ"] == 335
    assert isinstance(row["КабельПровод|ПоПроекту|ДлинаМ"], float)
    # проход через трубу и бирки в книгу не попадают
    assert not [name for name in columns if name in kzh.KZH_DROPPED]


def test_position_code_makes_glued_positions_unique(tmp_path):
    """Повтор обозначения в документе получает `#2`: объём относится к позиции."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        file_id = _add_cable(connection, rows=[
            {"row_index": 1, "cells": ["3061/5"], "is_empty": False, "canonical": {
                "ОбозначениеКабеляПро": "3061/5", "КабельПровод|ПоПроекту|Марка": "ПвБПнг(А)-HF",
                "КабельПровод|ПоПроекту|КолЧислоИСечЖил": "5х2,5",
                "КабельПровод|ПоПроекту|ДлинаМ": "87"}},
            {"row_index": 2, "cells": ["3061/5"], "is_empty": False, "canonical": {
                "ОбозначениеКабеляПро": "3061/5", "КабельПровод|ПоПроекту|Марка": "ППГнг(А)-HF",
                "КабельПровод|ПоПроекту|КолЧислоИСечЖил": "3х2,5",
                "КабельПровод|ПоПроекту|ДлинаМ": "84"}},
            {"row_index": 3, "cells": ["3062/1"], "is_empty": False, "canonical": {
                "ОбозначениеКабеляПро": "3062/1", "КабельПровод|ПоПроекту|Марка": "ППГнг(А)-HF",
                "КабельПровод|ПоПроекту|КолЧислоИСечЖил": "5х6",
                "КабельПровод|ПоПроекту|ДлинаМ": "95"}},
        ])
        columns, rows = kzh.build(connection, [file_id])
    finally:
        connection.close()
    assert [row[columns.index("ОбозначениеКабеляПро")] for row in rows] == [
        "3061/5", "3061/5", "3062/1"]
    assert [row[columns.index(kzh.POSITION)] for row in rows] == ["3061/5", "3061/5#2", "3062/1"]


def test_no_position_column_without_designation_role():
    """Правила «Роли столбцов…» убрали обозначение — колонки `Код позиции` нет.

    Код — это само обозначение кабеля: без него нумеровать нечего, а пустой
    столбец в книге только путает (решение 2026-11-28).
    """
    columns = list(kzh.IDENTITY) + [kzh.SECTION] + [
        name for name in kzh.KZH_ORDER if name != kzh.KZH_ORDER[0]]
    names, rows = kzh.assign_positions(columns, [
        ["kzh.doc", 1, 1, "КЛ-6кВ", "Щит", "Прибор", "", "ВВГнг(А)-LS", "3х2,5", 10]])
    assert names == columns
    assert kzh.POSITION not in names
    # значения остались на своих ролях: строка не сдвинулась
    row = dict(zip(names, rows[0]))
    assert row["КабельПровод|ПоПроекту|ДлинаМ"] == 10
    assert row["Трасса|Начало"] == "Щит"


def test_position_code_is_skipped_without_document_column():
    """Без колонки `Документ` код не заполняется: уникальность по книге не проверить."""
    names, rows = kzh.assign_positions(
        [kzh.KZH_ORDER[0], kzh.LENGTH_COLUMN], [["3061/5", 10]])
    assert kzh.POSITION in names
    assert rows[0][names.index(kzh.POSITION)] == ""


def test_duplicate_notes_explain_repeats():
    """Замечание на лист `Ошибки`: сколько позиций, где и почему повторяется."""
    columns = ["Документ", "Таблица", "Строка", kzh.SECTION, "ОбозначениеКабеляПро",
               "Трасса|Начало", "Трасса|Конец", "УчастокТрассыКаб",
               "КабельПровод|ПоПроекту|Марка", "КабельПровод|ПоПроекту|КолЧислоИСечЖил",
               "КабельПровод|ПоПроекту|ДлинаМ"]
    rows = [
        # одна строка документа разбита на две позиции
        ["kzh.doc", 1, 7, "", "3061/5", "Пом. 1", "Пом. 2", "", "ПвБПнг(А)-HF", "5х2,5", 87.0],
        ["kzh.doc", 1, 7, "", "3061/5", "Пом. 1", "Пом. 2", "", "ППГнг(А)-HF", "3х2,5", 84.0],
        # один номер у двух разных кабелей: разные питающие щиты
        ["kzh.doc", 1, 8, "", "3062/1", "Пом. 1, ЩО-1", "Пом. 3", "", "ППГнг(А)-HF", "5х6", 95.0],
        ["kzh.doc", 1, 9, "", "3062/1", "Пом. 1, ЩО-2", "Пом. 3", "", "ППГнг(А)-HF", "5х6", 20.0],
        # один кабель на двух участках: тот же щит
        ["kzh.doc", 1, 10, "", "3063/1", "Пом. 2, ЩО-3", "Пом. 4", "", "ППГнг(А)-HF", "5х4", 30.0],
        ["kzh.doc", 1, 11, "", "3063/1", "Пом. 2, ЩО-3", "Пом. 5", "", "ППГнг(А)-HF", "5х4", 40.0],
    ]
    columns, rows = kzh.assign_positions(columns, rows)
    notes = kzh.duplicate_notes(columns, rows)
    assert [(document, code) for document, code, _text in notes] == [
        ("kzh.doc", "3061/5"), ("kzh.doc", "3062/1"), ("kzh.doc", "3063/1")]
    assert "позиции одной строки журнала" in notes[0][2]
    assert "т. 1/7, т. 1/7" in notes[0][2]
    assert "разные кабели под одним номером" in notes[1][2]
    assert "один кабель на нескольких участках" in notes[2][2]


def test_glued_length_stays_text():
    """`'87 130 84'` — не длина: миллионы метров в книгу и сводную не попадают."""
    assert kzh.value(kzh.LENGTH_COLUMN, "87 130 84") == "87 130 84"
    assert kzh.value(kzh.LENGTH_COLUMN, "1979") == 1979.0
    assert kzh.value(kzh.LENGTH_COLUMN, "0,5") == 0.5


def test_section_row_becomes_section_column(tmp_path):
    """Строка-раздел журнала не попадает в данные: её текст идёт в колонку `Раздел`."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        file_id = _add_cable(connection, rows=[
            # Раздел — объединённая ячейка: одно и то же значение во всех колонках.
            {"row_index": 1, "cells": ["КЛ-6кВ"], "is_empty": False,
             "canonical": {name: "КЛ-6кВ" for name in kzh.KZH_ORDER}},
            {"row_index": 2, "cells": ["1"], "is_empty": False, "canonical": {
                "ОбозначениеКабеляПро": "КЛ-1", "Трасса|Начало": "Щит",
                "Трасса|Конец": "Прибор", "КабельПровод|ПоПроекту|Марка": "ВВГнг(А)-LS",
                "КабельПровод|ПоПроекту|КолЧислоИСечЖил": "3х2,5",
                "КабельПровод|ПоПроекту|ДлинаМ": "10"}},
            {"row_index": 3, "cells": ["КЛ-0,4кВ"], "is_empty": False,
             "canonical": {name: "КЛ-0,4кВ" for name in kzh.KZH_ORDER}},
            {"row_index": 4, "cells": ["2"], "is_empty": False, "canonical": {
                "ОбозначениеКабеляПро": "КЛ-2", "Трасса|Начало": "Щит",
                "Трасса|Конец": "Розетка", "КабельПровод|ПоПроекту|Марка": "ВВГнг(А)-LS",
                "КабельПровод|ПоПроекту|КолЧислоИСечЖил": "3х1,5",
                "КабельПровод|ПоПроекту|ДлинаМ": "5"}},
        ])
        columns, rows = kzh.build(connection, [file_id])
    finally:
        connection.close()
    index = columns.index(kzh.SECTION)
    assert [row[index] for row in rows] == ["КЛ-6кВ", "КЛ-0,4кВ"]
    assert [row[columns.index("ОбозначениеКабеляПро")] for row in rows] == ["КЛ-1", "КЛ-2"]
    # раздел — уровень сводной, а не марка: внутри разделов только настоящая марка
    groups = kzh.pivot_groups(rows, columns)
    assert {child["Имя"] for group in groups for child in group["Дети"]} == {"ВВГнг(А)-LS"}


def _section_row(index, name, column="Трасса|Начало"):
    """Строка-раздел журнала: подпись одной ячейкой (вторая колонка таблицы)."""
    return {"row_index": index, "cells": ["", name], "is_empty": False,
            "canonical": {column: name}}


def _cable_row(index, code, mark="ВВГнг(А)-LS", section="3х2,5", length="10"):
    """Строка данных журнала с полным набором книжных ролей."""
    return {"row_index": index, "cells": [code], "is_empty": False, "canonical": {
        "ОбозначениеКабеляПро": code, "Трасса|Начало": "Щит", "Трасса|Конец": "Прибор",
        "КабельПровод|ПоПроекту|Марка": mark,
        "КабельПровод|ПоПроекту|КолЧислоИСечЖил": section,
        "КабельПровод|ПоПроекту|ДлинаМ": length}}


def test_section_label_in_one_cell_becomes_section(tmp_path):
    """Раздел одной ячейкой второй колонки («КЛ-6кВ» в ЭС1) — тоже раздел."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        file_id = _add_cable(connection, rows=[
            _section_row(1, "КЛ-6кВ"),
            _cable_row(2, "W1.1"),
            _section_row(3, "КЛ-0,4кВ"),
            _cable_row(4, "N1.1"),
        ])
        columns, rows = kzh.build(connection, [file_id])
    finally:
        connection.close()
    section = columns.index(kzh.SECTION)
    code = columns.index(kzh.KZH_ORDER[0])
    assert [row[code] for row in rows] == ["W1.1", "N1.1"]
    assert [row[section] for row in rows] == ["КЛ-6кВ", "КЛ-0,4кВ"]


def test_section_label_in_first_column_stays_data(tmp_path):
    """Одиночное значение в первой колонке — обозначение кабеля, а не раздел."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        file_id = _add_cable(connection, rows=[
            _cable_row(1, "989/457"),
            {"row_index": 2, "cells": ["989/458"], "is_empty": False,
             "canonical": {"ОбозначениеКабеляПро": "989/458"}},
            _cable_row(3, "989/459"),
        ])
        columns, rows = kzh.build(connection, [file_id])
    finally:
        connection.close()
    section = columns.index(kzh.SECTION)
    code = columns.index(kzh.KZH_ORDER[0])
    assert [row[code] for row in rows] == ["989/457", "989/458", "989/459"]
    assert {row[section] for row in rows} == {""}


def test_section_label_at_table_end_stays_data(tmp_path):
    """Хвост оборванной строки (одиночное значение в конце таблицы) — не раздел."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        file_id = _add_cable(connection, rows=[
            _cable_row(1, "5601/0000", mark="ТЗПпБПнг(А)-HF", section="27x4x0,9", length="1750"),
            {"row_index": 2, "cells": ["пом. 8г по сущ. кабельным конструкциям"],
             "is_empty": False,
             "canonical": {"Трасса|Начало": "пом. 8г по сущ. кабельным конструкциям"}},
        ])
        columns, rows = kzh.build(connection, [file_id])
    finally:
        connection.close()
    section = columns.index(kzh.SECTION)
    assert len(rows) == 2
    assert {row[section] for row in rows} == {""}


def test_section_spread_over_columns_outside_book_roles(tmp_path):
    """Раздел виден по всем колонкам таблицы, а не только по книжным (ЭС1 изм. 0).

    «КЛ-6кВ» стоит одной ячейкой трассы и объединённой ячейкой бирок; в книжные
    роли попадает только трасса, и прежняя проверка раздел не видела.
    """
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        file_id = _add_cable(connection, rows=[
            {"row_index": 1, "cells": ["", "КЛ-6кВ"], "is_empty": False,
             "canonical": {"Трасса|Начало": "КЛ-6кВ", "NКабеляИЦвеБир": "КЛ-6кВ",
                           "МаркировкаКабелей|СторонаБирки|Лицевая": "КЛ-6кВ",
                           "МаркировкаКабелей|СторонаБирки|Оборотная": "КЛ-6кВ"}},
            _cable_row(2, "W1.1", mark="ПвБПнг(А)-HF", section="3х70/35", length="8"),
        ])
        columns, rows = kzh.build(connection, [file_id])
    finally:
        connection.close()
    section = columns.index(kzh.SECTION)
    code = columns.index(kzh.KZH_ORDER[0])
    assert [(row[code], row[section]) for row in rows] == [("W1.1", "КЛ-6кВ")]


def test_pivot_groups_tree_by_section_and_mark():
    """Сводная КЖ: раздел → тип кабеля → марка и жильность, длины суммируются."""
    columns = list(kzh.COLUMNS)
    # Позиции в строках: код позиции идёт сразу после обозначения и здесь совпадает с ним.
    rows = [
        ["кж.docx", 1, 1, "КЛ-6кВ", "КЛ-1", "КЛ-1", "А", "Б", "", "ВВГнг(А)-LS", "3х2,5", 10],
        ["кж.docx", 1, 2, "КЛ-6кВ", "КЛ-2", "КЛ-2", "А", "В", "", "ВВГнг(А)-LS", "3х2,5", "12,5"],
        ["кж.docx", 1, 3, "КЛ-6кВ", "КЛ-3", "КЛ-3", "А", "Г", "", "ВВГнг(А)-LS", "5х1,5", 7],
        ["кж.docx", 1, 4, "КЛ-0,4кВ", "КЛ-4", "КЛ-4", "А", "Д", "", "КПСЭСнг(А)-FRHF", "1x2x0,5", 3],
        ["кж.docx", 1, 5, "КЛ-0,4кВ", "КЛ-5", "КЛ-5", "А", "Е", "", "", "", 100],
    ]
    groups = kzh.pivot_groups(rows, columns)
    # порядок — как в документе, без сортировки по имени
    assert [group["Имя"] for group in groups] == ["КЛ-6кВ", "КЛ-0,4кВ"]
    assert groups[0]["Вид"] == kzh.PIVOT_SECTION_KIND
    six = groups[0]
    types = {child["Имя"]: child for child in six["Дети"]}
    assert list(types) == ["ВВГнг(А)-LS"] and types["ВВГнг(А)-LS"]["Вид"] == kzh.PIVOT_MARK_KIND
    # пункты сводной — марка и жильность: длина, число строк и номер пункта (у КЖ его нет)
    assert types["ВВГнг(А)-LS"]["Строки"] == [("3х2,5", [22.5, 2.0], ""),
                                             ("5х1,5", [7.0, 1.0], "")]
    assert types["ВВГнг(А)-LS"]["Итог"] == [29.5, 3.0] == six["Итог"]
    assert groups[1]["Итог"] == [3.0, 1.0]
    # строка без марки в сводную не идёт (100 м без марки на «КЛ-5»)
    assert sum(group["Итог"][1] for group in groups) == 4
    # разделов нет — марка становится верхним уровнем
    flat = kzh.pivot_groups([["кж.docx", 1, 1, "", "КЛ-1", "КЛ-1", "А", "Б", "",
                              "ВВГнг(А)-LS", "3х2,5", 10]], columns)
    assert [group["Имя"] for group in flat] == ["ВВГнг(А)-LS"]
    assert flat[0]["Вид"] == kzh.PIVOT_MARK_KIND
    assert flat[0]["Итог"] == [10.0, 1.0]


def test_kit_book_has_canonical_sheet(cable, tmp_path):
    """Книга КЖ: 4 листа, шапка `KZH_ORDER`, таблица `ДанныеОтчета`, длины числом."""
    db, file_id = cable
    groups = _run(db, lambda connection, ids: kit_rows.collect_groups(connection, ids)[0],
                  [file_id])
    books = kit_report.build_kit_reports(groups, out_dir=str(tmp_path / "kits"),
                                         db_path=db, now=dt.datetime(2026, 5, 20, 12, 0, 0))
    assert len(books) == 1 and books[0]["doc_type"] == "КЖ"
    book = books[0]
    assert book["path"].endswith("КЖ_20260520_120000.xlsx")
    assert book["rows"] == 1
    assert book["algorithm_version"] == versions.algorithm_version("КЖ")
    assert book["template_version"] == versions.PYTHON_BOOK
    assert book["errors"] == 0
    assert book["pivot_rows"] == 4  # марка, жильность, итог по типу и общий итог

    workbook = openpyxl.load_workbook(book["path"])
    try:
        assert workbook.sheetnames == ["Метаданные", "Данные", "Сводная", "Ошибки"]
        sheet = workbook["Данные"]
        assert [cell.value for cell in sheet[1]] == list(kzh.COLUMNS)
        assert sheet.cell(row=2, column=1).value == "kzh.doc"
        assert sheet.cell(row=2, column=3).value == 1
        length = sheet.cell(row=2, column=len(kzh.COLUMNS))
        assert length.value == 335
        assert length.number_format == "#,##0"
        assert "ДанныеОтчета" in sheet.tables
        assert sheet.tables["ДанныеОтчета"].ref == "A1:L2"
        pivot_sheet = workbook["Сводная"]
        assert [cell.value for cell in pivot_sheet[1]] == list(kzh.PIVOT_HEADERS)
        # разделов нет: марка — верхний уровень, жильность — пункт под ней
        assert pivot_sheet["A2"].value == "ОККМнг(А)-HF-2х4Е3-(2,7)"
        assert pivot_sheet["A3"].value == kzh.EMPTY_SECTION  # жильность не заполнена
        assert (pivot_sheet["B3"].value, pivot_sheet["C3"].value) == (335, 1)
        assert pivot_sheet.row_dimensions[3].outline_level == 1
        assert pivot_sheet["A4"].value == "Итог по типу ОККМнг(А)-HF-2х4Е3-(2,7)"
        assert pivot_sheet["B4"].value == 335
        assert pivot_sheet["A5"].value == pivot.TOTAL_LABEL == "Общий итог"
        assert (pivot_sheet["B5"].value, pivot_sheet["C5"].value) == (335, 1)
        assert pivot_sheet["B3"].number_format == "#,##0"      # длина числом
        assert pivot_sheet["C3"].number_format == "#,##0"      # строки целым
        assert pivot_sheet["A1"].fill.start_color.rgb.endswith("1F4E78")  # шапка как у сводных
        errors = workbook["Ошибки"]
        assert errors.cell(row=2, column=2).value == "Замечаний нет"
    finally:
        workbook.close()


def test_pivot_journal_level_when_kit_has_several_journals():
    """Несколько журналов в комплекте — журнал верхний уровень, подпись из штампа."""
    columns = list(kzh.COLUMNS)
    rows = [
        ["маг.doc", 1, 1, "", "5009", "5009", "А", "Б", "", "FOC", "8", 10],
        ["аб.doc", 1, 1, "", "5011", "5011", "А", "В", "", "LC1", "4x2", 5],
        ["аб.doc", 1, 2, "", "5012", "5012", "А", "Г", "", "LC1", "4x2", 7],
    ]
    titles = {"маг.doc": "Кабельный журнал магистральный",
              "аб.doc": "Кабельный журнал абонентский"}
    groups = kzh.pivot_groups(rows, columns, titles=titles)
    assert [(group["Имя"], group["Вид"]) for group in groups] == [
        ("Кабельный журнал магистральный", kzh.PIVOT_JOURNAL_KIND),
        ("Кабельный журнал абонентский", kzh.PIVOT_JOURNAL_KIND)]
    assert [child["Имя"] for child in groups[1]["Дети"]] == ["LC1"]
    assert groups[1]["Итог"] == [12.0, 2.0]
    # без наименования в штампе — имя файла; одинаковые наименования не сливаются
    same = kzh.pivot_groups(rows, columns, titles={"маг.doc": "КЖ", "аб.doc": "КЖ"})
    assert [group["Имя"] for group in same] == ["маг.doc", "аб.doc"]
    assert [group["Имя"] for group in kzh.pivot_groups(rows, columns)] == ["маг.doc", "аб.doc"]
    # один журнал — уровня журнала нет
    single = kzh.pivot_groups(rows[1:], columns, titles=titles)
    assert [(group["Имя"], group["Вид"]) for group in single] == [("LC1", kzh.PIVOT_MARK_KIND)]


def test_pivot_kit_level_keeps_stages_apart():
    """Объединённая книга: комплекты (этапы) — отдельные ветки, внутри — журналы."""
    rows = [
        {"Комплект": "Р-1", "Документ": "маг1.doc", kzh.MARK_COLUMN: "FOC", kzh.LENGTH_COLUMN: 10},
        {"Комплект": "Р-1", "Документ": "аб1.doc", kzh.MARK_COLUMN: "LC1", kzh.LENGTH_COLUMN: 5},
        {"Комплект": "Р-2", "Документ": "маг2.doc", kzh.MARK_COLUMN: "FOC", kzh.LENGTH_COLUMN: 80},
    ]
    groups = kzh.pivot_groups(rows, titles={"маг1.doc": "Магистральный",
                                            "аб1.doc": "Абонентский",
                                            "маг2.doc": "Магистральный"})
    assert [(group["Имя"], group["Вид"]) for group in groups] == [
        ("Р-1", kzh.PIVOT_KIT_KIND), ("Р-2", kzh.PIVOT_KIT_KIND)]
    assert [child["Имя"] for child in groups[0]["Дети"]] == ["Магистральный", "Абонентский"]
    # во втором комплекте журнал один — сразу тип кабеля
    assert [(child["Имя"], child["Вид"]) for child in groups[1]["Дети"]] == [
        ("FOC", kzh.PIVOT_MARK_KIND)]
    assert groups[1]["Итог"] == [80.0, 1.0]


def test_kit_book_two_journals_pivot_and_stamp_metadata(tmp_path):
    """Книга КЖ с двумя журналами: уровень журнала в `Сводной`, штамп в `Метаданных`."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        first = _add_cable(connection, name="16. маг.doc", rows=[_cable_row(1, "5009")],
                           title="СКС Кабельный журнал магистральный")
        second = _add_cable(connection, name="17. аб.doc", rows=[_cable_row(1, "5011")],
                            title="СКС Кабельный журнал абонентский")
    finally:
        connection.close()
    groups = _run(db, lambda connection, ids: kit_rows.collect_groups(connection, ids)[0],
                  [first, second])
    books = kit_report.build_kit_reports(groups, out_dir=str(tmp_path / "kits"),
                                         db_path=db, now=dt.datetime(2026, 5, 20, 12, 0, 0))
    book = next(item for item in books if item["doc_type"] == "КЖ")
    # одна версия в двух журналах: предупреждение с типом документа
    assert [(item["doc_type"], len(item["files"])) for item in book["ambiguous_versions"]] == [
        ("КЖ", 2)]
    workbook = openpyxl.load_workbook(book["path"])
    try:
        pivot_sheet = workbook["Сводная"]
        assert pivot_sheet["A2"].value == "СКС Кабельный журнал магистральный"
        labels = [row[0] for row in pivot_sheet.iter_rows(min_row=2, values_only=True)]
        assert "Итог по журналу СКС Кабельный журнал абонентский" in labels
        meta = list(workbook["Метаданные"].iter_rows(values_only=True))
        header = list(meta[0])
        assert header[:5] == list(kit_report.META_HEADER)
        assert header[5:] == list(kit_rows.STAMP_HEADER)
        row = dict(zip(header, meta[1]))
        assert row["Наименование документа"] == "СКС Кабельный журнал магистральный"
        assert (row["Тип документа"], row["Стадия"], row["Лист"]) == ("КЖ", "Р", "16.1")
        assert row["Изм."] == "0" and row["Статус штампа"] == "OK"
    finally:
        workbook.close()


def test_kit_book_links_kzh_with_so(tmp_path):
    """Комплект КЖ + СО: отдельная книга `КЖ+СО`, записи `links` и замена их при пересборке."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        kzh_id = _add_cable(connection, rows=[{
            "row_index": 1, "cells": ["1"], "is_empty": False,
            "canonical": {"ОбозначениеКабеляПро": "КЛ-1", "Трасса|Начало": "Щит",
                          "Трасса|Конец": "Прибор",
                          "КабельПровод|ПоПроекту|Марка": "ВВГнг(А)-LS",
                          "КабельПровод|ПоПроекту|КолЧислоИСечЖил": "3х2,5",
                          "КабельПровод|ПоПроекту|ДлинаМ": "10"},
        }])
        so_id = _add_so(connection)
    finally:
        connection.close()

    ctl = Controller(db)
    result = ctl.build_reports([kzh_id, so_id])
    assert result["status"] == "ok"
    by_type = {item["doc_type"]: item for item in result["books"]}
    assert sorted(by_type) == ["КЖ", "КЖ+СО", "СО"]
    # В книге КЖ листа связи больше нет: связь — отдельная книга.
    workbook = openpyxl.load_workbook(by_type["КЖ"]["path"])
    try:
        assert workbook.sheetnames == ["Метаданные", "Данные", "Сводная", "Ошибки"]
    finally:
        workbook.close()

    link = by_type["КЖ+СО"]
    assert os.path.basename(link["path"]).startswith("КЖ+СО_")
    assert link["links"]["summary"] == {"records": 1, "statuses": {"объёмы совпали": 1}}
    workbook = openpyxl.load_workbook(link["path"])
    try:
        assert workbook.sheetnames == [
            "Метаданные", "Данные", "Итоговая", "Сводная",
            "Пересечение", "Только_в_СО", "Только_в_КЖ", "Ошибки"]
        # `Данные` — плоская связь «строка журнала — строка спецификации».
        sheet = workbook["Данные"]
        header = [cell.value for cell in sheet[1]]
        assert header[:5] == ["Документ", "Таблица", "Строка", "Раздел", "ОбозначениеКабеляПро"]
        assert header[-3:] == ["Статус", "Режим", "КлючСО"]
        row = dict(zip(header, [cell.value for cell in sheet[2]]))
        assert (row["Статус"], row["Режим"]) == ("объёмы совпали", "ключ")
        assert row["КабельПровод|ПоПроекту|Марка"] == "ВВГнг(А)-LS"
        assert row["КабельПровод|ПоПроекту|ДлинаМ"] == 10
        assert (row["СО_NПП"], row["СО_ЕдИзм"], float(row["СО_КолВо"])) == ("1", "м", 10)
        # Пары с суммами по марке и сечению — лист `Итоговая`.
        summary_sheet = workbook["Итоговая"]
        assert [cell.value for cell in summary_sheet[1]] == list(cable_link.LINK_COLUMNS)
        summary_row = [cell.value for cell in summary_sheet[2]]
        assert (summary_row[0], summary_row[2], summary_row[4], summary_row[5]) == \
            ("объёмы совпали", "ВВГнг(А)-LS", 10, 10)
        # Отладочные листы: пара одна, поэтому в `Пересечении` строка, в «только» — нет.
        assert workbook["Пересечение"].max_row == 2
        assert workbook["Только_в_СО"].max_row == 1 and workbook["Только_в_КЖ"].max_row == 1
        pivot_sheet = workbook["Сводная"]
        assert [cell.value for cell in pivot_sheet[1]] == list(cable_link.PIVOT_HEADERS)
        assert pivot_sheet["A2"].value == "ВВГнг(А)-LS"
        assert (pivot_sheet["A3"].value, pivot_sheet["B3"].value, pivot_sheet["C3"].value) == \
            ("3x2.5", 10, 10)
        assert (pivot_sheet["D3"].value, pivot_sheet["E3"].value) == (0, 1)
        # общий стиль сводных: итог по марке и «Общий итог»
        assert pivot_sheet["A4"].value == "Итог по марке ВВГнг(А)-LS"
        assert pivot_sheet["A5"].value == pivot.TOTAL_LABEL
        # все пары совпали — замечаний нет
        assert workbook["Ошибки"].cell(row=2, column=2).value == "Замечаний нет"
    finally:
        workbook.close()

    connection = database.init_db(db)
    try:
        links = documents_store.list_links(connection, link_type=cable_link.LINK_TYPE)
    finally:
        connection.close()
    assert [(item["source_doc_id"], item["target_doc_id"]) for item in links] == [(kzh_id, so_id)]
    assert links[0]["key_data"]["statuses"] == {"объёмы совпали": 1}

    # Пересборка считает связь заново: дублей в `links` не появляется.
    assert ctl.build_reports([kzh_id, so_id], force=True)["status"] == "ok"
    connection = database.init_db(db)
    try:
        assert len(documents_store.list_links(connection, link_type=cable_link.LINK_TYPE)) == 1
    finally:
        connection.close()


def test_cable_link_errors_sheet_lists_mismatches(tmp_path):
    """`Ошибки` книги `КЖ+СО`: строки со статусом, отличным от «объёмы совпали»."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        kzh_id = _add_cable(connection, rows=[{
            "row_index": 1, "cells": ["1"], "is_empty": False,
            "canonical": {"ОбозначениеКабеляПро": "КЛ-1", "Трасса|Начало": "Щит",
                          "Трасса|Конец": "Прибор",
                          "КабельПровод|ПоПроекту|Марка": "ВВГнг(А)-LS",
                          "КабельПровод|ПоПроекту|КолЧислоИСечЖил": "3х2,5",
                          "КабельПровод|ПоПроекту|ДлинаМ": "12"},
        }])
        so_id = _add_so(connection)
    finally:
        connection.close()

    group = _run(db, lambda conn, ids: kit_rows.collect_groups(conn, ids)[0], [kzh_id, so_id])
    result = kit_report.build_kit_reports(group, out_dir=str(tmp_path / "kits"), db_path=db,
                                          now=dt.datetime(2026, 5, 20, 12, 0, 0))
    link = next(item for item in result if item["doc_type"] == "КЖ+СО")
    assert link["errors"] == 1
    workbook = openpyxl.load_workbook(link["path"])
    try:
        sheet = workbook["Ошибки"]
        assert [cell.value for cell in sheet[1]] == list(kit_report.CABLE_LINK_ERRORS_HEADER)
        assert sheet.cell(row=2, column=1).value == "ВВГнг(А)-LS 3x2.5"  # сечение нормализовано
        assert sheet.cell(row=2, column=2).value == "в КЖ больше: 12 м в КЖ, 10 м в СО"
    finally:
        workbook.close()


def test_old_kzh_book_rebuilds_by_version(tmp_path):
    """Книга КЖ прежней версии алгоритма не считается готовой и пересобирается без force."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        file_id = _add_cable(connection)
    finally:
        connection.close()

    ctl = Controller(db)
    assert ctl.build_reports([file_id])["status"] == "ok"
    connection = database.init_db(db)
    try:
        report = documents_store.list_reports(connection, report_type="КЖ")[0]
        documents_store.update_report(connection, int(report["id"]), algorithm_version="1")
    finally:
        connection.close()

    again = ctl.build_reports([file_id])
    assert again.get("reused") is not True
    assert again["status"] == "ok" and again["books"]


def test_controller_builds_and_reuses_kzh_report(cable, tmp_path, monkeypatch):
    """«Сформировать отчеты» собирает книгу КЖ, регистрирует отчёт и статус."""
    db, file_id = cable
    monkeypatch.setattr(kit_report, "REPORTS_KITS_ROOT", str(tmp_path / "kits"))
    ctl = Controller(db)
    result = ctl.build_reports([file_id])
    assert result["status"] == "ok" and len(result["report_ids"]) == 1

    connection = database.init_db(db)
    try:
        reports = documents_store.list_reports(connection)
        assert [report["report_type"] for report in reports] == ["КЖ"]
        assert reports[0]["template_version"] == versions.PYTHON_BOOK
        assert reports[0]["algorithm_version"] == versions.algorithm_version("КЖ")
        assert {row["status"] for row in database.list_files(connection)} == {"PROCESSED"}
    finally:
        connection.close()

    again = ctl.build_reports([file_id])
    assert again.get("reused") is True and again["skipped_existing"] == 1


def _sub_trace_table() -> ParsedTable:
    """Таблица журнала ИСЦ: шапка с подколонками трассы и одна строка документа."""
    return ParsedTable(
        headers=list(SUB_TRACE_HEADER),
        rows=[["516/001", "SC4.16.1-7", "PP.4.16.1-7.1", "2",
               "SC2.16.26-7", "PP.2.16.26-7-MI2-1E1", "2", "UFTP4-C6-S23-IN-LSZH-GY",
               "UFTP4-C6-S23-IN-LSZH-GY", "4x2x0.5", "75"]],
        profile="cable_basic",
        hierarchical=True,
    )


def test_trace_sub_columns_are_joined():
    """Подколонки трассы склеиваются в одну ячейку — шапка книги остаётся стандартной."""
    payload, unresolved = documents_import.table_payload(
        _sub_trace_table(), 1, merge_roles=True)
    assert unresolved == []
    row = payload["rows"][0]["canonical"]
    assert row["Трасса|Начало"] == "SC4.16.1-7 / PP.4.16.1-7.1 / 2"
    assert row["Трасса|Конец"] == "SC2.16.26-7 / PP.2.16.26-7-MI2-1E1 / 2"
    # марка трассы — своя роль только для БД, марка кабеля не тронута
    assert row["Трасса|Конец|Марка"] == "UFTP4-C6-S23-IN-LSZH-GY"
    assert row["КабельПровод|ПоПроекту|Марка"] == "UFTP4-C6-S23-IN-LSZH-GY"


def test_trace_join_skips_empty_and_repeats():
    """Пустые подколонки и повторы («-» дважды, «ПортПлинт» дважды) не дублируются."""
    table = ParsedTable(
        headers=["Трасса|Начало|Помещение", "Трасса|Начало|ПортПлинт",
                 "Трасса|Конец|Помещение", "Трасса|Конец|ПортПлинт", "Трасса|Конец|ПортПлинт"],
        rows=[["Пом.0.16.25", "", "-", "-", "-"]],
        profile="cable_basic",
        hierarchical=True,
    )
    payload, _unresolved = documents_import.table_payload(table, 1, merge_roles=True)
    row = payload["rows"][0]["canonical"]
    assert row["Трасса|Начало"] == "Пом.0.16.25"
    assert row["Трасса|Конец"] == "-"


def test_trace_sub_columns_keep_last_without_merge():
    """Без склейки (ВОР, СО) поведение прежнее: побеждает последняя непустая колонка."""
    payload, _unresolved = documents_import.table_payload(_sub_trace_table(), 1)
    row = payload["rows"][0]["canonical"]
    assert row["Трасса|Начало"] == "2"
    assert row["Трасса|Конец"] == "2"
