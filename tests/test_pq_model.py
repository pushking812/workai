"""Python-модель таблиц PQ: шапка эталона, идентификация строк, роли, стенд сверки."""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

from core import database, documents_store
from core.pq_model import so_table, vor_table

ROOT = Path(__file__).resolve().parents[1]


def _load_harness():
    spec = importlib.util.spec_from_file_location("pq_vs_python", ROOT / "scripts" / "pq_vs_python.py")
    module = importlib.util.module_from_spec(spec)
    sys.modules["pq_vs_python"] = module
    spec.loader.exec_module(module)
    return module


KIT_PATH = r"C:\РД\ЕСТ-ПМ-80825-Р-1-АПС\ИЗМ1\ВОР.docx"


def _document(tmp_path):
    connection = database.init_db(str(tmp_path / "t.db"))
    file_id = database.add_file(
        connection, "a" * 64, KIT_PATH, "ВОР.docx",
        {"doc_code": "ЕСТ-ПМ-80825-Р-1-АПС.ВОР", "doc_type": "ВОР", "revision": "1",
         "revision_date_source": "stamp", "stamp_date": "2026-05-20"},
        status="SAVED",
    )
    csv_path = str(tmp_path / "31b3910abb811d07_table_1.csv")
    connection.execute("UPDATE files SET csv_path = ? WHERE id = ?", (csv_path, file_id))
    connection.commit()
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": ["№ п/п", "Наименование работ", "Ед. изм.", "Кол-во"],
        "canonical_headers": ["NПП", "НаименованиеРабот", "ЕдИзм", "КолВо"],
        "rows": [
            {"row_index": 1, "cells": ["", "Оборудование", "", ""],
             "canonical": {"НаименованиеРабот": "Оборудование"}},
            {"row_index": 2, "cells": ["1", "Работа", "шт.", "1"],
             "canonical": {"NПП": "1", "НаименованиеРабот": "Работа", "ЕдИзм": "шт.",
                           "КолВо": "1", "NЛСР": "7", "ФормулаРасчета": "2*3=6"}},
            {"row_index": 3, "cells": [], "canonical": {}, "is_empty": True},
            {"row_index": 4, "cells": ["2", "Работа 2", "шт.", "2"],
             "canonical": {"NПП": "2", "НаименованиеРабот": "Работа 2", "ЕдИзм": "шт.", "КолВо": "2"}},
            {"row_index": 5, "cells": ["3", "Кабель", "шт.", "2х8"],
             "canonical": {"NПП": "3", "НаименованиеРабот": "Кабель", "ЕдИзм": "шт.", "КолВо": "2х8"}},
        ],
    }])
    return connection, file_id


def test_vor_header_is_the_template_header():
    """Шапка — эталон `PQ/ВОР/шаблон ВОР.xlsx` → `ФайлBinary`, 18 колонок с порядком."""
    assert vor_table.COLUMNS == (
        "ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица", "Строка",
        "NПП", "NВЛСР", "НаименованиеРабот", "ЕдИзм", "КолВо", "ДопКолВО", "ЛистыРД", "NППРДСО",
        "ФормулаРасРасОбъРабИРасМат", "Раздел", "Проверка",
    )
    assert so_table.COLUMNS[0] == "ИдСтроки" and so_table.COLUMNS[-1] == "КлючСО"
    assert len(so_table.COLUMNS) == 21


def test_vor_identity_and_roles_from_db(tmp_path):
    """Идентификация, роли, раздел и нумерация строк как в PQ."""
    connection, file_id = _document(tmp_path)
    try:
        header, rows = vor_table.build(connection, [file_id])
    finally:
        connection.close()
    assert header == list(vor_table.COLUMNS)
    # заголовок раздела удалён, пустая строка не занимает номер: остались три строки данных
    assert len(rows) == 3
    first = dict(zip(header, rows[0]))
    assert first["ИдСтроки"] == "31b3910abb811d07_table_1.csv|2"
    assert first["ШифрПроекта"] == "ЕСТ-ПМ-80825-Р-1-АПС"
    assert first["НомИзмПроекта"] == 1
    assert first["ДатаИзм"] == 46162  # 2026-05-20 серийным номером Excel
    assert first["Таблица"] == 1 and first["Строка"] == 2
    assert first["NВЛСР"] == "7"  # каноническое NЛСР в книге называется NВЛСР
    assert first["ФормулаРасРасОбъРабИРасМат"] == "2*3=6"
    assert first["Раздел"] == "Оборудование"  # строка 1 — заголовок раздела
    assert first["Проверка"] == ""
    assert (first["КолВо"], first["ЕдИзм"], first["ДопКолВО"]) == (1, "шт.", "")
    second = dict(zip(header, rows[1]))
    assert (second["NПП"], second["Строка"]) == ("2", 3)  # пустая строка номер не занимает
    assert second["ИдСтроки"] == "31b3910abb811d07_table_1.csv|3"
    assert second["Раздел"] == "Оборудование"
    third = dict(zip(header, rows[2]))
    assert (third["NПП"], third["Строка"]) == ("3", 4)
    assert (third["КолВо"], third["ДопКолВО"]) == (16, "2 шт.")  # произведение «2х8»



def test_compare_reports_column_diffs_and_missing_rows():
    harness = _load_harness()
    header = ["ИмяФайла", "Таблица", "Строка", "КолВо"]
    rows = [["a.docx", 1, 2, "1"], ["a.docx", 1, 3, "2"]]
    same = harness.compare(header, rows, list(header), [list(r) for r in rows])
    assert same["header_mismatch"] is False and same["columns"] == {}
    assert same["missing_rows"] == 0 and same["extra_rows"] == 0

    broken = harness.compare(header, rows, list(header), [["a.docx", 1, 2, "5"]])
    assert broken["columns"]["КолВо"] and broken["missing_rows"] == 1
    assert harness.norm("1 234,5") == 1234.5


def test_compare_detects_header_order_mismatch():
    harness = _load_harness()
    result = harness.compare(["ИмяФайла", "Таблица", "Строка"], [], ["ИмяФайла", "Строка", "Таблица"], [])
    assert result["header_mismatch"] is True


def _mark_row(npp="", name="", columns=None):
    """Строка модели для разметки разделов: канонические роли и «прочие» колонки."""
    headers = ["НаименованиеРабот", "NПП", "ЕдИзм", "КолВо"]
    cells = [name, npp, *(columns or [])]
    canonical = {key: value for key, value in (("NПП", npp), ("НаименованиеРабот", name)) if value}
    for index, header in enumerate(headers[2:], start=2):
        if index < len(cells) and cells[index]:
            canonical[header] = cells[index]
    return {"ИмяФайла": "a.docx", "Таблица": 1, "_canonical": canonical,
            "_cells": cells, "_headers": headers}


def test_mark_sections_paths_and_checks():
    """Путь разделов, замена уровней, заголовок ЗАГЛАВНЫМИ и пометки `Проверка`."""
    rows = [
        _mark_row(name="МОНТАЖНЫЕ РАБОТЫ"),
        _mark_row(name="Оборудование"),
        _mark_row("1", "Работа", ["шт.", "1"]),
        _mark_row(name="Кабельная продукция"),
        _mark_row("2", "Кабель", ["м", "5"]),
        _mark_row("3", "Пункт с составом"),
        _mark_row("3.1", "Состав", ["шт.", "1"]),
        _mark_row("4а", "Плохой номер", ["шт.", "1"]),
        _mark_row("5", "Пункт без состава"),
    ]
    marks = vor_table.mark_sections(rows)
    assert [mark["Удалить"] for mark in marks] == [
        True, True, False, True, False, False, False, False, False]
    assert marks[2]["Раздел"] == "МОНТАЖНЫЕ РАБОТЫ | Оборудование"
    assert marks[4]["Раздел"] == "МОНТАЖНЫЕ РАБОТЫ | Кабельная продукция"
    assert marks[5]["Проверка"] == ""  # у пункта есть подчинённый 3.1
    assert marks[7]["Проверка"] == "NПП не номер: 4а"
    assert marks[8]["Проверка"] == vor_table.MARK_WITHOUT_SUBORDINATES
    assert [mark["Раздел"] for mark in marks if mark["Удалить"]] == ["", "", ""]


def test_stretched_section_header_is_recognised():
    """Заголовок из объединённой ячейки растянут по всем колонкам — всё равно заголовок."""
    row = {
        "ИмяФайла": "a.docx", "Таблица": 1,
        "_canonical": {"НаименованиеРабот": "Раздел"},
        "_cells": ["Раздел", "", "Раздел", "Раздел"],
        "_headers": ["НаименованиеРабот", "NПП", "ЕдИзм", "КолВо"],
    }
    assert vor_table.mark_sections([row])[0]["Удалить"] is True



def test_quantity_parsing_follows_vor_baza():
    """Разбор `КолВо`: несколько значений, произведение, разряды и нечисло."""
    cases = [
        ("1", "шт.", 1, "шт.", ""),
        ("0,0035", "м3", 0.0035, "м3", ""),
        ("1 775", "шт.", 1775, "шт.", ""),  # разряды не делятся
        ("2х8", "шт.", 16, "шт.", "2 шт."),  # произведение x
        ("17,6 6,1 11,5", "м3 м3 м3", 17.6, "м3", "6,1 м3 | 11,5 м3"),  # первое = сумма
        ("166/8,3", "м2/ м3", 166, "м2", "8,3 м3"),  # через слэш — пометка
        ("не число", "шт.", None, "шт.", ""),
    ]
    for value, unit, number, единица, extra in cases:
        parsed = vor_table.quantity(value, unit)
        assert parsed["КолВо"] == number, value
        assert parsed["ЕдИзм"] == единица, value
        assert parsed["ДопКолВО"] == extra, value


def test_quantity_marks_only_when_not_summed():
    """Пометка «взято первое» ставится, если первое значение не равно сумме остальных."""
    assert vor_table.quantity("17,6 6,1 11,5", "м3 м3 м3")["Пометка"] == ""
    assert vor_table.quantity("10 4 4", "м3 м3 м3")["Пометка"] == (
        vor_table.MARK_QUANTITY_SPLIT.format(value="10 4 4"))
    assert vor_table.quantity("166/8,3", "м2/ м3")["Пометка"] == (
        vor_table.MARK_QUANTITY_SPLIT.format(value="166/8,3"))


def test_checks_include_quantity_marks():
    """Пометки по `КолВо` попадают в `Проверка` после пометок по номеру."""
    rows = [
        _mark_row("1", "Работа", ["м2/ м3", "166/8,3"]),
        _mark_row("2", "Работа 2", ["шт.", "2х8"]),
        _mark_row("3", "Работа 3", ["шт.", "не число"]),
    ]
    marks = vor_table.mark_sections(rows)
    assert marks[0]["Проверка"] == vor_table.MARK_QUANTITY_SPLIT.format(value="166/8,3")
    assert marks[1]["Проверка"] == ""
    assert marks[2]["Проверка"] == "КолВо не число: не число"



def test_numbering_row_is_dropped_like_pq(tmp_path):
    """Строка нумерации граф (`1;3;4;5`) не считается данными и не занимает номер."""
    connection = database.init_db(str(tmp_path / "n.db"))
    file_id = database.add_file(
        connection, "b" * 64, KIT_PATH, "ВОР.docx",
        {"doc_code": "X.ВОР", "doc_type": "ВОР", "revision": "1",
         "revision_date_source": "stamp", "stamp_date": "2026-05-20"},
        status="SAVED",
    )
    connection.execute("UPDATE files SET csv_path = ? WHERE id = ?",
                       (str(tmp_path / "b_table_1.csv"), file_id))
    connection.commit()
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": ["№ п/п", "Наименование работ", "Ед. изм.", "Кол-во"],
        "canonical_headers": ["NПП", "НаименованиеРабот", "ЕдИзм", "КолВо"],
        "rows": [
            {"row_index": 1, "cells": ["1", "3", "4", "5"], "canonical": {"NПП": "1", "ЕдИзм": "3"}},
            {"row_index": 2, "cells": ["", "Оборудование", "", ""],
             "canonical": {"НаименованиеРабот": "Оборудование"}},
            {"row_index": 3, "cells": ["4", "Работа", "шт.", "1"],
             "canonical": {"NПП": "4", "НаименованиеРабот": "Работа", "ЕдИзм": "шт.", "КолВо": "1"}},
        ],
    }])
    try:
        header, rows = vor_table.build(connection, [file_id])
    finally:
        connection.close()
    assert len(rows) == 1  # нумерация граф и заголовок раздела в данные не идут
    first = dict(zip(header, rows[0]))
    assert first["NПП"] == "4"
    assert (first["Строка"], first["ИдСтроки"]) == (2, "b_table_1.csv|2")
    assert first["Раздел"] == "Оборудование"

