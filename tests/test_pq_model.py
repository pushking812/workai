"""Python-модель таблиц PQ: шапка эталона, идентификация строк, роли, стенд сверки."""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

from core import database, documents_store
from core.pq_model import references, so_table, vor_table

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


def test_vor_number_has_no_trailing_dots():
    """`NПП` без завершающих точек и пробелов — шаг `НомераНормализованы` (`ВОР_База.pq:111`)."""
    assert vor_table.trim_number(" 3.2. ") == "3.2"
    assert vor_table.trim_number("12.") == "12"
    assert vor_table.trim_number(None) == ""
    assert vor_table.trim_number("...") == ""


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
    assert first["ИдСтроки"] == f"{file_id}_table_1|2"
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
    assert second["ИдСтроки"] == f"{file_id}_table_1|3"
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


def test_compare_counts_duplicate_rows():
    """Набор строк сравнивается с кратностью: повтор ключа — недостающая или лишняя строка."""
    harness = _load_harness()
    header = ["ИмяФайла", "Таблица", "Строка", "Тип"]
    pq = [["a.docx", 1, 2, "дубль"], ["a.docx", 1, 2, "дубль"]]
    result = harness.compare(header, pq, list(header), [["a.docx", 1, 2, "дубль"]])
    assert (result["missing_rows"], result["extra_rows"]) == (1, 0)
    # значения по колонкам сравниваются только на уникальных ключах
    assert result["columns"] == {}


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
    assert (first["Строка"], first["ИдСтроки"]) == (2, f"{file_id}_table_1|2")
    assert first["Раздел"] == "Оборудование"


def test_vor_takes_positions_from_short_spec_reference(tmp_path):
    """Ссылка `…-АПТ.С поз.14.` даёт `NППРДСО = 14`, лист чертежа остаётся в `ЛистыРД`."""
    connection = database.init_db(str(tmp_path / "s.db"))
    file_id = database.add_file(
        connection, "c" * 64, KIT_PATH, "ВОР.docx",
        {"doc_code": "X.ВОР", "doc_type": "ВОР", "revision": "1",
         "revision_date_source": "stamp", "stamp_date": "2026-05-20"},
        status="SAVED",
    )
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": ["№ п/п", "Наименование работ", "Ед. изм.", "Кол-во", "Ссылка на чертежи, спецификации"],
        "canonical_headers": ["NПП", "НаименованиеРабот", "ЕдИзм", "КолВо", "СсылкаНаЧерСпе"],
        "rows": [
            {"row_index": 1, "cells": ["1", "Работа", "шт.", "1",
                                       "ЕСТ-ПМ-80825-Р-1-АПС Л. 9 ЕСТ-ПМ-80825-Р-1-АПС.С поз.14."],
             "canonical": {"NПП": "1", "НаименованиеРабот": "Работа", "ЕдИзм": "шт.", "КолВо": "1",
                           "СсылкаНаЧерСпе": "ЕСТ-ПМ-80825-Р-1-АПС Л. 9 ЕСТ-ПМ-80825-Р-1-АПС.С поз.14."}},
        ],
    }])
    try:
        header, rows = vor_table.build(connection, [file_id])
    finally:
        connection.close()
    first = dict(zip(header, rows[0]))
    assert first["NППРДСО"] == "14"
    assert first["ЛистыРД"] == "9"




def test_project_prefix_is_the_book_parameter():
    """`Prefix` книги ВОР — часть шифра до номера проекта (лист `Prefix` шаблона)."""
    assert references.project_prefix("ЕСТ-ПМ-80825-Р-1-КСОБ") == "ЕСТ-ПМ-80825-"
    assert references.project_prefix("ЕСТ-ПМ-80825-1-АПС") == "ЕСТ-ПМ-80825-"
    assert references.project_prefix("ВОР") == ""


def test_references_split_into_drawings_and_specs():
    """`fnSplitReferences`: кусок с `.СО` — спецификация, остальное — чертёж."""
    prefix = "ЕСТ-ПМ-80825-"
    text = ("ЕСТ-ПМ-80825-Р-1-КСОБ.СО Поз.38; "
            "ЕСТ-ПМ-80825-Р-1-КСОБ Лист 6 - 8; ЕСТ-ПМ-80825-Р-1-КСОБ.КЖ")
    split = references.split_references(text, prefix)
    assert split["Спецификации"] == "ЕСТ-ПМ-80825-Р-1-КСОБ.СО Поз.38;"
    assert split["Чертежи"] == ("ЕСТ-ПМ-80825-Р-1-КСОБ Лист 6 - 8;\n"
                                "ЕСТ-ПМ-80825-Р-1-КСОБ.КЖ")
    mixed = references.split_references("ЕСТ-ПМ-80825-Р-1-КСОБ. Л. 5 .СО поз. 3", prefix)
    assert mixed["Чертежи"] == "ЕСТ-ПМ-80825-Р-1-КСОБ. Л. 5"
    assert mixed["Спецификации"] == "ЕСТ-ПМ-80825-Р-1-КСОБ.СО поз. 3"


def test_short_spec_marker_is_a_specification():
    """Короткая запись `.С` (шифр спецификации `…-АПТ.С`) — тоже спецификация (АПТ Изм1)."""
    prefix = "ЕСТ-ПМ-80825-"
    short = references.split_references(
        "ЕСТ-ПМ-80825-Р-1-АПТ Л. 9 ЕСТ-ПМ-80825-Р-1-АПТ.С поз.14.", prefix)
    assert short["Чертежи"] == "ЕСТ-ПМ-80825-Р-1-АПТ Л. 9"
    assert short["Спецификации"] == "ЕСТ-ПМ-80825-Р-1-АПТ.С поз.14."
    # `.СХ`, `.СП` и прочие шифры чертежей спецификацией не становятся
    assert references.split_references("ЕСТ-ПМ-80825-Р-1-АПТ.СХ", prefix)["Спецификации"] is None
    assert references.spec_position("ЕСТ-ПМ-80825-Р-1-АПТ.С поз.14.") == (
        len("ЕСТ-ПМ-80825-Р-1-АПТ"), 2)
    assert references.spec_position("ЕСТ-ПМ-80825-Р-1-АПТ.СО поз.14.")[1] == 3
    assert references.spec_position("ЕСТ-ПМ-80825-Р-1-АПТ.СХ") == (-1, 0)


def test_chertezhi_expand_ranges_and_keep_broken_ones():
    """`fnParseChertezhi`: листы после первого числа, `6-8` разворачивается, `2-8.` — нет."""
    assert references.parse_chertezhi("ЕСТ-ПМ-80825-Р-1-КСОБ Лист 6 - 8")["ЛистыРД"] == "6,7,8"
    assert references.parse_chertezhi("ЕСТ-ПМ-80825-Р-1-КСОБ Лист 17, 18, 19")["ЛистыРД"] == "17,18,19"
    assert references.parse_chertezhi("ЕСТ-ПМ-80825-Р-1-КСОБ.КЖ")["ЛистыРД"] == ""
    assert references.parse_chertezhi("ЕСТ-ПМ-80825-1-АПС, (л. 2 – 11).")["ЛистыРД"] == "211,."
    assert references.parse_chertezhi("ЕСТ-ПМ-80825-Р-1-АСПЗ листы 2-8.")["ЛистыРД"] == "2-8."
    assert references.parse_chertezhi(None)["ЛистыРД"] == ""


def test_spec_expands_ranges_and_marks_broken_levels():
    """`fnParseSpec`: позиции после `.СО`, диапазоны расширяются, разные уровни — `ОШИБКА_УРОВНЕЙ`."""
    assert references.parse_spec("ЕСТ-ПМ-80825-Р-1-АСПЗ.СО – поз.1.8")["NППРДСО"] == "1.8"
    assert references.parse_spec("ЕСТ-ПМ-80825-Р-1-КСОБ.СО Поз.20,21")["NППРДСО"] == "20,21"
    assert references.parse_spec("ЕСТ-ПМ-80825-Р-1-СО.СО поз. 11.4-11.6")["NППРДСО"] == "11.4,11.5,11.6"
    assert references.parse_spec("ЕСТ-ПМ-80825-Р-1-СО.СО поз. 2.1-3.4")["NППРДСО"] == "ОШИБКА_УРОВНЕЙ(2.1-3.4)"
    assert references.parse_spec("ЕСТ-ПМ-80825-Р-1-АПТ.С поз.14.")["NППРДСО"] == "14"
    assert references.parse_spec("ЕСТ-ПМ-80825-Р-1-АПТ.С поз. 11.4-11.6")["NППРДСО"] == "11.4,11.5,11.6"
    # `.С.` (точка после короткого шифра) — тот же шифр и та же позиция
    short = references.parse_spec("ЕСТ-ПМ-80825-Р-1-АПТ.С. поз.14.")
    assert short == {"ШифрРДСО": "ЕСТ-ПМ-80825-Р-1-АПТ", "NППРДСО": "14"}
    assert references.parse_spec(None)["NППРДСО"] == ""


def test_spec_numbers_from_work_name():
    """`fnSpecFromName`: «см. спец. Поз. 73», «поз. 12.14, 12.15» в наименовании работ."""
    assert references.spec_from_name("см. спец. Поз. 73") == "73"
    assert references.spec_from_name("Установка (ЕСТ-ПМ-80825-Р-1-СО (поз. 11.4-11.6))") == "11.4,11.5,11.6"
    assert references.spec_from_name("поз. 12.14, 12.15") == "12.14,12.15"
    assert references.spec_from_name("Монтаж кабеля") == ""
    assert references.merge_numbers("38,20,21", "38,2.1.2") == "38,20,21,2.1.2"


def test_vor_sheets_and_spec_numbers_from_references(tmp_path):
    """`ЛистыРД`/`NППРДСО` строки ВОР: ссылки и позиции из наименования, как в `ФайлBinary`."""
    connection = database.init_db(str(tmp_path / "r.db"))
    path = r"C:\РД\ЕСТ-ПМ-80825-Р-1-КСОБ\ИЗМ1\ВОР.docx"
    file_id = database.add_file(
        connection, "c" * 64, path, "ВОР.docx",
        {"doc_code": "ЕСТ-ПМ-80825-Р-1-КСОБ.ВОР", "doc_type": "ВОР", "revision": "1",
         "revision_date_source": "stamp", "stamp_date": "2026-05-20"},
        status="SAVED",
    )
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": ["№ п/п", "Наименование работ", "Ед. изм.", "Кол-во"],
        "canonical_headers": ["NПП", "НаименованиеРабот", "ЕдИзм", "КолВо"],
        "rows": [
            {"row_index": 1, "cells": ["1", "Прокладка кабеля", "м", "10"],
             "canonical": {"NПП": "1", "НаименованиеРабот": "Прокладка кабеля", "ЕдИзм": "м",
                           "КолВо": "10",
                           "СсылкаНаЧерСпе": ("ЕСТ-ПМ-80825-Р-1-КСОБ.СО Поз.38; "
                                              "ЕСТ-ПМ-80825-Р-1-КСОБ Лист 6 - 8; "
                                              "ЕСТ-ПМ-80825-Р-1-КСОБ.КЖ")}},
            {"row_index": 2, "cells": ["2", "Монтаж (поз. 2.1.2, поз. 2.2.2)", "шт.", "1"],
             "canonical": {"NПП": "2", "НаименованиеРабот": "Монтаж (поз. 2.1.2, поз. 2.2.2)",
                           "ЕдИзм": "шт.", "КолВо": "1"}},
            {"row_index": 3, "cells": ["3", "Оконцовка кабеля", "шт.", "4"],
             "canonical": {"NПП": "3", "НаименованиеРабот": "Оконцовка кабеля", "ЕдИзм": "шт.",
                           "КолВо": "4",
                           "СсылкаНаЧерСпе": ("ЕСТ-ПМ-80825-Р-1-КСОБ.СО Поз.20,21; "
                                              "ЕСТ-ПМ-80825-Р-1-КСОБ.КЖ")}},
        ],
    }])
    try:
        header, rows = vor_table.build(connection, [file_id])
    finally:
        connection.close()
    assert len(rows) == 3
    first, second, third = (dict(zip(header, row)) for row in rows)
    assert (first["ЛистыРД"], first["NППРДСО"]) == ("6,7,8", "38")
    assert (second["ЛистыРД"], second["NППРДСО"]) == ("", "2.1.2,2.2.2")
    assert (third["ЛистыРД"], third["NППРДСО"]) == ("", "20,21")


def test_vor_warning_column_only_when_needed(tmp_path):
    """`Предупреждение` — условная 19-я колонка: знаки вне `0123456789,.` в ссылках."""
    assert vor_table.warning({"ЛистыРД": "", "NППРДСО": ""}) == ""
    assert vor_table.warning({"ЛистыРД": "6,7,8", "NППРДСО": "20,21"}) == ""
    assert vor_table.warning({"ЛистыРД": "2-8.", "NППРДСО": "1.8"}) == "ЛистыРД: 2-8."

    connection = database.init_db(str(tmp_path / "w.db"))
    base = "ЕСТ-ПМ-80825-Р-1-КСОБ"

    def add(filename, letter, references):
        file_id = database.add_file(
            connection, letter * 64, r"C:\РД\ЕСТ-ПМ-80825-Р-1-КСОБ\ИЗМ1\ВОР.docx", filename,
            {"doc_code": base + ".ВОР", "doc_type": "ВОР", "revision": "1",
             "revision_date_source": "stamp", "stamp_date": "2026-05-20"},
            status="SAVED",
        )
        documents_store.save_document_tables(connection, file_id, [{
            "table_no": 1,
            "headers": ["№ п/п", "Наименование работ", "Ед. изм.", "Кол-во"],
            "canonical_headers": ["NПП", "НаименованиеРабот", "ЕдИзм", "КолВо"],
            "rows": [
                {"row_index": index,
                 "cells": [str(index), "Работа " + str(index), "шт.", "1"],
                 "canonical": {"NПП": str(index), "НаименованиеРабот": "Работа " + str(index),
                               "ЕдИзм": "шт.", "КолВо": "1", "СсылкаНаЧерСпе": reference}}
                for index, reference in enumerate(references, start=1)
            ],
        }])
        return file_id

    clean = add("ВОР.docx", "d", [None, None])
    broken = add("ВОР-2.docx", "e", [
        base + " Лист 2-8.",
        base + ".СО поз. 2.1-3.4",
        base + " Лист 2-8.; " + base + ".СО поз. 2.1-3.4",
    ])
    try:
        clean_header, _ = vor_table.build(connection, [clean])
        header, rows = vor_table.build(connection, [broken])
    finally:
        connection.close()
    assert clean_header == list(vor_table.COLUMNS)  # без сообщений столбца нет
    assert header == list(vor_table.COLUMNS) + [vor_table.WARNING]
    first, second, third = (dict(zip(header, row)) for row in rows)
    assert first["Предупреждение"] == "ЛистыРД: 2-8."
    assert second["Предупреждение"] == "NППРДСО: ОШИБКА_УРОВНЕЙ(2.1-3.4)"
    assert third["Предупреждение"] == "ЛистыРД: 2-8. | NППРДСО: ОШИБКА_УРОВНЕЙ(2.1-3.4)"

def _so_row(npp="", name="", **values):
    """Строка модели СО: канонические роли и «прочие» колонки для разметки разделов."""
    headers = ["NПП", "НаименованиеИТехХар", "ТипМаркаОбозначение", "ЕдИзм", "КолВо", "Примечание"]
    cells = [npp, name] + [values.get(role, "") for role in headers[2:]]
    canonical = {role: value for role, value in zip(headers, cells) if value}
    return {"ИмяФайла": "a.doc", "Таблица": 1, "_canonical": canonical,
            "_cells": cells, "_headers": headers}


def test_so_sections_and_sets():
    """`Раздел` — путь заголовков, `Комплект` — ближайший объемлющий комплект (`ФайлBinary.pq`)."""
    rows = [
        _so_row(name="Оборудование"),
        _so_row("1.1", "Прибор", ЕдИзм="шт.", КолВо="1"),
        _so_row("1.2", "ПО", ТипМаркаОбозначение="-", ЕдИзм="шт.", КолВо="1"),
        _so_row(name="Материалы"),
        _so_row("2.1", "Кабель", ЕдИзм="м", КолВо="5"),
    ]
    marks = so_table.mark_sections(rows)
    assert [mark["Удалить"] for mark in marks] == [True, False, False, True, False]
    # Номер «1» — по строкам 1.1, 1.2 под заголовком (АПС 1); у «Материалов» строка одна — номера нет.
    assert marks[1]["Раздел"] == "Оборудование" and marks[1]["РазделНПП"] == "1"
    assert marks[2]["Раздел"] == "Оборудование"
    assert marks[4]["Раздел"] == "Материалы"  # новый безномерный заголовок начинает путь заново
    assert marks[4]["РазделНПП"] == ""
    assert [mark["Комплект"] for mark in marks] == ["", "", "", "", ""]
    assert [mark["Проверка"] for mark in marks if not mark["Удалить"]] == ["", "", ""]


def test_so_header_glued_to_previous():
    """Соседний безномерный заголовок со строчной буквы склеивается с предыдущим."""
    rows = [
        _so_row(name="Оборудование,"),
        _so_row(name="поставляемое по проекту"),
        _so_row("1.1", "Прибор", ЕдИзм="шт.", КолВо="1"),
    ]
    marks = so_table.mark_sections(rows)
    assert [mark["Удалить"] for mark in marks] == [True, True, False]
    assert marks[2]["Раздел"] == "Оборудование, поставляемое по проекту"


def test_so_header_run_nests_sections():
    """Серия заголовков подряд вкладывается через « | » (вариант A, прав Python).

    ЭМ2: «Кабельные конструкции» → «Лотки» → «Металлические лотки…»; PQ сводит
    серию к последнему заголовку. Одиночный заголовок после данных начинает
    путь заново: по таблице не видно, подраздел это или новый раздел (АХС, ВС метро).
    """
    rows = [
        _so_row(name="Кабельные конструкции"),
        _so_row(name="Лотки"),
        _so_row(name="Металлические лотки"),
        _so_row("1", "Лоток", ЕдИзм="м", КолВо="10"),
        _so_row(name="Кабельная продукция"),
        _so_row("2", "Кабель", ЕдИзм="м", КолВо="5"),
    ]
    marks = so_table.mark_sections(rows)
    assert [mark["Удалить"] for mark in marks] == [True, True, True, False, True, False]
    assert marks[3]["Раздел"] == "Кабельные конструкции | Лотки | Металлические лотки"
    assert marks[3]["РазделНПП"] == ""
    assert marks[5]["Раздел"] == "Кабельная продукция"


def test_so_header_run_with_numbered_levels():
    """Номерной уровень серии: безномерный ниже него закрывается следующим номером того же уровня."""
    rows = [
        _so_row("1", "Автоматизация вентиляции"),
        _so_row(name="Центральное оборудование"),
        _so_row("1.1", "Контроллер", ЕдИзм="шт.", КолВо="1"),
        _so_row("2", "Автоматизация ТХС"),
        _so_row("2.1", "Контроллер", ЕдИзм="шт.", КолВо="1"),
    ]
    marks = so_table.mark_sections(rows)
    assert marks[2]["Раздел"] == "Автоматизация вентиляции | Центральное оборудование"
    assert marks[2]["РазделНПП"] == "1 | -"
    assert marks[4]["Раздел"] == "Автоматизация ТХС" and marks[4]["РазделНПП"] == "2"

    # Безномерная серия над номерным уровнем: номерной вкладывается во всю серию.
    rows = [
        _so_row(name="Демонтаж"),
        _so_row(name="Оборудование"),
        _so_row("1", "Шкафы"),
        _so_row("1.1", "Шкаф", ЕдИзм="шт.", КолВо="1"),
    ]
    marks = so_table.mark_sections(rows)
    assert marks[3]["Раздел"] == "Демонтаж | Оборудование | Шкафы"
    assert marks[3]["РазделНПП"] == "- | - | 1"


def test_so_section_numbers_aligned_with_levels():
    """`РазделНПП` — номер на каждый уровень `Раздел`, «-» у уровня без номера (ТХ1, АПС 2).

    Нет номеров ни у одного уровня — пусто. Прав Python: PQ пропускает
    безномерные уровни, и номер не понять, к какому уровню относится.
    """
    rows = [
        _so_row(name="Рабочее место РДС"),
        _so_row("1", "АРМ РДС"),
        _so_row("1.1", "Системный блок", ЕдИзм="шт.", КолВо="1"),
        _so_row("1.2", "Монитор", ЕдИзм="шт.", КолВо="2"),
        _so_row(name="Программное обеспечение:"),
        _so_row("1.7", "ОС", ЕдИзм="шт.", КолВо="1"),
    ]
    marks = so_table.mark_sections(rows)
    assert marks[2]["Раздел"] == "Рабочее место РДС | АРМ РДС"
    assert marks[2]["РазделНПП"] == "- | 1"
    # Безномерный после данных: путь заново (вариант A); первая строка под ним
    # не N.1, номера по строкам нет — столбец пуст, а не «-».
    assert marks[5]["Раздел"] == "Программное обеспечение:" and marks[5]["РазделНПП"] == ""


def test_so_section_number_from_rows():
    """Номер безномерного заголовка по строкам под ним: первая N.1 и не меньше двух N.k (АПС 1)."""
    rows = [
        _so_row(name="Оборудование"),
        _so_row("1.1", "Прибор", ЕдИзм="шт.", КолВо="1"),
        _so_row("1.2", "Извещатель", ЕдИзм="шт.", КолВо="3"),
        _so_row("2", "Материалы"),
        _so_row("2.1", "Кабель", ЕдИзм="м", КолВо="5"),
    ]
    marks = so_table.mark_sections(rows)
    assert marks[1]["Раздел"] == "Оборудование" and marks[1]["РазделНПП"] == "1"
    # Номерной «2» закрывает выведенный «1», как обычный номерной уровень.
    assert marks[4]["Раздел"] == "Материалы" and marks[4]["РазделНПП"] == "2"

    # Подраздел под номерным: номер продолжает родителя («1» → «1.1»).
    rows = [
        _so_row("1", "Автоматизация вентиляции"),
        _so_row(name="Центральное оборудование"),
        _so_row("1.1.1", "Контроллер", ЕдИзм="шт.", КолВо="1"),
        _so_row("1.1.2", "Модуль", ЕдИзм="шт.", КолВо="2"),
    ]
    marks = so_table.mark_sections(rows)
    assert marks[2]["РазделНПП"] == "1 | 1.1"


def test_so_section_number_from_rows_strict():
    """Номер по строкам не берётся: одна строка N.1 (ГИВ), первая не N.1 (АХС 2), номер родителя."""
    single = [_so_row(name="Оборудование"), _so_row("1.1", "Прибор", ЕдИзм="шт.", КолВо="1")]
    assert so_table.mark_sections(single)[1]["РазделНПП"] == ""

    middle = [_so_row(name="Кабели"),
              _so_row("11.12", "Кабель", ЕдИзм="м", КолВо="5"),
              _so_row("11.13", "Кабель", ЕдИзм="м", КолВо="7")]
    assert so_table.mark_sections(middle)[1]["РазделНПП"] == ""

    same_as_parent = [
        _so_row("1", "Автоматизация вентиляции"),
        _so_row(name="Центральное оборудование"),
        _so_row("1.1", "Контроллер", ЕдИзм="шт.", КолВо="1"),
        _so_row("1.2", "Модуль", ЕдИзм="шт.", КолВо="2"),
    ]
    assert so_table.mark_sections(same_as_parent)[2]["РазделНПП"] == "1 | -"


def test_so_section_multilevel_number_from_title():
    """«1.1 Шкафы» в названии вкладывается в «1.Оборудование», как номер из «Поз.»."""
    rows = [
        _so_row(name="1.Оборудование"),
        _so_row("1", "Прибор", ЕдИзм="шт.", КолВо="1"),
        _so_row(name="1.1 Шкафы"),
        _so_row("2", "Шкаф", ЕдИзм="шт.", КолВо="1"),
        _so_row(name="2.Материалы"),
        _so_row("3", "Кабель", ЕдИзм="м", КолВо="5"),
    ]
    marks = so_table.mark_sections(rows)
    assert marks[3]["Раздел"] == "Оборудование | Шкафы" and marks[3]["РазделНПП"] == "1 | 1.1"
    assert marks[5]["Раздел"] == "Материалы" and marks[5]["РазделНПП"] == "2"


def test_so_header_run_skips_lowercase_parent():
    """Строка-продолжение наименования со строчной буквы родителем серии не становится (АПТ)."""
    rows = [
        _so_row(name="Оборудование"),
        _so_row("1", "Насосная установка", ЕдИзм="шт.", КолВо="1"),
        _so_row(name="со встроенным шкафом управления"),
        _so_row(name="Соединительные части"),
        _so_row("2", "Муфта", ЕдИзм="шт.", КолВо="4"),
    ]
    marks = so_table.mark_sections(rows)
    assert marks[4]["Раздел"] == "Соединительные части"


def test_so_continuation_rows_glue_to_item():
    """Строки-продолжения наименования (АПТ) дописываются к пункту и разделом не становятся.

    rev5.2.1: «Задвижка … фланцевая,» + «с невыдвижным штоком…»; «Агрегат насосный»
    + «Q=36 м3/час…» + «(6 рабочих…)»; «Затвор…» + «Ø100 с концевыми…»;
    «Узел управления» + «УУ-С100/1,6В…». Раздел пунктов ниже не меняется.
    """
    rows = [
        _so_row(name="Оборудование"),
        _so_row("1", "Агрегат насосный AFSP-6-1", ЕдИзм="компл", КолВо="1"),
        _so_row(name="Q=36 м3/час, H=8,5 МПа"),
        _so_row(name="насосным агрегатом,"),
        _so_row(name="(6 рабочих, 1 резервный)"),
        _so_row("2", "Узел управления", ЕдИзм="компл", КолВо="1"),
        _so_row(name="УУ-С100/1,6В-ВФ.04-01 (с камерой задержки)"),
        _so_row(name="Трубопроводная арматура"),
        _so_row("3", "Затвор дисковый PN=16 кгс/см2", ЕдИзм="шт.", КолВо="4"),
        _so_row(name="Ø100 с концевыми выключателями"),
        _so_row("4", "Кран шаровый", ЕдИзм="шт.", КолВо="2"),
    ]
    marks = so_table.mark_sections(rows)
    assert [mark["Удалить"] for mark in marks] == [
        True, False, True, True, True, False, True, True, False, True, False]
    assert marks[1]["Наименование"] == ("Агрегат насосный AFSP-6-1 Q=36 м3/час, H=8,5 МПа "
                                        "насосным агрегатом, (6 рабочих, 1 резервный)")
    assert marks[5]["Наименование"] == "Узел управления УУ-С100/1,6В-ВФ.04-01 (с камерой задержки)"
    assert marks[8]["Наименование"] == "Затвор дисковый PN=16 кгс/см2 Ø100 с концевыми выключателями"
    assert "Наименование" not in marks[10]
    assert marks[5]["Раздел"] == "Оборудование"
    assert marks[8]["Раздел"] == "Трубопроводная арматура"
    assert marks[10]["Раздел"] == "Трубопроводная арматура"  # раньше — «Ø100 с концевыми…»


def test_so_continuation_needs_item_above_and_signal():
    """Заголовок после пункта с запятой остаётся разделом; продолжение бывает только под пунктом."""
    rows = [
        _so_row("1", "Патч-корд, кат.5Е, 3м,", ЕдИзм="шт.", КолВо="2"),
        _so_row(name="Кабельная продукция"),  # с заглавной, без кода — раздел (АХС)
        _so_row("2", "Кабель", ЕдИзм="м", КолВо="5"),
    ]
    marks = so_table.mark_sections(rows)
    assert marks[1]["Удалить"] is True and "Наименование" not in marks[0]
    assert marks[2]["Раздел"] == "Кабельная продукция"

    first = [_so_row(name="со встроенным шкафом"), _so_row("1", "Прибор", ЕдИзм="шт.", КолВо="1")]
    marks = so_table.mark_sections(first)  # над строкой нет пункта — не продолжение
    assert marks[1]["Раздел"] == "со встроенным шкафом"

    cont = so_table._continues
    assert cont("с невыдвижным штоком") and cont("c двумя насосами")  # латинская «c» тоже
    assert cont("Ø150 с концевыми") and cont("(НГ по ГОСТ 30244-94)")
    assert cont("Q= 110,62 м3/час") and cont("УУ-С100/1,6В-ВФ.04-01")
    assert not cont("Трубопроводная арматура") and not cont("Шкаф SC2.16.31-5")
    assert not cont("1 Сервер Аквариус") and not cont("")


def test_so_set_without_composition_marks_check():
    """Комплект, определённый по «компл» или слову, получает `Проверку` и номер комплекта."""
    by_unit = [_so_row("3.1", "Шкаф", ЕдИзм="компл", КолВо="1"),
               _so_row("3.1.1", "Клемма", ЕдИзм="шт.", КолВо="2")]
    marks = so_table.mark_sections(by_unit)
    assert marks[0]["Комплект"] == "3.1" and marks[1]["Комплект"] == "3.1"
    assert marks[0]["Проверка"] == so_table.MARK_COMPLETE_BY_UNIT.format(number="3.1")
    assert marks[0]["Удалить"] is False  # строка с данными остаётся, решает пользователь

    by_word = [_so_row("4", "Комплекс оборудования"),
               _so_row("4.1.1", "Прибор", ЕдИзм="шт.", КолВо="1")]
    marks = so_table.mark_sections(by_word)
    assert marks[0]["Комплект"] == "4"
    assert marks[0]["Проверка"] == so_table.MARK_COMPLETE_BY_WORD.format(number="4")
    assert marks[0]["Удалить"] is False  # строка с номером и наименованием остаётся в данных


def test_so_numbered_header_without_first_subordinate():
    """Заголовок `N` с подчинёнными `N.k` без `N.1` остаётся данными с пометкой."""
    rows = [
        _so_row("2.16", "ОКЛ «Спецкаблайн»"),
        _so_row("2.16.2", "Состав", ЕдИзм="шт.", КолВо="1"),
    ]
    marks = so_table.mark_sections(rows)
    assert marks[0]["Удалить"] is False
    assert marks[0]["Проверка"] == so_table.MARK_SECTION_SUBORDINATES.format(number="2.16")
    assert marks[0]["Раздел"] == ""  # уровень не открылся

    ordered = [_so_row("2.16", "ОКЛ «Спецкаблайн»"),
               _so_row("2.16.1", "Состав", ЕдИзм="шт.", КолВо="1")]
    marks = so_table.mark_sections(ordered)
    assert marks[0]["Удалить"] is True  # есть N.1 — это раздел
    assert marks[1]["Раздел"] == "ОКЛ «Спецкаблайн»" and marks[1]["РазделНПП"] == "2.16"

def test_so_section_number_from_title():
    """Номер раздела в названии («1.Оборудование») — в `РазделНПП`, `Раздел` без номера.

    Решение пользователя: PQ такие уровни оставляет без номера (`путьНпп` берёт
    только NПП), Python берёт номер из начала названия. Файл-пример —
    `Cпецификация оборудования ЕСТ ЕДЦ ПМ РД 1 АПС.doc`.
    """
    rows = [
        _so_row(name="1.Оборудование"),
        _so_row("1.1", "Прибор", ЕдИзм="шт.", КолВо="1"),
        _so_row(name="2.Материалы"),
        _so_row("2.1", "Кабель", ЕдИзм="м", КолВо="5"),
    ]
    marks = so_table.mark_sections(rows)
    assert [mark["Удалить"] for mark in marks] == [True, False, True, False]
    assert marks[1]["Раздел"] == "Оборудование" and marks[1]["РазделНПП"] == "1"
    assert marks[3]["Раздел"] == "Материалы" and marks[3]["РазделНПП"] == "2"


def test_so_section_number_from_npp_wins():
    """Номер в NПП главнее: название с числом не разрезается, номер берётся из «Поз.»."""
    rows = [
        _so_row("4", "4.Оборудование"),
        _so_row("4.1", "Прибор", ЕдИзм="шт.", КолВо="1"),
    ]
    marks = so_table.mark_sections(rows)
    assert marks[1]["Раздел"] == "4.Оборудование" and marks[1]["РазделНПП"] == "4"


def test_so_section_title_split_cases():
    """`_split_section_number`: номер отрезается только с разделителем после него."""
    split = so_table._split_section_number
    assert split("1.Оборудование") == ("1", "Оборудование")
    assert split("2.1. ОКЛ «Спецкаблайн»") == ("2.1", "ОКЛ «Спецкаблайн»")
    assert split("3 Оборудование") == ("3", "Оборудование")
    assert split("1.5м кабель") == ("", "1.5м кабель")
    assert split("Оборудование") == ("", "Оборудование")
    assert split("2.") == ("", "2.")  # после номера ничего не осталось



def test_so_header_with_volume_stays_data():
    """Строка «наименование + ЕдИзм + КолВо» — возможный раздел с объёмом, но остаётся данными."""
    rows = [
        _so_row(name="Прочие работы", ЕдИзм="компл", КолВо="1"),
        _so_row("1.1", "Прибор", ЕдИзм="шт.", КолВо="1"),
    ]
    marks = so_table.mark_sections(rows)
    assert marks[0]["Удалить"] is False
    assert marks[0]["Проверка"] == so_table.MARK_SECTION_WITH_QUANTITY

def test_so_build_skips_section_rows(tmp_path):
    """Сборка из БД: строки-разделы не попадают в данные, `Раздел` и `NПП` заполнены."""
    connection = database.init_db(str(tmp_path / "so.db"))
    file_id = database.add_file(
        connection, "f" * 64, r"C:\РД\ЕСТ-ПМ-80825-Р-1-КСОБ\ИЗМ1\СО.doc", "СО.doc",
        {"doc_code": "ЕСТ-ПМ-80825-Р-1-КСОБ.СО", "doc_type": "СО", "revision": "1",
         "revision_date_source": "stamp", "stamp_date": "2026-05-20"},
        status="SAVED",
    )
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": ["Поз.", "Наименование и техническая характеристика",
                    "Тип, марка, обозначение", "Ед. изм.", "Кол-во"],
        "canonical_headers": ["NПП", "НаименованиеИТехХар", "ТипМаркаОбозначение", "ЕдИзм", "КолВо"],
        "rows": [
            {"row_index": 1, "cells": ["", "Оборудование", "", "", ""],
             "canonical": {"НаименованиеИТехХар": "Оборудование"}},
            {"row_index": 2, "cells": ["1.1", "Прибор", "ЦПИУ", "шт.", "1"],
             "canonical": {"NПП": "1.1", "НаименованиеИТехХар": "Прибор",
                           "ТипМаркаОбозначение": "ЦПИУ", "ЕдИзм": "шт.", "КолВо": "1"}},
            {"row_index": 3, "cells": ["", "Материалы", "", "", ""],
             "canonical": {"НаименованиеИТехХар": "Материалы"}},
            {"row_index": 4, "cells": ["2.1.", "Кабель", "", "м", "5"],
             "canonical": {"NПП": "2.1.", "НаименованиеИТехХар": "Кабель", "ЕдИзм": "м",
                           "КолВо": "5"}},
        ],
    }])
    try:
        header, rows = so_table.build(connection, [file_id])
    finally:
        connection.close()
    assert header == list(so_table.COLUMNS)
    assert len(rows) == 2  # заголовки разделов удалены
    first, second = (dict(zip(header, row)) for row in rows)
    assert (first["Строка"], first["Раздел"], first["NПП"]) == (2, "Оборудование", "1.1")
    assert second["Строка"] == 4 and second["Раздел"] == "Материалы"
    assert second["NПП"] == "2.1"  # завершающая точка убрана, как в `СО_База`
    assert first["Проверка"] == "" and second["Проверка"] == ""
    assert first["Комплект"] == ""
    # `КлючСО`: шифр | номер изм. | дата изм. (гггг-мм-дд) | NПП
    assert first["КлючСО"] == "ЕСТ-ПМ-80825-Р-1-КСОБ|1|2026-05-20|1.1"
    assert second["КлючСО"] == "ЕСТ-ПМ-80825-Р-1-КСОБ|1|2026-05-20|2.1"


def test_so_key_is_project_revision_date_number():
    """`КлючСО` — «ШифрПроекта|НомИзмПроекта|ДатаИзм (гггг-мм-дд)|NПП» (`ФайлBinary.pq:230–254`)."""
    row = {"ШифрПроекта": "ЕСТ-ПМ-80825-Р-1-АПС", "НомИзмПроекта": 1, "ДатаИзм": 46162,
           "_canonical": {"NПП": "1.1."}}
    assert so_table.key_so(row) == "ЕСТ-ПМ-80825-Р-1-АПС|1|2026-05-20|1.1"
    assert so_table.key_so(row, "") == "ЕСТ-ПМ-80825-Р-1-АПС|1|2026-05-20|"
    # пустые части ключа дают пустые отрезки, а не «None»
    assert so_table.key_so({"_canonical": {}}) == "|||"


SO_HEADERS = ["Поз.", "Наименование и техническая характеристика", "Тип, марка, обозначение",
              "Ед. изм.", "Кол-во", "Примечание", "Масса 1 ед., кг"]
SO_ROLES = ["NПП", "НаименованиеИТехХар", "ТипМаркаОбозначение", "ЕдИзм", "КолВо",
            "Примечание", "Масса1ЕдКг"]


def _so_document(tmp_path, rows, db_name="fold.db"):
    """Документ СО в БД: строки — кортежи значений в порядке `SO_ROLES`."""
    connection = database.init_db(str(tmp_path / db_name))
    file_id = database.add_file(
        connection, "9" * 64, r"C:\РД\ЕСТ-ПМ-80825-Р-1-КСОБ\ИЗМ1\СО.doc", "СО.doc",
        {"doc_code": "ЕСТ-ПМ-80825-Р-1-КСОБ.СО", "doc_type": "СО", "revision": "1",
         "revision_date_source": "stamp", "stamp_date": "2026-05-20"},
        status="SAVED",
    )
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": SO_HEADERS,
        "canonical_headers": SO_ROLES,
        "rows": [{"row_index": index, "cells": list(values),
                  "canonical": {role: value for role, value in zip(SO_ROLES, values) if value}}
                 for index, values in enumerate(rows, start=1)],
    }])
    return connection, file_id


def _build_so(connection, file_id):
    header, rows = so_table.build(connection, [file_id])
    return [dict(zip(header, row)) for row in rows]


def test_so_repeated_numbers_are_folded(tmp_path):
    """Повторы `NПП` склеиваются: объёмы суммируются, примечания — через `; ` (`Свернуть`)."""
    connection, file_id = _so_document(tmp_path, [
        ("1.1", "Прибор", "ЦПИУ", "шт.", "2", "", ""),
        ("1.1", "Прибор", "ЦПИУ", "шт.", "0,5", "", ""),
        ("1.2", "Кабель", "", "м", "5", "", ""),
    ])
    try:
        rows = _build_so(connection, file_id)
    finally:
        connection.close()
    assert len(rows) == 2  # два повтора свёрнуты в строку на месте первой
    first, second = rows
    assert (first["NПП"], first["КолВо"], first["Примечание"]) == ("1.1", 2.5, "2 шт.; 0,5 шт.")
    assert (first["Строка"], first["Масса1ЕдКг"]) == (1, "")  # Строка — минимальная, масса очищена
    assert first["КлючСО"] == "ЕСТ-ПМ-80825-Р-1-КСОБ|1|2026-05-20|1.1"
    assert (second["NПП"], second["КолВо"], second["Строка"]) == ("1.2", 5, 3)


def test_so_folded_note_keeps_mass_and_volume(tmp_path):
    """В примечание склеенной строки идут примечание, масса 1 ед. и объём с единицей."""
    connection, file_id = _so_document(tmp_path, [
        ("2.1", "Прибор", "", "шт.", "1", "Основной", "1,5"),
        ("2.1", "Прибор", "", "шт.", "3", "", ""),
    ])
    try:
        rows = _build_so(connection, file_id)
    finally:
        connection.close()
    assert len(rows) == 1
    assert rows[0]["Примечание"] == "Основной: 1,5: 1 шт.; 3 шт."
    assert rows[0]["КолВо"] == 4 and rows[0]["Масса1ЕдКг"] == ""


def test_so_repeats_with_non_numeric_volume_stay_apart(tmp_path):
    """Группа с нечисловым объёмом не сворачивается (`можно` в `Свернуть` ложно)."""
    connection, file_id = _so_document(tmp_path, [
        ("3.1", "Прибор", "", "шт.", "1", "первая", ""),
        ("3.1", "Прибор", "", "шт.", "не число", "вторая", ""),
    ])
    try:
        rows = _build_so(connection, file_id)
    finally:
        connection.close()
    assert [(row["NПП"], row["КолВо"], row["Примечание"]) for row in rows] == [
        ("3.1", 1, "первая"), ("3.1", None, "вторая")]


def test_so_repeats_with_different_note_labels_stay_apart(tmp_path):
    """Метка в примечании (часть, зона, этаж, секция) входит в ключ: такие повторы не склеиваются."""
    connection, file_id = _so_document(tmp_path, [
        ("4.1", "Труба", "", "м", "5", "Наземная часть", ""),
        ("4.1", "Труба", "", "м", "7", "Подземная часть", ""),
    ])
    try:
        rows = _build_so(connection, file_id)
    finally:
        connection.close()
    assert [(row["NПП"], row["КолВо"]) for row in rows] == [("4.1", 5), ("4.1", 7)]


def test_so_fold_key_ignores_row_fields():
    """В ключ склейки не входят `ИдСтроки`, `КолВо`, `Примечание`, `Масса1ЕдКг`, `Строка`, `РазделНПП`."""
    header = list(so_table.COLUMNS)

    def row(**values):
        item = dict.fromkeys(header, "")
        item.update({"NПП": "5.1", "ЕдИзм": "шт.", "КолВо": "1", "Строка": 1})
        item.update(values)
        return [item[name] for name in header]

    folded = so_table.fold_repeats(header, [
        row(),
        row(ИдСтроки="12_table_1|2", Строка=2, КолВо="2", РазделНПП="7"),
    ])
    assert len(folded) == 1
    assert (folded[0][header.index("Строка")], folded[0][header.index("КолВо")]) == (1, "3")
    assert folded[0][header.index("ИдСтроки")] == ""  # поля первой строки группы


def test_so_quantity_becomes_number_like_pq():
    """`ВЧисло`: объём числом, запятая и разряды разбираются, нечисло — пусто (`ФайлBinary.pq:238–244`)."""
    header = ["NПП", "КолВо"]
    table = [["1.1", value] for value in ("2", "2,5", "1 000,5", "1\xa0200", "-", "не число", "", None)]
    converted = so_table.to_number(header, table)
    assert [row[1] for row in converted] == [2, 2.5, 1000.5, 1200, None, None, None, None]
    assert table[0][1] == "2"  # исходная таблица не меняется
    assert so_table.to_number(["NПП"], [["1.1"]]) == [["1.1"]]  # без колонки `КолВо` шаг не выполняется


