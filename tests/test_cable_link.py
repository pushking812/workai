from pathlib import Path

import pytest

from core import cable_link as cl

ROOT = Path(__file__).resolve().parent.parent


def test_normalize_section_variants():
    assert cl.normalize_section("4х2х0,52") == "4x2x0.52"   # кириллическая х
    assert cl.normalize_section("4 × 2 × 0.52") == "4x2x0.52"
    assert cl.normalize_section("2*1,5") == "2x1.5"
    assert cl.normalize_section("нет сечения") == ""


def test_normalize_mark_keeps_whole_brand():
    """Ключ марки — вся марка: двойники и знаки не мешают, класс кабеля различается."""
    assert cl.normalize_mark("КВПЭфнг(А)-HF-5e 4x2x0,52") == cl.normalize_mark("КВПЭфнг(A)-HF-5E")
    assert cl.normalize_mark("ППГнг(А)-HF") != cl.normalize_mark("ППГнг(А)-FRHF")
    assert cl.normalize_mark("ППГнг(А)- FRHF") == cl.normalize_mark("ППГнг(А)-FRHF")
    # составная ячейка: хвост («цвет красный») входит в ключ, разные цвета не склеиваются
    assert cl.normalize_mark("ПуГВнг(А)-LS цвет красный") != cl.normalize_mark("ПуГВнг(А)-LS цвет синий")


def test_mark_words_drop_category_word():
    assert "5e" in cl.mark_words("F/UTP Cat. 5e LSZH")
    assert "5e" in cl.mark_words("Витая пара F/UTP кат.5E 4х2х0,52 solid LSZH")
    assert "cat" not in cl.mark_words("F/UTP Cat. 5e LSZH")


def test_mark_from_name_skips_service_words():
    """СО без колонки «Тип, марка, обозначение»: марка — от служебных слов до сечения."""
    assert cl.mark_from_name("Кабель силовой ПвБПнг(А)-HF 5х2,5") == cl.normalize_mark("ПвБПнг(А)-HF")
    assert cl.mark_from_name("Кабель контрольный КПБПнг(А)-HF 19х2,5") == cl.normalize_mark("КПБПнг(А)-HF")
    # хвост наименования после сечения в ключ не попадает, класс кабеля сохраняется
    long_name = "Кабель силовой ППГнг(А)-FRHF 5х6 Кабеленесущие конструкции и сеть заземления"
    assert cl.mark_from_name(long_name) == cl.normalize_mark("ППГнг(А)-FRHF")
    assert cl.mark_from_name("Кабель силовой") == ""


def test_pairs_do_not_mix_hf_and_frhf():
    """HF и FRHF одного сечения — разные кабели: каждая марка берёт только свою строку СО."""
    kzh = [{"Марка": "ППГнг(А)-HF", "Сечение": "5х6", "Длина": "490"},
           {"Марка": "ППГнг(А)-FRHF", "Сечение": "5х6", "Длина": "238"}]
    so = [{"Наименование": "Кабель силовой ППГнг(А)-HF 5х6", "Тип": "", "Ед": "м", "Кол": "490"},
          {"Наименование": "Кабель силовой ППГнг(А)-FRHF 5х6", "Тип": "", "Ед": "м", "Кол": "270"}]
    assert len(cl.so_groups(so)) == 2
    pairs = {x["МаркаКЖ"]: x for x in cl.link(kzh, so)}
    assert pairs["ППГнг(А)-HF"]["СО_м"] == 490 and pairs["ППГнг(А)-HF"]["Статус"] == "объёмы совпали"
    assert pairs["ППГнг(А)-FRHF"]["СО_м"] == 270 and pairs["ППГнг(А)-FRHF"]["Статус"] == "в СО больше"
    assert {x["Режим"] for x in pairs.values()} == {"ключ"}


def test_pair_marks_are_the_same_on_both_sides():
    """Инвариант: в паре марка КЖ и марка СО — один и тот же ключ."""
    kzh = [{"Марка": "ППГнг(А)-HF", "Сечение": "3х1,5", "Длина": "2806"},
           {"Марка": "ППГнг(А)-FRHF", "Сечение": "3х1,5", "Длина": "2218"}]
    so = [{"Наименование": "Кабель силовой ППГнг(А)-HF 3х1,5", "Тип": "", "Ед": "м", "Кол": "2642"},
          {"Наименование": "Кабель силовой ППГнг(А)-FRHF 3х1,5", "Тип": "", "Ед": "м", "Кол": "2685"}]
    records = cl.link(kzh, so)
    assert len(records) == 2
    for record in records:
        assert record["КлючСО"], "у пары должна быть сторона СО"
        assert record["КлючСО"].split("|")[0] == cl.normalize_mark(record["МаркаКЖ"])


def test_so_groups_split_marks_when_type_is_empty():
    """Одно сечение разных марок — разные группы.

    Раньше марка бралась только из «Тип, марка, обозначение»: у СО без этой колонки все
    марки сечения сливались в одну группу, она уходила в пару к одной марке КЖ, а вторая
    оставалась «только в КЖ» (комплект ЭО1: 3х1,5 = 2685 + 787 + 2642 м).
    """
    so = [{"Наименование": "Кабель силовой ПвБПнг(А)-HF 3х1,5", "Тип": "", "Ед": "м", "Кол": "787"},
          {"Наименование": "Кабель силовой ППГнг(А)-HF 3х1,5", "Тип": "", "Ед": "м", "Кол": "2642"}]
    groups = cl.so_groups(so)
    assert len(groups) == 2
    assert sum(g["Длина"] for g in groups.values()) == 3429
    kzh = [{"Марка": "ППГнг(А)-HF", "Сечение": "3х1,5", "Длина": "2642"},
           {"Марка": "ПвБПнг(А)-HF", "Сечение": "3х1,5", "Длина": "787"}]
    pairs = {x["МаркаКЖ"]: x for x in cl.link(kzh, so)}
    assert {x["Статус"] for x in pairs.values()} == {"объёмы совпали"}
    assert {x["Режим"] for x in pairs.values()} == {"ключ"}


def test_so_meters_units():
    assert cl.so_meters("м", "45") == 45
    assert cl.so_meters("км.", "1,5") == 1500
    assert cl.so_meters("шт.", "5") is None


def test_so_meters_packs_use_length_from_name():
    """Бухта/упаковка кабеля -> метры по длине упаковки из наименования; без длины — None."""
    assert cl.so_meters("бухта", "108", "Кабель витая пара U/FTP LSZH серый (500 м)") == 54000
    assert cl.so_meters("упак", "178", "ITK Витая пара F/UTP кат.6 LSZH оранжевый (305м)") == 178 * 305
    assert cl.so_meters("упак.", "24", "Хомут для кабеля 290х3,6 (упак. 100 шт.)") is None
    # «мм» — не метры
    assert cl.so_meters("упак.", "29", "Бирка на кабель диам. 50 мм, упаковка 100 шт.") is None
    assert cl.so_meters("бухта", None, "Кабель (500 м)") is None
    assert cl.is_pack_unit("уп.") and cl.is_pack_unit("Упак.") and not cl.is_pack_unit("шт.")


def test_packs_pair_with_kzh_by_mark_without_section():
    """СО в бухтах без сечения («4 пары (23 AWG)») пары к КЖ по марке из «КодПродукции»."""
    kzh = [{"Марка": "UFTP4-C6-S23-IN-LSZH-GY-500", "Сечение": "4х2х0,52", "Длина": "30000"},
           {"Марка": "UFTP4-C6-S23-IN-LSZH-GY-500", "Сечение": "4х2х0,52", "Длина": "24000"}]
    so = [{"Наименование": "Кабель витая пара, экранир. U/FTP, кат. 6, 4 пары (23 AWG), серый (500 м)",
           "Тип": "", "КодПродукции": "UFTP4-C6-S23- IN-LSZH-GY-500", "Ед": "бухта", "Кол": 108},
          {"Наименование": "Хомут для кабеля 290х3,6 (упак. 100 шт.)", "Тип": "", "КодПродукции": "25210",
           "Ед": "упак.", "Кол": 182}]
    groups = cl.so_groups(so)
    assert [(key, g["Длина"]) for key, g in groups.items()] == [(("uftp4c6s23inlszhgy500", ""), 54000)]
    records = cl.link(kzh, so)
    assert len(records) == 1
    assert (records[0]["Статус"], records[0]["Режим"]) == ("объёмы совпали", "марка")
    assert records[0]["СО_м"] == 54000 and records[0]["КЖ_м"] == 54000


def test_pack_mark_mode_skips_ambiguous_sections():
    """Если у марки в КЖ два сечения, бухты без сечения никуда не привязываются."""
    kzh = [{"Марка": "LC1-C604", "Сечение": "4х2х0,52", "Длина": "100"},
           {"Марка": "LC1-C604", "Сечение": "2х2х0,52", "Длина": "100"}]
    so = [{"Наименование": "Витая пара кабель (305м)", "Тип": "", "КодПродукции": "LC1-C604",
           "Ед": "упак", "Кол": 1}]
    statuses = sorted(x["Статус"] for x in cl.link(kzh, so))
    assert statuses == ["только в КЖ", "только в КЖ", "только в СО"]


def test_unpaired_patch_cord_has_own_status_and_no_error():
    """Патч-корд КЖ без пары (в СО он в штуках) не «только в КЖ» и не замечание по метрам."""
    kzh = [{"Марка": "Патч-корд FC-D2-9-2M", "Сечение": "", "Длина": "2"},
           {"Марка": "ТППнг(А)-HF", "Сечение": "10х2х0,5", "Длина": "50"}]
    records = {x["МаркаКЖ"]: x for x in cl.link(kzh, [])}
    assert records["Патч-корд FC-D2-9-2M"]["Статус"] == cl.PATCH
    assert records["ТППнг(А)-HF"]["Статус"] == cl.ONLY_KZH
    assert [row[0] for row in cl.error_rows(list(records.values()))] == ["ТППнг(А)-HF 10x2x0.5"]
    rows = [[x["Статус"]] for x in records.values()]
    assert cl.only_kzh_rows(rows, ["Статус"]) == [["только в КЖ"]]


def test_exact_key_sums_both_sides():
    kzh = [{"Марка": "ТППнг(А)-HF", "Сечение": "20х2х0,64", "Длина": "50"},
           {"Марка": "ТППнг(А)-HF", "Сечение": "20x2x0,64", "Длина": "55"}]
    so = [{"Наименование": "Кабель телефонный", "Тип": "ТППнг(А)-HF 20х2х0,64", "Ед": "м", "Кол": "105"}]
    r = cl.link(kzh, so)
    assert len(r) == 1 and r[0]["Статус"] == "объёмы совпали" and r[0]["Режим"] == "ключ"


def test_words_mode_finds_single_candidate():
    kzh = [{"Марка": "F/UTP Cat. 5e LSZH", "Сечение": "4x2x0,52", "Длина": "1979"}]
    so = [{"Наименование": "Витая пара F/UTP кат.5E 4х2х0,52 solid LSZH нг(А)-HF", "Тип": "LC1-C5E04-327-T-P-R",
           "Ед": "м", "Кол": "1979"}]
    r = cl.link(kzh, so)
    assert [x["Статус"] for x in r] == ["объёмы совпали"] and r[0]["Режим"] == "слова"


def test_words_mode_ambiguous_is_not_linked():
    kzh = [{"Марка": "UTP 5e", "Сечение": "4x2x0,52", "Длина": "10"}]
    so = [{"Наименование": "Кабель UTP 5e", "Тип": "A 4х2х0,52", "Ед": "м", "Кол": "10"},
          {"Наименование": "Кабель UTP 5e", "Тип": "B 4х2х0,52", "Ед": "м", "Кол": "10"}]
    st = sorted(x["Статус"] for x in cl.link(kzh, so))
    assert st == ["только в КЖ", "только в СО", "только в СО"]


def test_difference_and_tolerance():
    so = [{"Наименование": "Кабель", "Тип": "К 2х1", "Ед": "м", "Кол": "100"}]
    near = cl.link([{"Марка": "К", "Сечение": "2х1", "Длина": "100,4"}], so)
    far = cl.link([{"Марка": "К", "Сечение": "2х1", "Длина": "110"}], so)
    assert near[0]["Статус"] == "объёмы совпали"
    assert far[0]["Статус"] == "в КЖ больше" and far[0]["Разница"] == 10


def test_so_units_not_length_are_ignored_and_km_converted():
    so = [{"Наименование": "Кабель", "Тип": "К 2х1", "Ед": "км", "Кол": "0,1"},
          {"Наименование": "Патч-корд", "Тип": "PC 2х1", "Ед": "шт.", "Кол": "3"}]
    r = cl.link([{"Марка": "К", "Сечение": "2х1", "Длина": "100"}], so)
    assert len(r) == 1 and r[0]["Статус"] == "объёмы совпали"


def test_non_cable_meters_are_not_reported_as_only_in_so():
    so = [{"Наименование": "Труба стальная", "Тип": "ГОСТ 3262 50x50", "Ед": "м", "Кол": "9"}]
    assert cl.link([], so) == []


def test_cable_channel_is_not_cable():
    so = [{"Наименование": "Кабель-канал", "Тип": "25x20x2000", "Ед": "м", "Кол": "5"}]
    assert cl.link([], so) == []


def test_other_mark_same_section_and_volume_is_flagged():
    kzh = [{"Марка": "КСБнг(А)-FRHF", "Сечение": "4х2х0,5", "Длина": "70"}]
    so = [{"Наименование": "Кабель", "Тип": "КПСнг(А)-FRHF 4х2х0,5", "Ед": "м", "Кол": "70"}]
    r = cl.link(kzh, so)
    assert len(r) == 1 and r[0]["Статус"] == "марка отличается" and r[0]["Режим"] == "сечение+объём"


def test_other_mark_with_different_volume_is_not_paired():
    kzh = [{"Марка": "КСБнг", "Сечение": "4х2х0,5", "Длина": "70"}]
    so = [{"Наименование": "Кабель", "Тип": "КПСнг 4х2х0,5", "Ед": "м", "Кол": "10"}]
    assert sorted(x["Статус"] for x in cl.link(kzh, so)) == ["только в КЖ", "только в СО"]


def test_header_column_choice_skips_pipe_columns():
    from core.cable_docs import _col
    h = ["ПроходЧерез|Трубу|ДлинаМ", "КабельПровод|ПоПроекту|ДлинаМ", "Проложен|ДлинаМ"]
    assert _col(h, "ДлинаМ") == 1
    assert _col(["ПроходЧерез|Трубу|ДлинаМ", "Проложен|ДлинаМ"], "ДлинаМ") is None


def test_so_rows_from_strings_filters_like_pq_query():
    from core.cable_docs import so_rows_from_strings
    rows = [{"ИдСтроки": "1", "NПП": "5", "НаименованиеИТехХар": "Кабель", "ТипМаркаОбозначение": "К 2х1",
             "ЕдИзм": "м", "КолВо": 3, "ШифрПроекта": "А"},
            {"ИдСтроки": None, "NПП": "6"}, {"ИдСтроки": "2", "NПП": " "}]
    assert so_rows_from_strings(rows) == [{"Наименование": "Кабель", "Тип": "К 2х1", "Ед": "м", "Кол": 3, "Шифр": "А"}]


def test_link_by_project_does_not_mix_codes():
    kzh = [{"Марка": "К", "Сечение": "2х1", "Длина": "10", "Шифр": "А"},
           {"Марка": "К", "Сечение": "2х1", "Длина": "99", "Шифр": "Б"}]
    so = [{"Наименование": "Кабель", "Тип": "К 2х1", "Ед": "м", "Кол": "10", "Шифр": "А"}]
    r = {x["Шифр"]: x["Статус"] for x in cl.link_by_project(kzh, so)}
    assert r == {"А": "объёмы совпали", "Б": "только в КЖ"}


def test_project_code_strips_doc_type():
    from core.cable_docs import project_code
    assert project_code("ЕСТ-ПМ-80825-Р-2-СДС.КЖ") == "ЕСТ-ПМ-80825-Р-2-СДС"
    assert project_code("") == ""


def test_real_sds_kzh_vs_so_book_through_project_code():
    from core.cable_docs import read_kzh, read_so_book
    kzh = _find("45. КЖ - 2 этап - СДС.docx")
    book = next((ROOT / "data" / "_pq_work" / "sds_new" / "books").glob("СО_*.xlsx"), None)
    if not (kzh and book):
        pytest.skip("нет КЖ СДС или книги СО")
    r = cl.link_by_project(read_kzh(str(kzh)), read_so_book(str(book)))
    ok = [x for x in r if x["Статус"] == "объёмы совпали"]
    assert len(ok) >= 6 and all(x["Шифр"] == "ЕСТ-ПМ-80825-Р-2-СДС" for x in ok)


def test_from_documents_links_kzh_and_so_rows(tmp_path):
    """Связь по сохранённым данным: марка и жильность из КЖ, метры — из СО."""
    from core import database, documents_store, kzh

    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        kzh_id = database.add_file(
            connection, "h_kzh", "/x/K/ИЗМ0/кж.doc", "кж.doc",
            {"doc_code": "К.КЖ", "doc_type": "КЖ", "revision": "0",
             "revision_date": "2026-05-20", "stamp_status": "OK"})
        documents_store.save_document_tables(connection, kzh_id, [{
            "table_no": 1,
            "headers": list(kzh.KZH_ORDER),
            "canonical_headers": list(kzh.KZH_ORDER),
            "rows": [{"row_index": 1, "cells": ["1"],
                      "canonical": dict(zip(kzh.KZH_ORDER, ["КЛ-1", "Щит", "Прибор", "1",
                                                           "ВВГнг(А)-LS", "3х2,5", "10"]))}],
        }])
        so_id = database.add_file(
            connection, "h_so", "/x/K/ИЗМ0/со.doc", "со.doc",
            {"doc_code": "К.СО", "doc_type": "СО", "revision": "0",
             "revision_date": "2026-05-20", "stamp_status": "OK"})
        documents_store.save_document_tables(connection, so_id, [{
            "table_no": 1,
            "headers": ["Поз.", "Наименование и техническая характеристика",
                        "Тип, марка, обозначение", "Ед. изм.", "Кол-во"],
            "canonical_headers": ["NПП", "НаименованиеИТехХар", "ТипМаркаОбозначение",
                                  "ЕдИзм", "КолВо"],
            "rows": [{"row_index": 1,
                      "cells": ["1", "Кабель ВВГнг(А)-LS", "ВВГнг(А)-LS 3х2,5", "м", "10"],
                      "canonical": {"NПП": "1", "НаименованиеИТехХар": "Кабель ВВГнг(А)-LS",
                                    "ТипМаркаОбозначение": "ВВГнг(А)-LS 3х2,5",
                                    "ЕдИзм": "м", "КолВо": "10"}}],
        }])
        records = cl.from_documents(connection, [kzh_id], [so_id])
        empty = cl.from_documents(connection, [], [])
    finally:
        connection.close()
    assert len(records) == 1
    assert records[0]["Статус"] == "объёмы совпали" and records[0]["Режим"] == "ключ"
    assert records[0]["КЖ_м"] == records[0]["СО_м"] == 10
    assert cl.summary(records) == {"records": 1, "statuses": {"объёмы совпали": 1}}
    assert empty == [] and cl.summary(empty) == {"records": 0, "statuses": {}}


def _add_sheet_document(connection, name, doc_type, canonical_rows, kit="K"):
    """Документ с одной таблицей: шапка — канонические роли, строки — словари."""
    from core import database, documents_store

    file_id = database.add_file(
        connection, "h_" + name, f"/x/{kit}/ИЗМ0/{name}", name,
        {"doc_code": f"{kit}.{doc_type}", "doc_type": doc_type, "revision": "0",
         "revision_date": "2026-05-20", "stamp_status": "OK"})
    headers = list(canonical_rows[0]) if canonical_rows else []
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": list(headers),
        "canonical_headers": list(headers),
        "rows": [{"row_index": index, "cells": [str(value) for value in row.values()],
                  "canonical": row}
                 for index, row in enumerate(canonical_rows, 1)],
    }])
    return file_id


def test_sheet_expands_pairs_and_splits_debug_rows(tmp_path):
    """Лист `Данные`: пара раскрывается до строк документов, отладочные листы — выборки.

    Журнал: два кабеля, в спецификации есть только первый. Спецификация: кабель из
    журнала и провод, которого в журнале нет. Поэтому в `Данные` три строки:
    пара, «только в КЖ» и «только в СО».
    """
    from core import database, kzh

    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        kzh_id = _add_sheet_document(connection, "кж.doc", "КЖ", [
            {"ОбозначениеКабеляПро": "КЛ-1", "Трасса|Начало": "Щит", "Трасса|Конец": "Прибор",
             "УчастокТрассыКаб": "", "КабельПровод|ПоПроекту|Марка": "ВВГнг(А)-LS",
             "КабельПровод|ПоПроекту|КолЧислоИСечЖил": "3х2,5",
             "КабельПровод|ПоПроекту|ДлинаМ": "10"},
            {"ОбозначениеКабеляПро": "КЛ-2", "Трасса|Начало": "Щит", "Трасса|Конец": "Розетка",
             "УчастокТрассыКаб": "", "КабельПровод|ПоПроекту|Марка": "ВВГнг(А)-LS",
             "КабельПровод|ПоПроекту|КолЧислоИСечЖил": "5х1,5",
             "КабельПровод|ПоПроекту|ДлинаМ": "7"},
        ])
        so_id = _add_sheet_document(connection, "со.doc", "СО", [
            {"NПП": "1", "НаименованиеИТехХар": "Кабель ВВГнг(А)-LS",
             "ТипМаркаОбозначение": "ВВГнг(А)-LS 3х2,5", "ЕдИзм": "м", "КолВо": "10"},
            {"NПП": "2", "НаименованиеИТехХар": "Провод ПуГВ",
             "ТипМаркаОбозначение": "ПуГВ 1х2,5", "ЕдИзм": "м", "КолВо": "3"},
        ])
        result = cl.sheet(connection, [kzh_id], [so_id])
        empty = cl.sheet(connection, [], [])
    finally:
        connection.close()

    columns = result["columns"]
    assert columns == list(kzh.COLUMNS) + ["СО_" + name for name in cl.SO_DATA_FIELDS] \
        + list(cl.DATA_TAIL)
    rows = [dict(zip(columns, row)) for row in result["rows"]]
    assert [row["Статус"] for row in rows] == ["объёмы совпали", "только в КЖ", "только в СО"]
    # пара: строка журнала слева, строка спецификации справа
    assert (rows[0]["ОбозначениеКабеляПро"], rows[0]["СО_NПП"]) == ("КЛ-1", "1")
    assert rows[0]["КабельПровод|ПоПроекту|ДлинаМ"] == 10
    # «только в КЖ» — поля СО пустые, «только в СО» — пустые поля журнала
    assert (rows[1]["ОбозначениеКабеляПро"], rows[1]["СО_NПП"]) == ("КЛ-2", "")
    assert (rows[2]["Документ"], rows[2]["СО_NПП"]) == ("", "2")
    # отладочные листы — выборки тех же строк
    assert len(cl.crossing_rows(result["rows"], columns)) == 1
    only_kzh = cl.only_kzh_rows(result["rows"], columns)
    only_so = cl.only_so_rows(result["rows"], columns)
    assert len(only_kzh) == 1 and len(only_so) == 1
    assert len(cl.crossing_rows(result["rows"], columns)) + len(only_kzh) + len(only_so) == 3
    # пары (лист `Итоговая`) считаются по тем же строкам
    assert [record["Статус"] for record in result["records"]] == \
        ["объёмы совпали", "только в КЖ", "только в СО"]
    assert empty["rows"] == [] and empty["records"] == []


def _find(pattern):
    hits = list((ROOT / "data" / "converted").glob(pattern))
    return hits[0] if hits else None


def test_real_sds_kzh_vs_so():
    kzh, so = _find("45. КЖ - 2 этап - СДС.docx"), _find("47. СО - 2 этап - СДС изм1.docx")
    if not (kzh and so):
        pytest.skip("нет конвертированных КЖ/СО СДС")
    from core.cable_docs import read_kzh, read_so
    r = cl.link(read_kzh(str(kzh)), read_so(str(so)))
    ok = {x["МаркаКЖ"] + "|" + x["Сечение"]: x for x in r if x["Статус"] == "объёмы совпали"}
    assert len(ok) >= 6
    assert ok["F/UTP Cat. 5e LSZH|4x2x0.52"]["Режим"] == "слова"
    assert ok["ТЗПпБПнг(А)-HF|52x4x0.9"]["КЖ_м"] == 1800




def test_pivot_groups_sums_by_mark_and_section():
    """Сводная книги `КЖ+СО`: марка → сечение → метры журнала и СО и число пар."""
    records = [
        {"Статус": "объёмы совпали", "МаркаКЖ": "ВВГнг(А)-LS", "Сечение": "3x2.5",
         "КЖ_м": 10.0, "СО_м": 10.0},
        {"Статус": "в КЖ больше", "МаркаКЖ": "ВВГнг(А)-LS", "Сечение": "3x2.5",
         "КЖ_м": 2.5, "СО_м": 1.0},
        {"Статус": "только в СО", "МаркаКЖ": "", "Сечение": "1x2.5",
         "КЖ_м": 0.0, "СО_м": 3.0},
        {"Статус": "только в КЖ", "МаркаКЖ": "ТППнг(А)-HF", "Сечение": "",
         "КЖ_м": 7.0, "СО_м": 0.0},
    ]
    groups = cl.pivot_groups(records)
    # порядок марок — как в парах; пара без марки собирается в `EMPTY_MARK`
    assert [group["Имя"] for group in groups] == ["ВВГнг(А)-LS", cl.EMPTY_MARK, "ТППнг(А)-HF"]
    assert {group["Вид"] for group in groups} == {cl.PIVOT_KIND}
    # две записи одной марки и сечения складываются: 12,5 - 11 = 1,5 и две пары
    first = groups[0]
    assert first["Строки"] == [("3x2.5", [12.5, 11.0, 1.5, 2], "")]
    assert first["Итог"] == [12.5, 11.0, 1.5, 2]
    assert first["Дети"] == []
    assert groups[1]["Строки"] == [("1x2.5", [0.0, 3.0, -3.0, 1], "")]
    # жильность журнала не заполнена — строка сводной всё равно есть
    assert groups[2]["Строки"] == [(cl.EMPTY_SECTION, [7.0, 0.0, 7.0, 1], "")]
    assert cl.pivot_groups([]) == [] and cl.pivot_groups(None) == []


def test_kzh_row_without_mark_is_skipped():
    """Строка журнала без марки в связь не идёт: пункт спецификации остаётся «только в СО»."""
    kzh = [{"Марка": "", "Сечение": "3х2,5", "Длина": "10"}]
    so = [{"Наименование": "Кабель ВВГнг(А)-LS", "Тип": "ВВГнг(А)-LS 3х2,5",
           "Ед": "м", "Кол": "10"}]
    records = cl.link(kzh, so)
    assert [record["Статус"] for record in records] == [cl.ONLY_SO]
    assert records[0]["МаркаКЖ"] == "" and records[0]["КЖ_м"] == 0.0


def test_so_row_without_section_is_not_linked():
    """Пункт спецификации без сечения в связь не идёт: строка журнала — «только в КЖ»."""
    kzh = [{"Марка": "ВВГнг(А)-LS", "Сечение": "3х2,5", "Длина": "10"}]
    so = [{"Наименование": "Кабель ВВГнг(А)-LS", "Тип": "ВВГнг(А)-LS", "Ед": "м", "Кол": "10"}]
    assert cl.so_groups(so) == {}
    assert [record["Статус"] for record in cl.link(kzh, so)] == [cl.ONLY_KZH]


def test_kzh_without_section_links_by_mark_words():
    """У журнала нет жильности — пара ищется по словам марки, если кандидат единственный."""
    kzh = [{"Марка": "ТППнг(А)-HF", "Сечение": "", "Длина": "100"}]
    so = [{"Наименование": "Кабель телефонный", "Тип": "ТППнг(А)-HF 20х2х0,64",
           "Ед": "м", "Кол": "100"}]
    records = cl.link(kzh, so)
    assert [(record["Статус"], record["Режим"]) for record in records] == [("объёмы совпали", "слова")]
    assert records[0]["Сечение"] == ""
    assert records[0]["КлючСО"] == cl.normalize_mark("ТППнг(А)-HF") + "|20x2x0.64"


def test_mark_from_name_without_section_takes_first_mark_word():
    """Без сечения марка — первое значимое слово наименования, служебные пропускаются.

    Хвост марки (`HF` после скобок) в этом случае теряется: ветка вызывается, только
    когда сечение есть в типе, а в наименовании его нет, и тогда марка уже взята из
    типа. Тест фиксирует поведение самой функции (двойники латиницы переводятся:
    `н` -> `h`).
    """
    assert cl.mark_from_name("Кабель силовой ППГнг(А)-HF") == "ппгhг"
    assert cl.mark_from_name("Кабель силовой OKL-5") == "okl5"
    assert cl.mark_from_name("Провод ПуГВ") == cl.normalize_mark("ПуГВ")
    assert cl.mark_from_name("Кабель силовой") == ""
    assert cl.mark_from_name("") == ""


def test_meters_text_for_notes():
    """Метры в тексте замечаний `Ошибок`: целое без дробей, дробное — с запятой."""
    assert cl.meters(10) == "10"
    assert cl.meters(12.5) == "12,5"
    assert cl.meters(0.125) == "0,125"
    assert cl.meters("2 000") == "2000"
    assert cl.meters(None) == "0"


# Комплект книги `КЖ+СО`: шифр, номер изменения и дата у журнала и спецификации одни.
LINK_KIT = "ЕСТ-ПМ-80825-Р-9-ЭС1"


def _kzh_row(code, mark, section, length, start="Щит", end="Прибор"):
    """Строка журнала: обозначение, трасса, марка, жильность и длина."""
    return {"ОбозначениеКабеляПро": code, "Трасса|Начало": start, "Трасса|Конец": end,
            "УчастокТрассыКаб": "", "КабельПровод|ПоПроекту|Марка": mark,
            "КабельПровод|ПоПроекту|КолЧислоИСечЖил": section,
            "КабельПровод|ПоПроекту|ДлинаМ": length}


def _so_row(number, name, typ, qty, unit="м"):
    """Строка спецификации: номер пункта, наименование, тип с маркой, единица и количество."""
    return {"NПП": str(number), "НаименованиеИТехХар": name,
            "ТипМаркаОбозначение": typ, "ЕдИзм": unit, "КолВо": qty}


def _sheet_records(sheet):
    """Строки листа книги словарями по шапке (значения как в книге)."""
    header = [cell.value for cell in sheet[1]]
    return [dict(zip(header, [cell.value for cell in row]))
            for row in sheet.iter_rows(min_row=2)]


def _pivot_by_mark(sheet):
    """Сводная книги по (марка, сечение) и строка «Общий итог».

    Строка марки — нулевой уровень `Структуры`, её сечения — первый; заголовки
    итогов («Итог по марке …», «Общий итог») в группы не идут.
    """
    from core import pivot

    groups, current, total = {}, "", []
    for index, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
        label = str(row[0] or "")
        if label.startswith(pivot.TOTAL_LABEL):
            total = list(row[1:])
        elif sheet.row_dimensions[index].outline_level == 0:
            if not label.startswith(pivot.SUBTOTAL_LABEL):
                current = label
        else:
            groups[(current, label)] = list(row[1:])
    return groups, total


def _expected_pivot(records):
    """Пересчёт сводной из пар `Итоговой`: (марка, сечение) → метры и число пар."""
    groups: dict[tuple[str, str], list[float]] = {}
    for record in records:
        key = (record["МаркаКЖ"] or cl.EMPTY_MARK, record["Сечение"] or cl.EMPTY_SECTION)
        entry = groups.setdefault(key, [0.0, 0.0, 0.0, 0])
        entry[0] += record["КЖ_м"]
        entry[1] += record["СО_м"]
        entry[2] += record["Разница"]
        entry[3] += 1
    return groups, [sum(entry[index] for entry in groups.values()) for index in range(4)]


def test_cable_link_book_sheets_agree(tmp_path):
    """Книга `КЖ+СО` целиком: пары, отладочные листы, сводная, `Ошибки` и записи `links`.

    Комплект собран так, чтобы были все статусы связи: три пары «объёмы совпали» (одна — с
    повтором обозначения в журнале), «в КЖ больше», «в СО больше», «марка отличается»
    (марки разные, а сечение и объём совпали), «только в КЖ» и «только в СО».
    Строка журнала без марки в связь не идёт — её нет и в `Данные`.
    """
    import openpyxl

    from api.controller import Controller
    from core import database, documents_store, kit_report

    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        kzh_id = _add_sheet_document(connection, "кж.doc", "КЖ", [
            _kzh_row("КЛ-1", "ВВГнг(А)-LS", "3х2,5", "10"),
            _kzh_row("КЛ-2", "ВВГнг(А)-LS", "5х1,5", "20"),
            _kzh_row("КЛ-3", "ППГнг(А)-HF", "3х1,5", "5"),
            _kzh_row("КЛ-3", "ППГнг(А)-HF", "3х1,5", "2", start="Шкаф"),
            _kzh_row("КЛ-4", "ПвБПнг(А)-HF", "3х1,5", "6"),
            _kzh_row("КЛ-5", "КСБнг(А)-FRHF", "4х2х0,5", "70"),
            _kzh_row("КЛ-6", "", "2х1", "8"),
            _kzh_row("КЛ-7", "ВВГнг(А)-LS", "5х6", "12"),
            _kzh_row("КЛ-8", "ВВГнг(А)-LS", "3х4", "5"),
        ], kit=LINK_KIT)
        so_id = _add_sheet_document(connection, "со.doc", "СО", [
            _so_row(1, "Кабель ВВГнг(А)-LS", "ВВГнг(А)-LS 3х2,5", "10"),
            _so_row(2, "Кабель ВВГнг(А)-LS", "ВВГнг(А)-LS 5х1,5", "15"),
            _so_row(3, "Кабель ППГнг(А)-HF", "ППГнг(А)-HF 3х1,5", "7"),
            _so_row(4, "Кабель ПвБПнг(А)-HF", "ПвБПнг(А)-HF 3х1,5", "6"),
            _so_row(5, "Кабель", "КПСнг(А)-FRHF 4х2х0,5", "70"),
            _so_row(6, "Кабель ВВГнг(А)-LS", "ВВГнг(А)-LS 3х4", "8"),
            _so_row(7, "Провод ПуГВ", "ПуГВ 1х2,5", "3"),
        ], kit=LINK_KIT)
    finally:
        connection.close()

    result = Controller(db).build_reports([kzh_id, so_id])
    assert result["status"] == "ok"
    book = next(item for item in result["books"] if item["doc_type"] == "КЖ+СО")
    assert book["links"]["source_ids"] == [kzh_id]
    assert book["links"]["target_ids"] == [so_id]
    assert book["rows"] == 9  # 7 строк пар (пара с повтором раскрыта) и «только …»

    workbook = openpyxl.load_workbook(book["path"])
    try:
        assert workbook.sheetnames == [
            "Метаданные", "Данные", "Итоговая", "Сводная",
            "Пересечение", "Только_в_СО", "Только_в_КЖ", "Ошибки"]
        # `Итоговая`: пары по марке и сечению в порядке документов, затем «только …»
        summary = _sheet_records(workbook["Итоговая"])
        pairs = [(row["Статус"], row["МаркаКЖ"] or "", row["Сечение"]) for row in summary]
        assert pairs == [
            ("объёмы совпали", "ВВГнг(А)-LS", "3x2.5"),
            ("в КЖ больше", "ВВГнг(А)-LS", "5x1.5"),
            ("объёмы совпали", "ППГнг(А)-HF", "3x1.5"),
            ("объёмы совпали", "ПвБПнг(А)-HF", "3x1.5"),
            ("в СО больше", "ВВГнг(А)-LS", "3x4"),
            ("марка отличается", "КСБнг(А)-FRHF", "4x2x0.5"),
            ("только в КЖ", "ВВГнг(А)-LS", "5x6"),
            ("только в СО", "", "1x2.5"),
        ]
        assert [(row["КЖ_м"], row["СО_м"]) for row in summary] == [
            (10, 10), (20, 15), (7, 7), (6, 6), (5, 8), (70, 70), (12, 0), (0, 3)]

        # `Данные` — строки журнала против строк спецификации: у пары марки совпадают
        data = _sheet_records(workbook["Данные"])
        assert len(data) == 9
        assert not [row for row in data if row["ОбозначениеКабеляПро"] == "КЛ-6"]
        for row in data:
            if row["Режим"] in ("ключ", "слова"):
                assert cl.normalize_mark(row["КабельПровод|ПоПроекту|Марка"]) == \
                    cl.normalize_mark(row["СО_ТипМаркаОбозначение"])
        # повтор обозначения получает `Код позиции`, строки пары раскрыты обе
        codes = [row["Код позиции"] for row in data if row["ОбозначениеКабеляПро"] == "КЛ-3"]
        assert codes == ["КЛ-3", "КЛ-3#2"]

        # отладочные листы — выборки строк `Данных`
        assert len(_sheet_records(workbook["Пересечение"])) == 7
        assert len(_sheet_records(workbook["Только_в_СО"])) == 1
        assert len(_sheet_records(workbook["Только_в_КЖ"])) == 1

        # `Сводная` = суммы `Итоговой`: марка → сечение, итоги марок и «Общий итог»
        pivot_rows, total = _pivot_by_mark(workbook["Сводная"])
        expected_rows, expected_total = _expected_pivot(summary)
        assert pivot_rows == expected_rows
        assert total == expected_total == [130, 119, 11, 8]
        assert (cl.EMPTY_MARK, "1x2.5") in pivot_rows

        # `Ошибки`: пары со статусом, отличным от «объёмы совпали», и повторы обозначений
        assert [cell.value for cell in workbook["Ошибки"][1]] == \
            list(kit_report.CABLE_LINK_ERRORS_HEADER)
        errors = _sheet_records(workbook["Ошибки"])
        label, note = kit_report.CABLE_LINK_ERRORS_HEADER
        notes = {row[label]: row[note] for row in errors}
        assert len(errors) == 6 and notes == {
            "ВВГнг(А)-LS 5x1.5": "в КЖ больше: 20 м в КЖ, 15 м в СО",
            "ВВГнг(А)-LS 3x4": "в СО больше: 5 м в КЖ, 8 м в СО",
            "КСБнг(А)-FRHF 4x2x0.5": "марка отличается: 70 м в КЖ, 70 м в СО",
            "ВВГнг(А)-LS 5x6": "только в КЖ: 12 м в КЖ, 0 м в СО",
            "1x2.5": "только в СО: 0 м в КЖ, 3 м в СО",
            "КЛ-3": "кж.doc: обозначение повторяется — 2 позиции (т. 1/3, т. 1/4; "
                    "разные кабели под одним номером)",
        }
    finally:
        workbook.close()

    # Итог связи уходит в `links`: число пар и счётчики по статусам
    connection = database.init_db(db)
    try:
        links = documents_store.list_links(connection, link_type=cl.LINK_TYPE)
    finally:
        connection.close()
    assert len(links) == 1
    assert links[0]["key_data"] == {
        "records": 8,
        "statuses": {"в КЖ больше": 1, "в СО больше": 1, "марка отличается": 1,
                     "объёмы совпали": 3, "только в КЖ": 1, "только в СО": 1},
    }


def test_unresolved_headers_are_unique_by_document(tmp_path):
    """Заголовки без роли: по документам без повторов, битые метаданные сборку не ломают."""
    from core import database, kit_report

    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        first = database.add_file(connection, "h_a", "/x/A/ИЗМ0/а.doc", "а.doc",
                                  {"doc_type": "КЖ"})
        second = database.add_file(connection, "h_b", "/x/B/ИЗМ0/б.doc", "б.doc",
                                   {"doc_type": "КЖ"})
        broken = database.add_file(connection, "h_c", "/x/C/ИЗМ0/в.doc", "в.doc",
                                   {"doc_type": "КЖ"})
        database.update_file_meta_by_id(
            connection, first, {"mapping_unresolved": ["Трасса|Участок", "Хвост"]})
        database.update_file_meta_by_id(
            connection, second, {"mapping_unresolved": ["Хвост", "Лоток"]})
        connection.execute("UPDATE files SET meta_json = ? WHERE id = ?",
                           ("{битый json", broken))
        connection.commit()
        names = kit_report._unresolved_headers(
            connection, [first, second, broken, first])
    finally:
        connection.close()
    assert names == ["Трасса|Участок", "Хвост", "Лоток"]

