"""«Сформировать запросы»: копия шаблона ВОР со списком файлов из БД."""

from __future__ import annotations

import os
import zipfile

import pytest

from api.controller import Controller
from core import database, documents_store, query_builder

TEMPLATE = query_builder.TEMPLATES["ВОР"]["path"]
pytestmark = pytest.mark.skipif(not os.path.isfile(TEMPLATE), reason="нет шаблона ВОР")


def test_analyze_headers_reads_db_headers(tmp_path):
    """Шапки для анализа берутся из таблиц документа в БД."""
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        file_id = database.add_file(connection, "q" * 64, str(tmp_path / "q.docx"), "q.docx",
                                    {"doc_code": "ЕСТ-ПМ-1-СС.ВОР", "doc_type": "ВОР"})
        documents_store.save_document_tables(connection, file_id, [{
            "table_no": 1,
            "headers": ["№ п/п", "Совершенно неизвестный заголовок"],
            "canonical_headers": ["NПП", ""],
            "rows": [{"row_index": 1, "cells": ["1", "Работа"], "canonical": {"NПП": "1"}}],
        }])
    finally:
        connection.close()

    result = query_builder.analyze_headers([file_id], db)
    headers = {item["header"] for item in result["unresolved"]}
    assert "Совершенно неизвестный заголовок" in headers
    assert "№ п/п" not in headers


def test_build_single_type_skips_file_without_data(tmp_path):
    db = str(tmp_path / "t.db")
    file_id = _add(db, tmp_path, "nodata.docx", with_data=False)
    result = query_builder.build_queries([file_id], db, out_dir=str(tmp_path / "out"))
    assert result["books"] == []
    assert "нет сохранённых данных" in result["skipped"][0]["reason"]


def _add(db, tmp_path, name, doc_type="ВОР", tables=(1,), with_data=True, revision="1",
         headers=None, **extra):
    connection = database.init_db(db)
    try:
        file_id = database.add_file(
            connection, "h_" + name, str(tmp_path / name), name,
            {"doc_code": f"ЕСТ-ПМ-1-СС.{doc_type}", "project_code": "ЕСТ-ПМ", "section_code": "1-СС",
             "doc_type": doc_type, "revision": revision, "revision_date": "2026-05-07",
             "sheet": 1, "sheets_total": 5, "stamp_status": "OK"},
        )
        if with_data:
            names = list(headers or ["a", "b"])
            documents_store.save_document_tables(connection, file_id, [{
                "table_no": number,
                "headers": names,
                "canonical_headers": [""] * len(names),
                "rows": [{"row_index": 1, "cells": [str(number), name], "canonical": {}}],
            } for number in tables])
        return file_id
    finally:
        connection.close()


def _ctl(tmp_path, monkeypatch):
    monkeypatch.setattr(query_builder, "QUERIES_DIR", str(tmp_path / "out"))
    db = str(tmp_path / "t.db")
    return Controller(db), db


def _table(path):
    import openpyxl
    wb = openpyxl.load_workbook(path)
    ws = wb["СписокВОР"]
    ref = ws.tables["СписокВОР"].ref
    rows = [[c.value for c in r] for r in ws[ref]]
    return ref, rows[0], rows[1:]


def test_build_fills_table_one_row_per_table(tmp_path, monkeypatch):
    ctl, db = _ctl(tmp_path, monkeypatch)
    a = _add(db, tmp_path, "a.docx", tables=(1, 2))
    b = _add(db, tmp_path, "b.docx")
    opened = []
    result = ctl.build_queries([a, b], opener=opened.append)
    assert result["status"] == "ok" and result["skipped"] == []
    book = result["books"][0]
    assert (book["files"], book["rows"]) == (2, 3) and opened == [book["path"]]

    ref, header, rows = _table(book["path"])
    assert ref == "A15:R18"
    assert header[:5] == ["ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "КлючФайла", "Загружать"]
    first = dict(zip(header, rows[0]))
    assert first["ШифрПроекта"] == "ЕСТ-ПМ-1-СС"  # без «.ВОР», как в шаблоне
    assert first["НомИзмПроекта"] == 1 and first["Загружать"] == 1
    assert first["ДатаИзм"].strftime("%Y-%m-%d") == "2026-05-07"
    assert first["КлючФайла"] == f"{a}_table_1"
    assert first["ИмяФайла"] == "a.docx" and first["Таблица"] == 1
    assert [r[header.index("Таблица")] for r in rows] == [1, 2, 1]


def test_build_keeps_power_query_and_other_sheets(tmp_path, monkeypatch):
    ctl, db = _ctl(tmp_path, monkeypatch)
    book = ctl.build_queries([_add(db, tmp_path, "a.docx")], opener=lambda p: None)["books"][0]["path"]
    with zipfile.ZipFile(TEMPLATE) as src, zipfile.ZipFile(book) as dst:
        assert src.namelist() == dst.namelist()
        changed = {n for n in src.namelist() if src.read(n) != dst.read(n)}
    # меняются только листы, таблицы листов, styles.xml (стиль «дата») и connections.xml
    # (снимается `refreshOnLoad` — книга открывается с готовыми данными модели)
    assert changed and all(n.startswith(("xl/worksheets/", "xl/tables/", "xl/styles.xml",
                                         "xl/connections.xml"))
                           for n in changed)
    with zipfile.ZipFile(book) as dst:
        assert "refreshOnLoad" not in dst.read("xl/connections.xml").decode("utf-8")
    # блок Power Query и настройки книги остаются частями шаблона
    assert not any(n.startswith(("customXml/", "xl/queryTables/")) for n in changed)


def _reference(path):
    import openpyxl
    ws = openpyxl.load_workbook(path)["Справочники"]
    ref = ws.tables["СправочникКолонок"].ref
    rows = [[c.value for c in r] for r in ws[ref]]
    return ref, {role: [r[i] for r in rows[1:] if r[i]] for i, role in enumerate(rows[0])}


def test_reference_gets_variants_from_db_headers(tmp_path, monkeypatch):
    ctl, db = _ctl(tmp_path, monkeypatch)
    file_id = _add(db, tmp_path, "a.docx", headers=[
        "№ п/п", "№ в ЛСР", "Наименование работ", "Ед. изм.", "Кол-во", "Мой столбец"])
    result = ctl.build_queries([file_id], opener=lambda p: None)
    book = result["books"][0]
    assert book["unresolved_headers"] == ["Мой столбец"]
    ref, roles = _reference(book["path"])
    assert ref == "A1:G%d" % max(2, 1 + max(len(v) for v in roles.values()))
    assert "№ п/п" in roles["NПП"] and "№ в ЛСР" in roles["NВЛСР"]  # NЛСР -> роль шаблона
    assert "Кол-во" in roles["КолВо"] and "Ед. изм." in roles["ЕдИзм"]
    # варианты шаблона не потеряны и не дублируются
    assert len(roles["КолВо"]) == len(set(roles["КолВо"]))


def test_build_skips_other_types_and_files_without_data(tmp_path, monkeypatch):
    ctl, db = _ctl(tmp_path, monkeypatch)
    ok = _add(db, tmp_path, "a.docx")
    svor = _add(db, tmp_path, "s.docx", doc_type="СВОР")
    no_data = _add(db, tmp_path, "n.docx", with_data=False)
    result = ctl.build_queries([ok, svor, no_data], opener=lambda p: None)
    assert result["status"] == "ok" and result["books"][0]["files"] == 1
    reasons = {s["id"]: s["reason"] for s in result["skipped"]}
    assert "СВОР" in reasons[svor]
    assert "нет сохранённых данных" in reasons[no_data]


def test_build_errors_when_nothing_suitable(tmp_path, monkeypatch):
    ctl, db = _ctl(tmp_path, monkeypatch)
    assert ctl.build_queries([])["status"] == "error"
    result = ctl.build_queries([_add(db, tmp_path, "s.docx", doc_type="СВОР")])
    assert result["status"] == "error" and "СВОР" in result["message"]


def test_non_numeric_revision_written_as_text(tmp_path, monkeypatch):
    ctl, db = _ctl(tmp_path, monkeypatch)
    file_id = _add(db, tmp_path, "x.docx", revision="Х")
    book = ctl.build_queries([file_id], opener=lambda p: None)["books"][0]["path"]
    _ref, header, rows = _table(book)
    assert rows[0][header.index("НомИзмПроекта")] == "Х"
