"""Разбор документа в БД: роли заголовков, строки, метаданные (переработка, этап 2)."""

from __future__ import annotations

import contextlib

from core import database, documents_import, documents_store
from core.parsers.header_profiles import ParsedTable

KIT_PATH = r"C:\РД\ЕСТ-ПМ-80825-Р-1-СДС\ВОР.docx"


def _con(tmp_path):
    return database.init_db(str(tmp_path / "t.db"))


def _file(con):
    return database.add_file(con, "a" * 64, KIT_PATH, "ВОР.docx", {
        "doc_code": "ЕСТ-ПМ-80825-Р-1-СДС.ВОР", "revision": "0",
        "revision_date_source": "stamp", "stamp_date": "2026-09-17",
    })


def test_canonical_columns_from_dictionary(tmp_path):
    con = _con(tmp_path)
    canonical, unresolved = documents_import.canonical_columns(
        con, ["№ п/п", "Наименование работ", "Ед. изм.", "Количество", "Хвост"]
    )
    assert canonical[:4] == ["NПП", "НаименованиеРабот", "ЕдИзм", "КолВо"]
    assert unresolved == ["Хвост"]


def test_table_payload_keeps_empty_rows_and_number_issues(tmp_path):
    con = _con(tmp_path)
    parsed = ParsedTable(
        headers=["№ п/п", "Наименование работ"],
        rows=[["1", "Работа"], ["", ""], ["2)", "Другое"]],
        profile="generic",
        hierarchical=False,
        number_issues=["2)"],
    )
    payload, unresolved = documents_import.table_payload(con, parsed, 1)
    assert unresolved == []
    assert payload["canonical_headers"] == ["NПП", "НаименованиеРабот"]
    assert payload["rows"][0]["canonical"] == {"NПП": "1", "НаименованиеРабот": "Работа"}
    assert payload["rows"][1]["is_empty"] is True
    assert payload["rows"][2]["number_issue"] == "2)"


def test_ensure_csv_builds_files_from_db(tmp_path):
    from pathlib import Path

    con = _con(tmp_path)
    file_id = _file(con)
    documents_store.save_document_tables(con, file_id, [{
        "table_no": 1,
        "headers": ["№ п/п", "Наименование работ"],
        "canonical_headers": ["NПП", "НаименованиеРабот"],
        "rows": [
            {"row_index": 1, "row_no_original": "1", "cells": ["1", "Работа"],
             "canonical": {"NПП": "1"}},
            {"row_index": 2, "cells": [], "canonical": {}, "is_empty": True},
        ],
    }])
    document = database.get_file_by_id(con, file_id)
    joined = documents_import.ensure_csv(document, con, str(tmp_path / "csv"))

    files = joined.split(";")
    assert files and all(Path(path).is_file() for path in files)
    lines = Path(files[0]).read_text(encoding="utf-8-sig").splitlines()
    assert lines[0] == "№ п/п;Наименование работ"
    assert lines[1] == "1;Работа"
    assert lines[2].strip() == ""  # пустая строка сохраняется как пустая
    assert database.get_file_by_id(con, file_id)["csv_path"] == joined

    # второй вызов ничего не пересобирает: файл уже на диске
    assert documents_import.ensure_csv(database.get_file_by_id(con, file_id), con,
                                       str(tmp_path / "csv")) == joined


def _patch_parser(monkeypatch, tables):
    monkeypatch.setattr(documents_import, "extract_tables_from_docx", lambda path: tables)
    monkeypatch.setattr(
        documents_import, "numbering_fixed", lambda path: contextlib.nullcontext(path)
    )


def test_store_document_writes_tables_and_schema(tmp_path, monkeypatch):
    con = _con(tmp_path)
    file_id = _file(con)
    document = database.get_file_by_id(con, file_id)
    _patch_parser(monkeypatch, [[
        ["№ п/п", "Наименование работ", "Кол-во"],
        ["1", "Работа", "5"],
        ["2", "Другое", "7"],
    ]])
    summary = documents_import.store_document(document, con)
    assert summary["tables"] == 1 and summary["rows"] == 2 and summary["message"] is None

    data = documents_store.load_document(con, file_id)
    assert data["canonical_headers"][:3] == ["NПП", "НаименованиеРабот", "КолВо"]
    assert [row["row_no_original"] for row in data["rows"]] == ["1", "2"]
    assert data["rows"][0]["canonical"]["КолВо"] == "5"
    schema_hash = database.get_file_by_id(con, file_id)["schema_hash"]
    mapping = database.get_schema(con, schema_hash)["mapping"]
    assert mapping == {"NПП": "NПП", "НаименованиеРабот": "НаименованиеРабот", "КолВо": "КолВо"}
    assert con.execute("SELECT COUNT(*) FROM schemas").fetchone()[0] == 1


def test_store_document_without_tables_is_empty(tmp_path, monkeypatch):
    con = _con(tmp_path)
    file_id = _file(con)
    document = database.get_file_by_id(con, file_id)
    _patch_parser(monkeypatch, [])
    summary = documents_import.store_document(document, con)
    assert summary["rows"] == 0 and summary["message"] == "таблицы не извлечены"
    assert documents_store.load_tables(con, file_id) == []


def test_store_document_reports_unresolved_headers(tmp_path, monkeypatch):
    con = _con(tmp_path)
    file_id = _file(con)
    document = database.get_file_by_id(con, file_id)
    _patch_parser(monkeypatch, [[
        ["№ п/п", "Совершенно новый столбец"],
        ["1", "Работа"],
    ]])
    summary = documents_import.store_document(document, con)
    assert summary["rows"] == 1
    assert "Совершенно новый столбец" in summary["message"]

    row = database.get_file_by_id(con, file_id)
    meta = __import__("json").loads(row["meta_json"] or "{}")
    assert meta["mapping_unresolved"] == ["Совершенно новый столбец"]
    assert documents_store.load_document(con, file_id)["rows"][0]["cells"] == ["1", "Работа"]
