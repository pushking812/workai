"""Слой хранения данных документа и отчётов (схема v9)."""

from __future__ import annotations

from core import database as db
from core import documents_store as store

KIT_PATH = r"C:\РД\ЕСТ-ПМ-80825-Р-1-СДС\ИЗМ1 - согласован\ВОР.docx"


def _connect(tmp_path):
    return db.init_db(str(tmp_path / "t.db"))


def _file(con, path=KIT_PATH, name="ВОР.docx", status="SAVED"):
    return db.add_file(con, "a" * 64, path, name, {"doc_code": "ЕСТ-ПМ-80825-Р-1-СДС.ВОР",
                                                   "revision": "1", "doc_type": "ВОР"}, status=status)


def _tables():
    return [
        {
            "table_no": 1,
            "headers": ["№ п/п", "Наименование работ", "Кол-во"],
            "canonical_headers": ["NПП", "НаименованиеРабот", "КолВо"],
            "stage_codes": ["П", "Р"],
            "rows": [
                {"row_index": 1, "row_no_original": "1", "cells": ["1", "Работа", "5"],
                 "canonical": {"NПП": "1", "НаименованиеРабот": "Работа", "КолВо": "5"}},
                {"row_index": 2, "cells": [], "canonical": {}, "is_empty": True},
                {"row_index": 3, "row_no_original": "2)", "cells": ["2)", "Другое", "7"],
                 "canonical": {"NПП": "2", "НаименованиеРабот": "Другое"}, "number_issue": "2)"},
            ],
        },
        {"table_no": 2, "headers": [], "canonical_headers": [], "rows": []},
    ]


def test_kit_is_created_once_and_files_are_linked(tmp_path):
    con = _connect(tmp_path)
    first = store.get_or_create_kit(con, "ЕСТ-ПМ-80825-Р-1-СДС", 1, "2026-09-17", r"C:\РД\kit")
    assert store.get_or_create_kit(con, "ЕСТ-ПМ-80825-Р-1-СДС", 1, "2026-09-17") == first
    assert store.get_kit(con, first)["folder"] == r"C:\РД\kit"

    file_id = db.add_file(con, "a" * 64, KIT_PATH, "ВОР.docx", {
        "doc_code": "ЕСТ-ПМ-80825-Р-1-СДС.ВОР", "revision": "1", "doc_type": "ВОР",
        "revision_date_source": "stamp", "stamp_date": "2026-09-17",
    }, status="SAVED")
    assert store.sync_kits(con) == 1
    kits = store.list_kits(con)
    assert len(kits) == 1 and kits[0]["files_count"] == 1
    assert db.get_file_by_id(con, file_id)["kit_id"] == first
    assert store.sync_kits(con) == 0  # повторно ничего не меняется


def test_save_and_load_tables_keeps_empty_rows(tmp_path):
    con = _connect(tmp_path)
    file_id = _file(con)
    ids = store.save_document_tables(con, file_id, _tables())
    assert len(ids) == 2
    tables = store.load_tables(con, file_id)
    assert [t["table_no"] for t in tables] == [1, 2]
    assert tables[0]["rows_count"] == 3
    document = store.load_document(con, file_id)
    assert document["canonical_headers"] == ["NПП", "НаименованиеРабот", "КолВо"]
    assert document["stage_codes"] == ["П", "Р"]
    assert [row["row_index"] for row in document["rows"]] == [1, 2, 3]
    assert document["rows"][1]["is_empty"] is True
    assert document["rows"][2]["number_issue"] == "2)"
    assert store.load_document(con, file_id, table_no=2)["rows"] == []


def test_resave_replaces_rows(tmp_path):
    con = _connect(tmp_path)
    file_id = _file(con)
    store.save_document_tables(con, file_id, _tables())
    store.save_document_tables(con, file_id, [_tables()[0]])
    assert len(store.load_tables(con, file_id)) == 1
    assert con.execute("SELECT COUNT(*) FROM document_rows").fetchone()[0] == 3


def test_report_key_and_update(tmp_path):
    con = _connect(tmp_path)
    first, second = _file(con), _file(con, path=KIT_PATH.replace("ВОР.docx", "СО.docx"), name="СО.docx")
    kit_id = store.get_or_create_kit(con, "ЕСТ-ПМ-80825-Р-1-СДС", 1, "2026-09-01")
    report_id = store.add_report(con, "ВОР+СО", [second, first], kit_id=kit_id,
                                 file_path="old.xlsx", algorithm_version="1")
    assert store.find_report(con, kit_id, "ВОР+СО", [first, second])["id"] == report_id
    again = store.add_report(con, "ВОР+СО", [first, second], kit_id=kit_id, file_path="new.xlsx")
    assert again == report_id
    report = store.get_report(con, report_id)
    assert report["file_path"] == "new.xlsx"
    assert report["algorithm_version"] == "1"
    assert report["source_document_ids"] == sorted([first, second])
    assert len(store.list_reports(con, kit_id=kit_id)) == 1
    assert store.find_report(con, kit_id, "ВОР", [first]) is None


def test_delete_report_removes_sources(tmp_path):
    con = _connect(tmp_path)
    file_id = _file(con)
    report_id = store.add_report(con, "ВОР", [file_id], file_path="x.xlsx")
    removed = store.delete_report(con, report_id)
    assert removed["report_type"] == "ВОР"
    assert con.execute("SELECT COUNT(*) FROM report_sources").fetchone()[0] == 0
    assert store.delete_report(con, report_id) is None


def test_links_and_resolutions(tmp_path):
    con = _connect(tmp_path)
    source, target = _file(con), _file(con, path=KIT_PATH.replace("ВОР", "СО"), name="СО.docx")
    store.add_link(con, source, target, "ВОР-СО", {"NПП": "14.12"})
    links = store.list_links(con, source_doc_id=source)
    assert links[0]["link_type"] == "ВОР-СО" and links[0]["key_data"] == {"NПП": "14.12"}
    store.add_resolution(con, "header", {"header": "x"}, file_id=source)
    assert store.list_resolutions(con, file_id=source)[0]["payload"] == {"header": "x"}


def test_delete_document_data_cleans_rows_links_and_sources(tmp_path):
    con = _connect(tmp_path)
    source, target = _file(con), _file(con, path=KIT_PATH.replace("ВОР", "СО"), name="СО.docx")
    store.save_document_tables(con, source, _tables())
    store.add_link(con, source, target, "ВОР-СО")
    report_id = store.add_report(con, "ВОР+СО", [source, target], file_path="r.xlsx")
    result = store.delete_document_data(con, source)
    assert result == {"tables": 2, "rows": 3, "links": 1, "report_sources": 1}
    assert store.load_tables(con, source) == []
    assert store.get_report(con, report_id) is not None
    assert store.list_links(con) == []
