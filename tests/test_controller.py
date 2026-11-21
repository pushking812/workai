"""API-слой (Этап 3.6) и остановка долгого поиска (Этап 3.7)."""

from __future__ import annotations

import time

import os

from api import controller
from api.controller import Controller
from core import database, documents_store, query_builder
from core.search.manager import SearchManager
from core.search.registrar import FileRegistrar
from core.search.tasks import TaskManager


def _make(tmp_path, delay=0.0):
    db = str(tmp_path / "t.db")

    def reader(path):
        if delay:
            time.sleep(delay)
        name = path.replace("\\", "/").split("/")[-1]
        return {
            "doc_code": f"CODE-{name}",
            "revision": "0",
            "revision_date": "2025-08-01",
            "stamp_status": "OK",
        }

    registrar = FileRegistrar(db, reader)
    tasks = TaskManager(db, saver=lambda document, connection, exports_dir: {
        "tables": 1, "rows": 1, "csv_path": "x.csv",
    })
    return Controller(db, SearchManager(), tasks, registrar), db


def test_start_search_blocking_and_files(tmp_path):
    folder = tmp_path / "docs"
    folder.mkdir()
    for i in range(3):
        (folder / f"f{i}_ВОР.docx").write_bytes(bytes([i]))
    ctl, _ = _make(tmp_path)
    assert ctl.start_search([str(folder)], "*ВОР*", background_mode=False) == {"status": "started"}
    status = ctl.get_status()
    assert status["search"]["total_found"] == 3
    assert not status["search"]["running"]
    data = ctl.get_files()
    assert len(data["files"]) == 3
    assert {i["ui_status"] for i in data["found"]} == {"FOUND"}


def test_start_search_validation_and_double_start(tmp_path):
    ctl, _ = _make(tmp_path, delay=0.2)
    assert ctl.start_search([])["status"] == "error"
    folder = tmp_path / "docs"
    folder.mkdir()
    (folder / "a.docx").write_bytes(b"a")
    assert ctl.start_search(str(folder))["status"] == "started"
    assert ctl.start_search(str(folder))["status"] == "already_running"
    ctl.search.wait(10)


def test_process_selected_saves_files(tmp_path):
    folder = tmp_path / "docs"
    folder.mkdir()
    (folder / "a.docx").write_bytes(b"a")
    ctl, db = _make(tmp_path)
    ctl.start_search(str(folder), background_mode=False)
    ids = [f["id"] for f in ctl.get_files()["files"]]
    assert ctl.process_selected(ids) == {"status": "started", "queued": 1}
    assert ctl.tasks.wait(10)
    assert ctl.get_status()["tasks"]["processed"] == 1


def test_get_files_links_documents_to_kits(tmp_path):
    folder = tmp_path / "docs"
    folder.mkdir()
    (folder / "a.docx").write_bytes(b"a")
    ctl, db = _make(tmp_path)
    ctl.start_search(str(folder), background_mode=False)
    rows = ctl.get_files()["files"]
    assert rows and rows[0]["kit_id"]
    ctl.get_files()  # повторное чтение не должно создавать дубли комплектов
    connection = database.init_db(db)
    try:
        kits = connection.execute("SELECT COUNT(*) FROM kits").fetchone()[0]
        linked = connection.execute("SELECT COUNT(*) FROM files WHERE kit_id IS NOT NULL").fetchone()[0]
    finally:
        connection.close()
    assert kits == 1 and linked == 1


def test_get_files_returns_kits_and_reports(tmp_path):
    folder = tmp_path / "docs"
    folder.mkdir()
    (folder / "a.docx").write_bytes(b"a")
    ctl, db = _make(tmp_path)
    ctl.start_search(str(folder), background_mode=False)
    data = ctl.get_files()
    assert "kits" in data and "reports" in data
    assert data["kits"] and data["kits"][0]["files_count"] == 1
    assert data["reports"] == []


def test_open_and_delete_report(tmp_path):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        file_id = database.add_file(connection, "c" * 64, "/x/a.docx", "a.docx", {"doc_type": "ВОР"})
        book = tmp_path / "report.xlsx"
        book.write_bytes(b"book")
        report_id = documents_store.add_report(connection, "ВОР", [file_id], file_path=str(book))
    finally:
        connection.close()
    opened = []
    assert ctl.open_report(report_id, opener=opened.append)["status"] == "ok"
    assert opened == [str(book)]

    result = ctl.delete_report(report_id)
    assert result == {"status": "ok", "file_removed": True, "reverted": []}
    assert not book.exists()
    connection = database.init_db(db)
    try:
        assert documents_store.get_report(connection, report_id) is None
    finally:
        connection.close()


def test_delete_report_with_processing_data_reverts_documents(tmp_path):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        file_id = database.add_file(connection, "d" * 64, "/x/b.docx", "b.docx", {"doc_type": "ВОР"})
        documents_store.save_document_tables(connection, file_id, [{
            "table_no": 1, "headers": ["№ п/п"], "canonical_headers": ["NПП"],
            "rows": [{"row_index": 1, "row_no_original": "1", "cells": ["1"], "canonical": {"NПП": "1"}}],
        }])
        report_id = documents_store.add_report(connection, "ВОР", [file_id], file_path=None)
    finally:
        connection.close()

    result = ctl.delete_report(report_id, with_processing_data=True)
    assert result["status"] == "ok" and result["reverted"] == [file_id]
    connection = database.init_db(db)
    try:
        assert documents_store.load_tables(connection, file_id) == []
        assert database.get_file_by_id(connection, file_id)["status"] == "SAVED"
    finally:
        connection.close()


def test_open_report_without_file_returns_error(tmp_path):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        file_id = database.add_file(connection, "e" * 64, "/x/c.docx", "c.docx", {"doc_type": "ВОР"})
        report_id = documents_store.add_report(connection, "ВОР", [file_id], file_path=str(tmp_path / "none.xlsx"))
    finally:
        connection.close()
    assert ctl.open_report(report_id, opener=lambda path: None)["status"] == "error"


def test_queries_mode_is_chosen_by_document_types(tmp_path, monkeypatch):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        vor = database.add_file(connection, "f" * 64, "/x/v.docx", "v.docx", {"doc_type": "ВОР"})
        spec = database.add_file(connection, "g" * 64, "/x/s.docx", "s.docx", {"doc_type": "СО"})
        only_vor = database.add_file(connection, "h" * 64, "/x/v2.docx", "v2.docx", {"doc_type": "ВОР"})
    finally:
        connection.close()
    seen = []

    def fake_build(ids, db_path, mode=None, **kwargs):
        seen.append(mode)
        return {"books": [{"path": "x.xlsx", "rows": 1}], "skipped": []}

    monkeypatch.setattr(controller.query_builder, "build_queries", fake_build)
    assert ctl.build_queries([vor, spec], opener=lambda path: None)["status"] == "ok"
    assert ctl.build_queries([only_vor], opener=lambda path: None)["status"] == "ok"
    assert seen == [query_builder.MODE_VOR_SO, query_builder.MODE_BY_TYPE]


def test_build_queries_recreates_missing_csv(tmp_path, monkeypatch):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        file_id = database.add_file(connection, "i" * 64, "/x/d.docx", "d.docx", {"doc_type": "ВОР"})
        documents_store.save_document_tables(connection, file_id, [{
            "table_no": 1, "headers": ["№ п/п"], "canonical_headers": ["NПП"],
            "rows": [{"row_index": 1, "row_no_original": "1", "cells": ["1"], "canonical": {"NПП": "1"}}],
        }])
    finally:
        connection.close()
    csv_dir = tmp_path / "csv"
    monkeypatch.setattr(controller.exports, "exports_dir_for", lambda *args, **kwargs: str(csv_dir))
    monkeypatch.setattr(controller.query_builder, "build_queries",
                        lambda *args, **kwargs: {"books": [], "skipped": []})
    ctl.build_queries([file_id], opener=lambda path: None)
    created = list(csv_dir.glob("*.csv"))
    assert created, "CSV должен собираться из данных БД, иначе книга запросов пропустит файл"


def test_get_files_reports_data_counts(tmp_path):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        file_id = database.add_file(connection, "j" * 64, "/x/e.docx", "e.docx", {"doc_type": "ВОР"})
        documents_store.save_document_tables(connection, file_id, [{
            "table_no": 1, "headers": ["№ п/п"], "canonical_headers": ["NПП"],
            "rows": [{"row_index": index, "cells": [str(index)], "canonical": {}} for index in (1, 2, 3)],
        }])
    finally:
        connection.close()
    item = next(row for row in ctl.get_files()["files"] if row["id"] == file_id)
    assert item["has_data"] is True
    assert item["data_tables"] == 1 and item["data_rows"] == 3


def test_build_pair_registers_reports_and_reuses_them(tmp_path, monkeypatch):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        kit_id = documents_store.get_or_create_kit(connection, "ЕСТ-ПМ-80825-Р-1-СДС", 0, "2026-09-17")
        vor = database.add_file(connection, "v" * 64, "/x/v.docx", "v.docx", {"doc_type": "ВОР"})
        spec = database.add_file(connection, "s" * 64, "/x/s.docx", "s.docx", {"doc_type": "СО"})
        documents_store.set_file_kit(connection, vor, kit_id)
        documents_store.set_file_kit(connection, spec, kit_id)
    finally:
        connection.close()

    calls: list[str | None] = []

    def fake_build(ids, db_path, mode=None, **kwargs):
        calls.append(mode)
        out = tmp_path / "out"
        out.mkdir(exist_ok=True)
        books = []
        for name in ("ВОР", "СО", "ВОР+СО"):
            path = out / f"{name}.xlsx"
            path.write_bytes(b"book")
            books.append({"doc_type": name, "path": str(path), "rows": 1})
        return {"books": books, "skipped": []}

    monkeypatch.setattr(controller.query_builder, "build_queries", fake_build)
    monkeypatch.setattr(controller.exports, "exports_dir_for", lambda *a, **k: str(tmp_path / "csv"))

    result = ctl.build_queries([vor, spec], opener=lambda path: None,
                              refresher=lambda paths: {"status": "ok"})
    assert result["status"] == "ok" and len(result["report_ids"]) == 3

    connection = database.init_db(db)
    try:
        reports = documents_store.list_reports(connection, kit_id=kit_id)
        assert {report["report_type"] for report in reports} == {"ВОР", "СО", "ВОР+СО"}
        assert all(report["kit_id"] == kit_id for report in reports)
        assert {row["status"] for row in database.list_files(connection)} == {"PROCESSED"}
    finally:
        connection.close()

    # повторный запуск без force: открывается готовый отчёт, книга не пересобирается
    calls.clear()
    opened: list[str] = []
    again = ctl.build_queries([vor, spec], opener=opened.append)
    assert again["reused"] is True and calls == []
    assert len(opened) == 3

    # force: пересборка
    third = ctl.build_queries([vor, spec], opener=lambda path: None, force=True,
                              refresher=lambda paths: {"status": "ok"})
    assert calls and third["status"] == "ok" and not third.get("reused")


def test_single_type_build_registers_one_report(tmp_path, monkeypatch):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        file_id = database.add_file(connection, "w" * 64, "/x/w.docx", "w.docx", {"doc_type": "ВОР"})
    finally:
        connection.close()
    out = tmp_path / "vor.xlsx"
    out.write_bytes(b"book")
    monkeypatch.setattr(controller.query_builder, "build_queries", lambda *a, **k: {
        "books": [{"doc_type": "ВОР", "path": str(out), "rows": 1}], "skipped": []})
    monkeypatch.setattr(controller.exports, "exports_dir_for", lambda *a, **k: str(tmp_path / "csv"))
    result = ctl.build_queries([file_id], opener=lambda path: None)
    connection = database.init_db(db)
    try:
        reports = documents_store.list_reports(connection)
        assert [report["report_type"] for report in reports] == ["ВОР"]
        assert reports[0]["source_document_ids"] == [file_id]
    finally:
        connection.close()
    assert result["status"] == "ok"


def test_stop_long_search_keeps_partial_result(tmp_path):
    folder = tmp_path / "big"
    folder.mkdir()
    for i in range(40):
        (folder / f"f{i}.docx").write_bytes(bytes([i]))
    ctl, db = _make(tmp_path, delay=0.1)
    assert ctl.start_search(str(folder))["status"] == "started"
    time.sleep(1)
    assert ctl.stop_search() == {"status": "stopping"}
    assert ctl.search.wait(10)
    status = ctl.get_status()["search"]
    assert status["stopped"] and not status["running"]
    connection = database.init_db(db)
    try:
        saved = len(database.list_files(connection))
    finally:
        connection.close()
    assert 0 < saved < 40
