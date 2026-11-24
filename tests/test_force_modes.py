"""Force-режимы и «Сформировать комплект» (переработка, этап 5).

Лёгкий режим — «Сформировать отчеты» с `force`: отчёты пересобираются из БД,
устаревшие записи по выделенным документам удаляются. Тяжёлый — «Сохранить» с
`force`: документ читается заново, его данные и связанные отчёты удаляются.
"""

from __future__ import annotations

from api import controller
from api.controller import Controller
from core import config, database, documents_store
from core.search.manager import SearchManager
from core.search.registrar import FileRegistrar
from core.search.tasks import TaskManager

KIT = "ЕСТ-ПМ-80825-Р-1-СДС"


def _tables(rows: int = 1) -> list[dict]:
    return [{
        "table_no": 1,
        "headers": ["№ п/п", "Наименование работ"],
        "canonical_headers": ["NПП", "НаименованиеРабот"],
        "rows": [
            {"row_index": index, "row_no_original": str(index),
             "cells": [str(index), "Работа"], "canonical": {"NПП": str(index)}}
            for index in range(1, rows + 1)
        ],
    }]


def _saver(calls: list[int] | None = None):
    def save(document, connection):
        if calls is not None:
            calls.append(int(document["id"]))
        documents_store.save_document_tables(connection, document["id"], _tables())
        return {"tables": 1, "rows": 1}

    return save


def _make(tmp_path, calls: list[int] | None = None):
    db = str(tmp_path / "t.db")

    def reader(path):
        name = path.replace("\\", "/").split("/")[-1]
        return {"doc_code": f"CODE-{name}", "revision": "0", "revision_date": "2025-08-01",
                "stamp_status": "OK"}

    tasks = TaskManager(db, saver=_saver(calls))
    return Controller(db, SearchManager(), tasks, FileRegistrar(db, reader)), db


def _add(db, name, status="SAVED", doc_type="ВОР"):
    connection = database.init_db(db)
    try:
        return database.add_file(
            connection, "h_" + name, f"/x/{name}", name,
            {"doc_code": f"{KIT}.{doc_type}", "doc_type": doc_type, "revision": "0",
             "revision_date_source": "stamp", "stamp_date": "2026-09-17"},
            status=status,
        )
    finally:
        connection.close()


def _add_with_csv(db, tmp_path, name, doc_type="ВОР"):
    """Документ комплекта с данными таблиц в БД (как после «Сохранить»)."""
    connection = database.init_db(db)
    try:
        file_id = database.add_file(
            connection, f"{name}-{KIT}", f"/x/{KIT}/ИЗМ0/{name}", name,
            {"doc_code": f"{KIT}.{doc_type}", "doc_type": doc_type, "revision": "0",
             "revision_date_source": "stamp", "stamp_date": "2026-09-17"},
        )
        documents_store.save_document_tables(connection, file_id, _tables())
        return file_id
    finally:
        connection.close()


def _fake_kit_books(tmp_path):
    def fake_build(groups, **kwargs):
        books = []
        for group in groups:
            folder = tmp_path / "books" / group["code"]
            folder.mkdir(parents=True, exist_ok=True)
            path = folder / f"{group['code']}.xlsx"
            path.write_bytes(b"book")
            for name in group["by_type"]:
                books.append({
                    "doc_type": name, "path": str(path), "rows": 1,
                    "kit": {"code": group["code"], "revision": group["revision"],
                            "date": group["date"]},
                    "kit_id": group["kit_id"], "kit_folder": str(folder),
                })
        return books

    return fake_build



def test_force_update_setting_is_normalized(tmp_path):
    path = str(tmp_path / "config.json")
    assert config.load_config(path)["force_update"] is False
    assert config.save_config({"force_update": True}, path)["force_update"] is True
    assert config.load_config(path)["force_update"] is True
    # Не bool — значение отбрасывается, остаётся False по умолчанию.
    assert config.save_config({"force_update": "да"}, path)["force_update"] is False


def test_save_files_force_requeues_saved_document(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    db = str(tmp_path / "t.db")
    file_id = _add(db, "done.docx")
    connection = database.init_db(db)
    try:
        documents_store.save_document_tables(connection, file_id, _tables())
    finally:
        connection.close()

    calls: list[int] = []
    manager = TaskManager(db, saver=_saver(calls))
    assert manager.save_files([file_id]) == 0  # данные уже есть
    assert manager.save_files([file_id], force=True) == 1
    assert manager.wait(10)
    assert calls == [file_id]


def test_process_selected_force_drops_reports_and_data(tmp_path):
    calls: list[int] = []
    ctl, db = _make(tmp_path, calls)
    book = tmp_path / "report.xlsx"
    book.write_bytes(b"book")
    file_id = _add(db, "a.docx", status="PROCESSED")
    connection = database.init_db(db)
    try:
        documents_store.save_document_tables(connection, file_id, _tables(rows=3))
        report_id = documents_store.add_report(connection, "ВОР", [file_id], file_path=str(book))
    finally:
        connection.close()

    assert ctl.process_selected([file_id], force=True) == {"status": "started", "queued": 1}
    assert ctl.tasks.wait(10)

    assert calls == [file_id]  # документ прочитан заново, хотя данные были
    assert not book.exists()  # книга устаревшего отчёта удалена
    connection = database.init_db(db)
    try:
        assert documents_store.get_report(connection, report_id) is None
        assert documents_store.list_reports(connection) == []
        assert database.get_file_by_id(connection, file_id)["status"] == "SAVED"
        tables = documents_store.load_tables(connection, file_id)
        assert len(tables) == 1 and tables[0]["rows_count"] == 1
    finally:
        connection.close()


def test_process_selected_without_force_keeps_reports(tmp_path):
    calls: list[int] = []
    ctl, db = _make(tmp_path, calls)
    file_id = _add(db, "b.docx", status="PROCESSED")
    connection = database.init_db(db)
    try:
        documents_store.save_document_tables(connection, file_id, _tables())
        report_id = documents_store.add_report(connection, "ВОР", [file_id])
    finally:
        connection.close()

    assert ctl.process_selected([file_id]) == {"status": "started", "queued": 0}
    connection = database.init_db(db)
    try:
        assert documents_store.get_report(connection, report_id) is not None
        assert database.get_file_by_id(connection, file_id)["status"] == "PROCESSED"
    finally:
        connection.close()


def test_build_reports_force_drops_stale_report(tmp_path, monkeypatch):
    ctl, db = _make(tmp_path)
    first = _add_with_csv(db, tmp_path, "vor1.docx")
    second = _add_with_csv(db, tmp_path, "vor2.docx")
    stale_book = tmp_path / "stale.xlsx"
    stale_book.write_bytes(b"stale")
    connection = database.init_db(db)
    try:
        stale_id = documents_store.add_report(connection, "ВОР", [first], file_path=str(stale_book))
    finally:
        connection.close()

    monkeypatch.setattr(controller.query_builder, "build_kit_books", _fake_kit_books(tmp_path))

    # Без force: старый отчёт на неполный набор источников остаётся, новый добавляется.
    first_run = ctl.build_reports([first, second])
    assert first_run["status"] == "ok"
    connection = database.init_db(db)
    try:
        assert documents_store.get_report(connection, stale_id) is not None
        assert len(documents_store.list_reports(connection)) == 2
    finally:
        connection.close()

    # С force: отчёт, который новый план не пересобирает, удаляется вместе с книгой.
    forced = ctl.build_reports([first, second], force=True)
    assert forced["status"] == "ok"
    assert not stale_book.exists()
    connection = database.init_db(db)
    try:
        assert documents_store.get_report(connection, stale_id) is None
        reports = documents_store.list_reports(connection)
        assert len(reports) == 1
        assert reports[0]["source_document_ids"] == sorted([first, second])
    finally:
        connection.close()


def test_build_reports_drop_stale_without_force(tmp_path, monkeypatch):
    """Настройка «Удалять устаревшие отчёты»: чистка идёт и без force, готовые не пересобираются."""
    ctl, db = _make(tmp_path)
    first = _add_with_csv(db, tmp_path, "vor1.docx")
    second = _add_with_csv(db, tmp_path, "vor2.docx")
    stale_book = tmp_path / "stale.xlsx"
    stale_book.write_bytes(b"stale")
    connection = database.init_db(db)
    try:
        stale_id = documents_store.add_report(connection, "ВОР", [first],
                                             file_path=str(stale_book))
    finally:
        connection.close()

    monkeypatch.setattr(controller.kit_report, "build_kit_reports", _fake_kit_books(tmp_path))
    result = ctl.build_reports([first, second], drop_stale=True)
    assert result["status"] == "ok"
    assert not stale_book.exists()
    connection = database.init_db(db)
    try:
        assert documents_store.get_report(connection, stale_id) is None
        reports = documents_store.list_reports(connection)
        assert len(reports) == 1
        assert reports[0]["source_document_ids"] == sorted([first, second])
    finally:
        connection.close()


def test_force_keeps_report_of_unselected_document(tmp_path, monkeypatch):
    ctl, db = _make(tmp_path)
    first = _add_with_csv(db, tmp_path, "vor1.docx")
    other = _add_with_csv(db, tmp_path, "vor2.docx")
    connection = database.init_db(db)
    try:
        untouched = documents_store.add_report(connection, "ВОР", [other])
    finally:
        connection.close()

    monkeypatch.setattr(controller.query_builder, "build_kit_books", _fake_kit_books(tmp_path))
    result = ctl.build_reports([first], force=True)
    assert result["status"] == "ok"

    connection = database.init_db(db)
    try:
        # Отчёт по документу вне выделения не тронут.
        assert documents_store.get_report(connection, untouched) is not None
    finally:
        connection.close()

