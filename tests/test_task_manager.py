"""Очередь фоновых задач: сохранение данных документа в БД (переработка, этап 2)."""

from __future__ import annotations

from core import database, documents_store
from core.search.tasks import TaskManager

KIT_PATH = r"C:\РД\ЕСТ-ПМ-80825-Р-1-СДС\ВОР.docx"


def _db(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    return str(tmp_path / "t.db")


def _add(db, name, status="SAVED", current=1, path=None):
    conn = database.init_db(db)
    try:
        file_id = database.add_file(
            conn, "h_" + name, path or ("/x/" + name), name,
            {"doc_code": "ЕСТ-ПМ-80825-Р-1-СДС.ВОР", "revision": "0",
             "revision_date_source": "stamp", "stamp_date": "2026-09-17"},
            status=status,
        )
        database.set_is_current(conn, file_id, current)
        return file_id
    finally:
        conn.close()


def _row(db, file_id):
    conn = database.init_db(db)
    try:
        return database.get_file_by_id(conn, file_id)
    finally:
        conn.close()


def _tables_data(rows=2):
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


def _saver(rows=2, message=None, fail_on=None):
    def save(document, connection):
        if fail_on and document["filename"].endswith(fail_on):
            raise RuntimeError("boom")
        documents_store.save_document_tables(connection, document["id"], _tables_data(rows))
        return {"tables": 1, "rows": rows, "message": message}
    return save


def test_save_writes_data_and_continues_after_error(tmp_path, monkeypatch):
    db = _db(tmp_path, monkeypatch)
    good, bad, after = _add(db, "good"), _add(db, "bad"), _add(db, "after")
    manager = TaskManager(db, _saver(fail_on="bad"))
    assert manager.save_files([good, bad, after]) == 3
    assert manager.wait(10)

    assert _row(db, good)["status"] == "SAVED"
    assert _row(db, after)["status"] == "SAVED"
    assert _row(db, bad)["status"] == "ERROR"
    assert "boom" in _row(db, bad)["error_message"]
    connection = database.init_db(db)
    try:
        assert len(documents_store.load_tables(connection, good)) == 1
        assert documents_store.load_tables(connection, bad) == []
    finally:
        connection.close()
    status = manager.get_status()
    assert status["processed"] == 3 and status["pending"] == 0 and len(status["errors"]) == 1


def test_save_without_tables_is_error(tmp_path, monkeypatch):
    db = _db(tmp_path, monkeypatch)
    file_id = _add(db, "empty")
    manager = TaskManager(db, lambda document, connection: {"rows": 0})
    manager.save_files([file_id])
    assert manager.wait(10)
    row = _row(db, file_id)
    assert row["status"] == "ERROR" and "таблицы" in row["error_message"]


def test_unresolved_headers_do_not_change_status(tmp_path, monkeypatch):
    db = _db(tmp_path, monkeypatch)
    file_id = _add(db, "mapping")
    manager = TaskManager(db, _saver(message="не сопоставлены заголовки: Хвост"))
    manager.save_files([file_id])
    assert manager.wait(10)
    row = _row(db, file_id)
    assert row["status"] == "SAVED"
    assert "Хвост" in row["error_message"]


def test_save_links_document_to_kit(tmp_path, monkeypatch):
    db = _db(tmp_path, monkeypatch)
    file_id = _add(db, "kit", path=KIT_PATH)
    manager = TaskManager(db, _saver())
    manager.save_files([file_id])
    assert manager.wait(10)
    connection = database.init_db(db)
    try:
        kits = documents_store.list_kits(connection)
        assert len(kits) == 1 and kits[0]["files_count"] == 1
        assert _row(db, file_id)["kit_id"] == kits[0]["id"]
    finally:
        connection.close()


def test_restart_after_finish(tmp_path, monkeypatch):
    db = _db(tmp_path, monkeypatch)
    first, second = _add(db, "one"), _add(db, "two")
    manager = TaskManager(db, _saver())
    manager.save_files([first])
    assert manager.wait(10)
    manager.save_files([second])
    assert manager.wait(10)
    assert manager.get_status()["processed"] == 2


def test_errors_of_previous_batch_are_not_shown_again(tmp_path, monkeypatch):
    # Сбой чтения в одном пакете не должен всплывать в окне после каждого
    # следующего «Сформировать отчеты», когда документ уже сохранён.
    db = _db(tmp_path, monkeypatch)
    bad, other = _add(db, "bad"), _add(db, "other")
    manager = TaskManager(db, _saver(fail_on="bad"))
    manager.save_files([bad])
    assert manager.wait(10)
    assert len(manager.get_status()["errors"]) == 1

    manager.save_files([other])
    assert manager.wait(10)
    assert manager.get_status()["errors"] == []

    manager.save_files([other])  # данные в БД: в очередь ничего не встаёт
    assert manager.get_status()["errors"] == []


def test_document_with_data_is_not_saved_again(tmp_path, monkeypatch):
    db = _db(tmp_path, monkeypatch)
    file_id = _add(db, "done")
    manager = TaskManager(db, _saver())
    assert manager.save_files([file_id]) == 1
    assert manager.wait(10)
    assert manager.save_files([file_id]) == 0  # данные в БД, файл не менялся

    connection = database.init_db(db)
    try:
        documents_store.delete_document_data(connection, file_id)
    finally:
        connection.close()
    assert manager.save_files([file_id]) == 1  # данных нет — сохраняем заново
    assert manager.wait(10)


def test_error_status_is_saved_again(tmp_path, monkeypatch):
    db = _db(tmp_path, monkeypatch)
    file_id = _add(db, "retry", status="ERROR")
    manager = TaskManager(db, _saver())
    assert manager.save_files([file_id]) == 1
    assert manager.wait(10)
    assert _row(db, file_id)["status"] == "SAVED"
