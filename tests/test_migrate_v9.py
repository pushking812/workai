"""Схема БД: данные документа, отчёты, связи (v9) и отказ от `files.csv_path` (v10)."""

from __future__ import annotations

import sqlite3

from core import database as db


def test_fresh_db_has_v9_tables_and_kit_column(tmp_path):
    con = db.init_db(str(tmp_path / "t.db"))
    names = {row["name"] for row in con.execute("SELECT name FROM sqlite_master WHERE type='table'")}
    assert {
        "kits", "document_tables", "document_rows", "reports",
        "report_sources", "links", "resolutions",
    } <= names
    columns = {row["name"] for row in con.execute("PRAGMA table_info(files)")}
    assert "kit_id" in columns
    assert "csv_path" not in columns  # v10: CSV в пайплайне больше нет
    assert con.execute("PRAGMA user_version").fetchone()[0] == db.SCHEMA_VERSION == 11


def test_old_v8_db_is_migrated_without_data_loss(tmp_path):
    path = str(tmp_path / "old.db")
    old = sqlite3.connect(path)
    old.execute(db.CREATE_FILES_TABLE.replace("    schema_hash     TEXT,\n", ""))
    old.execute("INSERT INTO files (hash, path, filename) VALUES ('h', 'p.docx', 'p.docx')")
    old.execute("PRAGMA user_version = 8")
    old.commit()
    old.close()

    con = db.init_db(path)
    tables = {row["name"] for row in con.execute("SELECT name FROM sqlite_master WHERE type='table'")}
    assert {"kits", "document_tables", "document_rows", "reports"} <= tables
    columns = {row["name"] for row in con.execute("PRAGMA table_info(files)")}
    assert {"schema_hash", "meta_json", "kit_id"} <= columns
    assert con.execute("SELECT COUNT(*) FROM files").fetchone()[0] == 1
    assert con.execute("PRAGMA user_version").fetchone()[0] == db.SCHEMA_VERSION


def test_old_v9_db_loses_csv_path_and_keeps_rows(tmp_path):
    """v9 -> v10: колонка `csv_path` удаляется, записи и данные документов остаются."""
    path = str(tmp_path / "v9.db")
    old = sqlite3.connect(path)
    old.execute(db.CREATE_FILES_TABLE.replace(
        "    meta_json       TEXT,\n", "    csv_path        TEXT,\n    meta_json       TEXT,\n"))
    old.execute("INSERT INTO files (hash, path, filename, csv_path)"
                " VALUES ('h', 'p.docx', 'p.docx', 'data/exports/app/h_table_1.csv')")
    old.execute("PRAGMA user_version = 9")
    old.commit()
    old.close()

    con = db.init_db(path)
    columns = {row["name"] for row in con.execute("PRAGMA table_info(files)")}
    assert "csv_path" not in columns
    assert con.execute("SELECT COUNT(*) FROM files").fetchone()[0] == 1
    assert con.execute("PRAGMA user_version").fetchone()[0] == db.SCHEMA_VERSION


def test_migrate_v9_is_repeatable(tmp_path):
    con = db.init_db(str(tmp_path / "t.db"))
    db.migrate_v9(con)
    db.migrate_v9(con)
    assert con.execute("PRAGMA user_version").fetchone()[0] == db.SCHEMA_VERSION
