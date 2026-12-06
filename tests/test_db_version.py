"""Версия схемы БД: `init_db` создаёт текущую схему, а чужую — отклоняет.

Миграций нет: БД пересобирается (`docs/ARCHITECTURE.md`), поэтому старый файл
даёт понятную ошибку вместо тихой правки таблиц.
"""

from __future__ import annotations

import sqlite3

import pytest

from core import database as db

TABLES = {"files", "schemas", "kits", "document_tables", "document_rows",
          "reports", "report_sources", "links", "resolutions"}


def test_init_sets_current_version_and_creates_tables(tmp_path):
    con = db.init_db(str(tmp_path / "t.db"))
    assert con.execute("PRAGMA user_version").fetchone()[0] == db.SCHEMA_VERSION
    tables = {row["name"] for row in con.execute(
        "SELECT name FROM sqlite_master WHERE type = 'table'")}
    assert TABLES <= tables


def test_init_opens_empty_file_and_is_repeatable(tmp_path):
    path = str(tmp_path / "t.db")
    first = db.init_db(path).execute("SELECT COUNT(*) FROM files").fetchone()[0]
    second = db.init_db(path).execute("SELECT COUNT(*) FROM files").fetchone()[0]
    assert first == 0 and second == 0


def test_init_refuses_old_version(tmp_path):
    path = str(tmp_path / "old.db")
    old = sqlite3.connect(path)
    old.execute("CREATE TABLE files (id INTEGER PRIMARY KEY, path TEXT)")
    old.execute("INSERT INTO files (path) VALUES ('a.docx')")
    old.execute("PRAGMA user_version = 8")
    old.commit()
    old.close()

    with pytest.raises(RuntimeError) as excinfo:
        db.init_db(path)
    assert "user_version = 8" in str(excinfo.value)
    assert "пересборкой" in str(excinfo.value)

    check = sqlite3.connect(path)
    assert check.execute("PRAGMA user_version").fetchone()[0] == 8
    assert {row[0] for row in check.execute(
        "SELECT name FROM sqlite_master WHERE type = 'table'")} == {"files"}
    assert check.execute("SELECT COUNT(*) FROM files").fetchone()[0] == 1
    check.close()


def test_init_refuses_zero_version_with_unknown_tables(tmp_path):
    """user_version = 0 — новый файл только без таблиц: чужой DDL не трогаем."""
    path = str(tmp_path / "v0.db")
    old = sqlite3.connect(path)
    old.execute("CREATE TABLE header_synonyms (id INTEGER PRIMARY KEY)")
    old.commit()
    old.close()

    with pytest.raises(RuntimeError):
        db.init_db(path)


def test_no_migration_helpers_left():
    assert not hasattr(db, "migrate_v9")
    assert not hasattr(db, "migrate_v10")
