"""Разделение БД: справочник в data/reference.db, app.db — только документы."""
import os
import sqlite3
from pathlib import Path

import pytest

from core import database
from core import reference_store as rs
from scripts import move_reference_db as move_db

LEGACY_SCHEMA = (
    "CREATE TABLE ref_buildings (id INTEGER PRIMARY KEY AUTOINCREMENT,"
    " code TEXT NOT NULL UNIQUE, name TEXT NOT NULL DEFAULT '',"
    " full_name TEXT NOT NULL DEFAULT '', uid TEXT);",
    "CREATE TABLE ref_floors (id INTEGER PRIMARY KEY AUTOINCREMENT,"
    " building_id INTEGER NOT NULL, code TEXT NOT NULL, name TEXT NOT NULL DEFAULT '',"
    " ground TEXT NOT NULL DEFAULT '', note TEXT NOT NULL DEFAULT '', uid TEXT);",
    "CREATE TABLE ref_rooms (id INTEGER PRIMARY KEY AUTOINCREMENT,"
    " floor_id INTEGER NOT NULL, code TEXT NOT NULL, name TEXT NOT NULL DEFAULT '',"
    " ground TEXT NOT NULL DEFAULT '', area REAL, uid TEXT);",
    "CREATE TABLE ref_meta (key TEXT PRIMARY KEY, value TEXT);",
)
LEGACY_ROWS = (
    "INSERT INTO ref_buildings (id, code, name, full_name, uid)"
    " VALUES (1, 'ФСТ', 'ст.Фрунзенская', '', 'BLD-000001');"
    "INSERT INTO ref_floors (id, building_id, code, name, ground, note, uid)"
    " VALUES (1, 1, 'ПС', 'Этаж', 'подземный', '', 'FLR-000001');"
    "INSERT INTO ref_rooms (id, floor_id, code, name, ground, area, uid)"
    " VALUES (1, 1, '1', 'Камера', '', 10.5, 'ROM-000001');"
    "INSERT INTO ref_meta (key, value) VALUES ('seeded', '1');"
)


@pytest.fixture(autouse=True)
def no_seed(monkeypatch):
    monkeypatch.setattr(rs, "USAGES", [])
    monkeypatch.setattr(rs, "SEED_PATH", Path("нет-такого-файла.xlsx"))


def _app(tmp_path) -> str:
    path = str(tmp_path / "app.db")
    database.init_db(path).close()
    return path


def _legacy_app(tmp_path) -> str:
    path = str(tmp_path / "app.db")
    con = sqlite3.connect(path)
    for statement in LEGACY_SCHEMA:
        con.execute(statement)
    con.executescript(LEGACY_ROWS)
    con.commit()
    con.close()
    return path


def test_reference_db_path_default_and_env(tmp_path, monkeypatch):
    app = tmp_path / "app.db"
    assert database.reference_db_path(str(app)) == str(tmp_path / "reference.db")
    monkeypatch.setenv("WORKAI_REFERENCE_DB", str(tmp_path / "custom.db"))
    assert database.reference_db_path(str(app)) == str(tmp_path / "custom.db")


def test_init_ref_keeps_reference_out_of_app_db(tmp_path):
    app = _app(tmp_path)
    con = database.init_ref(app, seed=False)
    try:
        assert database.is_reference_db(con)
        rs.add_building(con, "ФСТ", "ст.Фрунзенская")
        assert len(rs.list_reference(con)["buildings"]) == 1
    finally:
        con.close()
    assert (tmp_path / "reference.db").exists()
    check = sqlite3.connect(app)
    names = {row[0] for row in check.execute(
        "SELECT name FROM sqlite_master WHERE type = 'table'")}
    check.close()
    assert not any(name.startswith("ref_") for name in names)
    again = database.init_ref(app, seed=False)
    try:
        assert len(rs.list_reference(again)["buildings"]) == 1
    finally:
        again.close()
    os.remove(app)  # пересборка app.db не должна стирать справочник
    database.init_db(app).close()
    after = database.init_ref(app, seed=False)
    try:
        assert len(rs.list_reference(after)["buildings"]) == 1
    finally:
        after.close()


def test_init_ref_does_not_create_app_db(tmp_path):
    con = database.init_ref(str(tmp_path / "app.db"), seed=False)
    con.close()
    assert not (tmp_path / "app.db").exists()


def test_ensure_tables_refuses_document_db(tmp_path):
    con = database.init_db(str(tmp_path / "app.db"))
    try:
        with pytest.raises(rs.ReferenceError_, match="БД документов"):
            rs.ensure_tables(con, seed=False)
    finally:
        con.close()


def test_init_ref_does_not_seed_over_legacy_app_data(tmp_path):
    app = _legacy_app(tmp_path)
    with pytest.raises(rs.ReferenceError_, match="move_reference_db"):
        database.init_ref(app)
    ref = sqlite3.connect(tmp_path / "reference.db")
    assert ref.execute("SELECT COUNT(*) FROM ref_buildings").fetchone()[0] == 0
    assert ref.execute("SELECT value FROM ref_meta WHERE key = 'seeded'").fetchone() is None
    ref.close()


def test_move_reference_db_copies_and_drops(tmp_path):
    app = _legacy_app(tmp_path)
    ref_file = str(tmp_path / "reference.db")
    result = move_db.move(app, ref_file, backup_dir=str(tmp_path / "backups"))
    assert result["status"] == "done"
    assert result["counts"] == {"ref_buildings": 1, "ref_floors": 1, "ref_rooms": 1,
                                "ref_meta": 1}
    assert Path(result["backup"]).exists()
    check = sqlite3.connect(app)
    left = [row[0] for row in check.execute(
        "SELECT name FROM sqlite_master WHERE type = 'table' AND name LIKE 'ref_%'")]
    check.close()
    assert left == []
    ref = sqlite3.connect(ref_file)
    ref.row_factory = sqlite3.Row
    row = ref.execute("SELECT id, code, uid FROM ref_buildings").fetchone()
    assert (row["id"], row["code"], row["uid"]) == (1, "ФСТ", "BLD-000001")
    ref.close()
    assert move_db.move(app, ref_file, backup_dir=str(tmp_path / "backups"))["status"] == "already"
    con = database.init_ref(app, seed=False, ref_path=ref_file)
    try:
        rs.add_building(con, "ДС1")
        uid = con.execute(
            "SELECT uid FROM main.ref_buildings WHERE code = 'ДС1'").fetchone()[0]
        assert uid.startswith("BLD-")
    finally:
        con.close()


def test_usage_in_app_db_blocks_delete_and_renames(tmp_path):
    app = _app(tmp_path)
    raw = sqlite3.connect(app)
    raw.execute("CREATE TABLE КЖ_Трассы_Атрибуты (bld TEXT, flr TEXT, room TEXT)")
    raw.execute("INSERT INTO КЖ_Трассы_Атрибуты VALUES ('ФСТ', 'ПС', '1')")
    raw.commit()
    raw.close()
    con = database.init_ref(app, seed=False)
    try:
        building = rs.add_building(con, "ФСТ")
        floor = rs.add_floor(con, building, "ПС")
        room = rs.add_room(con, floor, "1")
        rs.register_usage(rs.Usage("КЖ_Трассы_Атрибуты", "bld", "flr", "room", "Трассы"))
        with pytest.raises(rs.ReferenceError_, match="Трассы: 1"):
            rs.delete_room(con, room)
        rs.update_room(con, room, "2")
        codes = [row[0] for row in con.execute(
            "SELECT room FROM app.КЖ_Трассы_Атрибуты")]
        assert codes == ["2"]
    finally:
        con.close()


def test_clear_database_keeps_reference(tmp_path):
    from api.controller import Controller

    app = _app(tmp_path)
    con = database.init_ref(app, seed=False)
    rs.add_building(con, "ФСТ")
    con.close()
    result = Controller(db_path=app).clear_database()
    assert result["status"] == "ok"
    con = database.init_ref(app, seed=False)
    try:
        assert len(rs.list_reference(con)["buildings"]) == 1
    finally:
        con.close()
