"""Справочник зданий, этажей и помещений в БД приложения (редактируется в настройках).

Иерархия: здание -> этаж -> помещение. Связи хранятся по числовым id, поэтому
смена кода или названия не ломает связи внутри справочника. Если коды
справочника записаны текстом в других таблицах БД, такие места регистрируются
через `register_usage`: переименование обновляет их все, а удаление
используемого значения запрещено.

Первое наполнение — из `spravochniki.xlsx` (листы Здания, Этажи, Помещения),
один раз: удалённые пользователем значения потом не возвращаются.
"""
from __future__ import annotations

import sqlite3
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from core import database
from core import reference as reference_file

SEED_PATH = Path(__file__).resolve().parent.parent / "spravochniki.xlsx"
GROUND_VALUES = ("", "наземный", "подземный")
# Идентификатор uid задаётся при создании (префикс + номер записи), не меняется и не
# переиспользуется (AUTOINCREMENT); код остаётся коротким именем для показа.
UID_PREFIX = {"ref_buildings": "BLD", "ref_floors": "FLR", "ref_rooms": "ROM"}

_TABLES = (
    "CREATE TABLE IF NOT EXISTS main.ref_buildings ("
    "id INTEGER PRIMARY KEY AUTOINCREMENT, code TEXT NOT NULL UNIQUE,"
    "name TEXT NOT NULL DEFAULT '', full_name TEXT NOT NULL DEFAULT '')",
    "CREATE TABLE IF NOT EXISTS main.ref_floors ("
    "id INTEGER PRIMARY KEY AUTOINCREMENT,"
    "building_id INTEGER NOT NULL REFERENCES ref_buildings(id),"
    "code TEXT NOT NULL, name TEXT NOT NULL DEFAULT '',"
    "ground TEXT NOT NULL DEFAULT '', note TEXT NOT NULL DEFAULT '',"
    "UNIQUE (building_id, code))",
    "CREATE TABLE IF NOT EXISTS main.ref_rooms ("
    "id INTEGER PRIMARY KEY AUTOINCREMENT,"
    "floor_id INTEGER NOT NULL REFERENCES ref_floors(id),"
    "code TEXT NOT NULL, name TEXT NOT NULL DEFAULT '',"
    "ground TEXT NOT NULL DEFAULT '', area REAL,"
    "stage TEXT NOT NULL DEFAULT '',"
    "UNIQUE (floor_id, code))",
    "CREATE TABLE IF NOT EXISTS main.ref_meta (key TEXT PRIMARY KEY, value TEXT)",
)


class ReferenceError_(Exception):
    """Понятная пользователю ошибка правки справочника."""


@dataclass(frozen=True)
class Usage:
    """Место в другой таблице БД, где записаны коды справочника текстом."""
    table: str
    building: str
    floor: str | None = None
    room: str | None = None
    title: str = ""


USAGES: list[Usage] = []


def register_usage(usage: Usage) -> None:
    if usage not in USAGES:
        USAGES.append(usage)


def _q(name: str) -> str:
    return '"' + name.replace('"', '""') + '"'


def _clean(value: Any) -> str:
    return " ".join(str(value or "").split())


def _key(code: str) -> str:
    return "".join(code.split()).casefold()


def ensure_tables(connection: sqlite3.Connection, seed: bool = True) -> None:
    if database.application_id(connection) == database.APP_APPLICATION_ID:
        raise ReferenceError_(
            "Это БД документов (app.db): справочник живёт в отдельном файле "
            "data/reference.db. Откройте его через database.init_ref().")
    for statement in _TABLES:
        connection.execute(statement)
    columns = {row[1] for row in connection.execute("PRAGMA main.table_info(ref_rooms)")}
    if "area" not in columns:  # таблица создана до появления площади
        connection.execute("ALTER TABLE main.ref_rooms ADD COLUMN area REAL")
    if "stage" not in columns:  # таблица создана до появления этапа
        connection.execute("ALTER TABLE main.ref_rooms ADD COLUMN stage TEXT NOT NULL DEFAULT ''")
    for table, prefix in UID_PREFIX.items():
        cols = {row[1] for row in connection.execute(f"PRAGMA main.table_info({table})")}
        if "uid" not in cols:  # таблица создана до появления идентификатора
            connection.execute(f"ALTER TABLE main.{table} ADD COLUMN uid TEXT")
        connection.execute(
            f"UPDATE main.{table} SET uid = '{prefix}-' || printf('%06d', id)"
            " WHERE uid IS NULL OR uid = ''")
        connection.execute(
            f"CREATE UNIQUE INDEX IF NOT EXISTS main.ix_{table}_uid ON {table}(uid)")
        # Тело триггера не может содержать имя таблицы со схемой: он живёт в той
        # же схеме main, поэтому имена внутри неквалифицированные.
        connection.execute(
            f"CREATE TRIGGER IF NOT EXISTS main.tr_{table}_uid AFTER INSERT ON {table} "
            f"WHEN NEW.uid IS NULL OR NEW.uid = '' BEGIN "
            f"UPDATE {table} SET uid = '{prefix}-' || printf('%06d', NEW.id) WHERE id = NEW.id; END")
        connection.execute(  # uid неизменяем
            f"CREATE TRIGGER IF NOT EXISTS main.tr_{table}_uid_lock BEFORE UPDATE OF uid ON {table} "
            f"WHEN OLD.uid IS NOT NULL AND OLD.uid <> '' AND NEW.uid IS NOT OLD.uid "
            f"BEGIN SELECT RAISE(ABORT, 'uid не изменяется'); END")
    connection.commit()
    if seed:
        seed_from_file(connection)


def _attached(connection: sqlite3.Connection) -> set[str]:
    """Схемы соединения: app — подключённая БД документов (если файл есть)."""
    return {row[1] for row in connection.execute("PRAGMA database_list")}


def _usage_table(connection: sqlite3.Connection, table: str) -> str:
    """Имя таблицы использований: `app.` при подключённой БД документов."""
    prefix = "app." if "app" in _attached(connection) else ""
    return prefix + _q(table)


def _app_reference_rows(connection: sqlite3.Connection) -> int:
    """Сколько зданий ещё лежит в app.db (незавершённая миграция)."""
    if "app" not in _attached(connection):
        return 0
    try:
        return connection.execute("SELECT COUNT(*) FROM app.ref_buildings").fetchone()[0]
    except sqlite3.OperationalError as exc:
        if "no such table" in str(exc):
            return 0
        raise


def _reference_empty(connection: sqlite3.Connection) -> bool:
    return all(
        connection.execute(f"SELECT COUNT(*) FROM main.{table}").fetchone()[0] == 0
        for table in ("ref_buildings", "ref_floors", "ref_rooms"))


def seed_from_file(connection: sqlite3.Connection, path: str | Path | None = None) -> bool:
    """Один раз переносит spravochniki.xlsx в БД. True — перенос выполнен."""
    done = connection.execute("SELECT 1 FROM main.ref_meta WHERE key = 'seeded'").fetchone()
    if done:
        return False
    if _reference_empty(connection) and _app_reference_rows(connection):
        raise ReferenceError_(
            "Справочник ещё лежит в app.db: сначала выполните "
            "python scripts/move_reference_db.py (перенос в data/reference.db).")
    path = Path(path or SEED_PATH)
    if not path.exists():
        return False
    import openpyxl

    ref = reference_file.load_reference(path)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        room_rows = []
        if "Помещения" in wb.sheetnames:
            for row in list(wb["Помещения"].iter_rows(values_only=True))[1:]:
                b, f, r = (_clean(row[i]) if len(row) > i else "" for i in range(3))
                if b and f and r:
                    room_rows.append((b, f, r, _area(row[5]) if len(row) > 5 else None))
    finally:
        wb.close()
    # «NONE / NONE / NONE — Не задано»: здание и этаж для него заводятся отдельно.
    for b, f, _r, _n in room_rows:
        ref.buildings.setdefault(b, {"name": "Не задано" if b == "NONE" else b, "full": ""})
        ref.floors.setdefault((b, f), {"name": "Не задано" if f == "NONE" else f, "ground_raw": ""})
    ids: dict[str, int] = {}
    for code, item in ref.buildings.items():
        connection.execute(
            "INSERT OR IGNORE INTO main.ref_buildings (code, name, full_name) VALUES (?, ?, ?)",
            (code, item["name"], item["full"]))
        ids[code] = connection.execute(
            "SELECT id FROM main.ref_buildings WHERE code = ?", (code,)).fetchone()[0]
    floor_ids: dict[tuple[str, str], int] = {}
    for (b, f), item in ref.floors.items():
        connection.execute(
            "INSERT OR IGNORE INTO main.ref_floors (building_id, code, name, ground, note)"
            " VALUES (?, ?, ?, ?, ?)",
            (ids[b], f, item["name"], reference_file.ground_state(ref, b, f), item["ground_raw"]))
        floor_ids[(b, f)] = connection.execute(
            "SELECT id FROM main.ref_floors WHERE building_id = ? AND code = ?",
            (ids[b], f)).fetchone()[0]
    for b, f, r, area in room_rows:
        name = {"NONE": "Не задано"}.get(r)
        connection.execute(
            "INSERT OR IGNORE INTO main.ref_rooms (floor_id, code, name, ground, area)"
            " VALUES (?, ?, ?, '', ?)",
            (floor_ids[(b, f)], r, name or _room_name(path, b, f, r), area))
    connection.execute(
        "INSERT OR REPLACE INTO main.ref_meta (key, value) VALUES ('seeded', '1')")
    connection.commit()
    return True


_room_names: dict[Path, dict[tuple[str, str, str], str]] = {}


def _room_name(path: Path, b: str, f: str, r: str) -> str:
    if path not in _room_names:
        import openpyxl

        names = {}
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            if "Помещения" in wb.sheetnames:
                for row in list(wb["Помещения"].iter_rows(values_only=True))[1:]:
                    if len(row) > 3 and row[0] and row[1] and row[2]:
                        names[(_clean(row[0]), _clean(row[1]), _clean(row[2]))] = _clean(row[3])
        finally:
            wb.close()
        _room_names[path] = names
    return _room_names[path].get((b, f, r), "")


# ---------- чтение ----------

def _count_usage(connection: sqlite3.Connection, usage: Usage, b: str, f: str | None = None,
                 r: str | None = None) -> int:
    where, args = [f"{_q(usage.building)} = ?"], [b]
    if f is not None and usage.floor:
        where.append(f"{_q(usage.floor)} = ?")
        args.append(f)
    if r is not None and usage.room:
        where.append(f"{_q(usage.room)} = ?")
        args.append(r)
    try:
        return connection.execute(
            f"SELECT COUNT(*) FROM {_usage_table(connection, usage.table)} WHERE "
            + " AND ".join(where), args).fetchone()[0]
    except sqlite3.OperationalError as exc:
        if "no such table" in str(exc):
            return 0  # таблицы ещё нет — значит, и использований нет
        raise  # блокировка/readonly не должны выглядеть как «не используется»


def _external(connection: sqlite3.Connection, b: str, f: str | None = None, r: str | None = None) -> list[str]:
    """Где ещё используется значение: список «таблица: N»."""
    found = []
    for usage in USAGES:
        if f is not None and not usage.floor:
            continue
        if r is not None and not usage.room:
            continue
        n = _count_usage(connection, usage, b, f, r)
        if n:
            found.append(f"{usage.title or usage.table}: {n}")
    return found


def list_reference(connection: sqlite3.Connection) -> dict[str, Any]:
    ensure_tables(connection)
    buildings, floors, rooms = [], [], []
    bcode = {}
    for row in connection.execute(
            "SELECT id, uid, code, name, full_name FROM main.ref_buildings ORDER BY id"):
        bcode[row["id"]] = row["code"]
        buildings.append({"id": row["id"], "uid": row["uid"], "code": row["code"], "name": row["name"],
                          "full": row["full_name"]})
    fcode = {}
    floor_rows = connection.execute(
        "SELECT id, uid, building_id, code, name, ground, note FROM main.ref_floors"
        " ORDER BY id").fetchall()
    room_rows = connection.execute(
        "SELECT id, uid, floor_id, code, name, ground, area FROM main.ref_rooms"
        " ORDER BY id").fetchall()
    per_floor: dict[int, int] = {}
    for row in room_rows:
        per_floor[row["floor_id"]] = per_floor.get(row["floor_id"], 0) + 1
    per_building: dict[int, int] = {}
    for row in floor_rows:
        per_building[row["building_id"]] = per_building.get(row["building_id"], 0) + 1
        fcode[row["id"]] = (row["building_id"], row["code"], row["ground"])
    for item in buildings:
        item["children"] = per_building.get(item["id"], 0)
        item["external"] = _external(connection, item["code"])
    for row in floor_rows:
        b = bcode[row["building_id"]]
        floors.append({"id": row["id"], "uid": row["uid"], "building_id": row["building_id"], "code": row["code"],
                       "name": row["name"], "ground": row["ground"], "note": row["note"],
                       "children": per_floor.get(row["id"], 0),
                       "external": _external(connection, b, row["code"])})
    for row in room_rows:
        building_id, floor_code, floor_ground = fcode[row["floor_id"]]
        rooms.append({"id": row["id"], "uid": row["uid"], "floor_id": row["floor_id"], "code": row["code"],
                      "name": row["name"], "ground": row["ground"], "area": row["area"],
                      "effective_ground": row["ground"] or floor_ground,
                      "external": _external(connection, bcode[building_id], floor_code, row["code"])})
    return {"buildings": buildings, "floors": floors, "rooms": rooms}


def to_reference(connection: sqlite3.Connection) -> reference_file.Reference:
    """Справочник в том виде, в котором его читает остальной код (`core.reference`)."""
    data = list_reference(connection)
    ref = reference_file.Reference()
    code = {b["id"]: b["code"] for b in data["buildings"]}
    for b in data["buildings"]:
        ref.buildings[b["code"]] = {"name": b["name"], "full": b["full"]}
    for f in data["floors"]:
        ref.floors[(code[f["building_id"]], f["code"])] = {"name": f["name"], "ground_raw": f["ground"]}
    return ref


def read_rooms(connection: sqlite3.Connection) -> list[dict[str, Any]]:
    """Здания, этажи и помещения плоскими полями — только чтение, без seed.

    Для сопоставления кодов (`core.route_rooms`): `list_reference` создаёт
    таблицы и наполняет справочник из файла, поэтому на открытой только для
    чтения БД он не годится. Схема та же — `main.ref_*`. `stage` — этап
    строительства помещения (`core.etap`), пусто — помещение общее.
    """
    return [
        {"building": row[0], "floor": row[1], "code": row[2],
         "name": row[3], "uid": row[4], "stage": row[5]}
        for row in connection.execute(
            "SELECT b.code, f.code, r.code, r.name, r.uid, r.stage"
            " FROM main.ref_rooms r"
            " JOIN main.ref_floors f ON f.id = r.floor_id"
            " JOIN main.ref_buildings b ON b.id = f.building_id"
            " ORDER BY r.id")
    ]


# ---------- правка ----------

def _row(connection: sqlite3.Connection, table: str, item_id: Any):
    row = connection.execute(f"SELECT * FROM main.{table} WHERE id = ?", (item_id,)).fetchone()
    if row is None:
        raise ReferenceError_("Элемент не найден: обновите окно.")
    return row


def _need_code(code: Any) -> str:
    code = _clean(code)
    if not code:
        raise ReferenceError_("Введите код.")
    return code


def _check_ground(value: Any) -> str:
    value = _clean(value).lower()
    if value not in GROUND_VALUES:
        raise ReferenceError_("Наземный/подземный: «наземный», «подземный» или пусто.")
    return value


def _area(value: Any) -> float | None:
    if value is None or _clean(value) == "":
        return None
    try:
        return round(float(str(value).replace(",", ".").replace(" ", "")), 2)
    except ValueError:
        return None


def _unique(connection: sqlite3.Connection, sql: str, args: tuple, code: str, what: str) -> None:
    for row in connection.execute(sql, args):
        if _key(row[0]) == _key(code):
            raise ReferenceError_(f"{what} с кодом «{row[0]}» уже есть.")


def _rename_external(connection: sqlite3.Connection, field: str, old_b: str, old_f: str | None,
                     old_r: str | None, new: str) -> None:
    """Переписывает код во всех зарегистрированных таблицах."""
    for usage in USAGES:
        col = getattr(usage, field)
        if not col:
            continue
        where, args = [f"{_q(usage.building)} = ?"], [old_b]
        if old_f is not None and usage.floor:
            where.append(f"{_q(usage.floor)} = ?")
            args.append(old_f)
        if old_r is not None and usage.room:
            where.append(f"{_q(usage.room)} = ?")
            args.append(old_r)
        try:
            connection.execute(
                f"UPDATE {_usage_table(connection, usage.table)} SET {_q(col)} = ? WHERE "
                + " AND ".join(where), [new, *args])
        except sqlite3.OperationalError as exc:
            if "no such table" not in str(exc):
                raise


def _refuse_if_used(what: str, children: int, children_name: str, external: list[str]) -> None:
    reasons = []
    if children:
        reasons.append(f"{children_name}: {children}")
    reasons.extend(external)
    if reasons:
        raise ReferenceError_(f"{what} используется, удалить нельзя ({'; '.join(reasons)}).")


def add_building(connection: sqlite3.Connection, code: Any, name: Any = "", full: Any = "") -> int:
    ensure_tables(connection)
    code = _need_code(code)
    _unique(connection, "SELECT code FROM main.ref_buildings", (), code, "Здание")
    cur = connection.execute(
        "INSERT INTO main.ref_buildings (code, name, full_name) VALUES (?, ?, ?)",
                             (code, _clean(name), _clean(full)))
    connection.commit()
    return cur.lastrowid


def update_building(connection: sqlite3.Connection, item_id: Any, code: Any, name: Any = None,
                    full: Any = "") -> None:
    """name=None — краткое название не трогаем (в окне его уже не правят)."""
    ensure_tables(connection)
    row = _row(connection, "ref_buildings", item_id)
    if name is None:
        name = row["name"]
    code = _need_code(code)
    _unique(connection, "SELECT code FROM main.ref_buildings WHERE id <> ?", (item_id,), code,
            "Здание")
    if code != row["code"]:
        _rename_external(connection, "building", row["code"], None, None, code)
    connection.execute(
        "UPDATE main.ref_buildings SET code = ?, name = ?, full_name = ? WHERE id = ?",
        (code, _clean(name), _clean(full), item_id))
    connection.commit()


def delete_building(connection: sqlite3.Connection, item_id: Any) -> None:
    ensure_tables(connection)
    row = _row(connection, "ref_buildings", item_id)
    n = connection.execute(
        "SELECT COUNT(*) FROM main.ref_floors WHERE building_id = ?", (item_id,)).fetchone()[0]
    _refuse_if_used(f"Здание «{row['code']}»", n, "этажей", _external(connection, row["code"]))
    connection.execute("DELETE FROM main.ref_buildings WHERE id = ?", (item_id,))
    connection.commit()


def add_floor(connection: sqlite3.Connection, building_id: Any, code: Any, name: Any = "",
              ground: Any = "") -> int:
    ensure_tables(connection)
    _row(connection, "ref_buildings", building_id)
    code = _need_code(code)
    _unique(connection, "SELECT code FROM main.ref_floors WHERE building_id = ?", (building_id,),
            code, "Этаж")
    cur = connection.execute(
        "INSERT INTO main.ref_floors (building_id, code, name, ground) VALUES (?, ?, ?, ?)",
        (building_id, code, _clean(name), _check_ground(ground)))
    connection.commit()
    return cur.lastrowid


def update_floor(connection: sqlite3.Connection, item_id: Any, code: Any, name: Any = "",
                 ground: Any = "") -> None:
    ensure_tables(connection)
    row = _row(connection, "ref_floors", item_id)
    code = _need_code(code)
    _unique(connection, "SELECT code FROM main.ref_floors WHERE building_id = ? AND id <> ?",
            (row["building_id"], item_id), code, "Этаж")
    if code != row["code"]:
        b = connection.execute(
            "SELECT code FROM main.ref_buildings WHERE id = ?", (row["building_id"],)).fetchone()[0]
        _rename_external(connection, "floor", b, row["code"], None, code)
    connection.execute("UPDATE main.ref_floors SET code = ?, name = ?, ground = ? WHERE id = ?",
                       (code, _clean(name), _check_ground(ground), item_id))
    connection.commit()


def delete_floor(connection: sqlite3.Connection, item_id: Any) -> None:
    ensure_tables(connection)
    row = _row(connection, "ref_floors", item_id)
    b = connection.execute(
        "SELECT code FROM main.ref_buildings WHERE id = ?", (row["building_id"],)).fetchone()[0]
    n = connection.execute(
        "SELECT COUNT(*) FROM main.ref_rooms WHERE floor_id = ?", (item_id,)).fetchone()[0]
    _refuse_if_used(f"Этаж «{row['code']}»", n, "помещений", _external(connection, b, row["code"]))
    connection.execute("DELETE FROM main.ref_floors WHERE id = ?", (item_id,))
    connection.commit()


def add_room(connection: sqlite3.Connection, floor_id: Any, code: Any, name: Any = "",
             ground: Any = "", area: Any = None, stage: Any = "") -> int:
    ensure_tables(connection)
    _row(connection, "ref_floors", floor_id)
    code = _need_code(code)
    _unique(connection, "SELECT code FROM main.ref_rooms WHERE floor_id = ?", (floor_id,), code,
            "Помещение")
    cur = connection.execute(
        "INSERT INTO main.ref_rooms (floor_id, code, name, ground, area, stage)"
        " VALUES (?, ?, ?, ?, ?, ?)",
        (floor_id, code, _clean(name), _check_ground(ground), _area(area), _clean(stage)))
    connection.commit()
    return cur.lastrowid


def set_room_stage(connection: sqlite3.Connection, item_id: Any, stage: Any) -> None:
    """Метка этапа помещения (`core.etap`): «1»/«2», пусто — помещение общее.

    Этап — не код и не название, поэтому `ensure_tables` (проверка дублей кодов)
    здесь не нужна: правится одна колонка.
    """
    _row(connection, "ref_rooms", item_id)
    connection.execute("UPDATE main.ref_rooms SET stage = ? WHERE id = ?",
                       (_clean(stage), item_id))
    connection.commit()


def _room_path(connection: sqlite3.Connection, row) -> tuple[str, str]:
    f = connection.execute(
        "SELECT building_id, code FROM main.ref_floors WHERE id = ?", (row["floor_id"],)).fetchone()
    b = connection.execute(
        "SELECT code FROM main.ref_buildings WHERE id = ?", (f["building_id"],)).fetchone()[0]
    return b, f["code"]


def update_room(connection: sqlite3.Connection, item_id: Any, code: Any, name: Any = "",
                ground: Any = "") -> None:
    ensure_tables(connection)
    row = _row(connection, "ref_rooms", item_id)
    code = _need_code(code)
    _unique(connection, "SELECT code FROM main.ref_rooms WHERE floor_id = ? AND id <> ?",
            (row["floor_id"], item_id), code, "Помещение")
    if code != row["code"]:
        b, f = _room_path(connection, row)
        _rename_external(connection, "room", b, f, row["code"], code)
    connection.execute("UPDATE main.ref_rooms SET code = ?, name = ?, ground = ? WHERE id = ?",
                       (code, _clean(name), _check_ground(ground), item_id))
    connection.commit()


def delete_room(connection: sqlite3.Connection, item_id: Any) -> None:
    ensure_tables(connection)
    row = _row(connection, "ref_rooms", item_id)
    b, f = _room_path(connection, row)
    _refuse_if_used(f"Помещение «{row['code']}»", 0, "", _external(connection, b, f, row["code"]))
    connection.execute("DELETE FROM main.ref_rooms WHERE id = ?", (item_id,))
    connection.commit()
