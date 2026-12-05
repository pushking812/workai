"""Перенос справочника помещений из data/app.db в data/reference.db.

Зачем: `app.db` пересобирается при смене схемы, и справочник при этом терялся
(30.11). Теперь справочник живёт отдельным файлом и пересборку переживает.

Что делает:
1. Резервная копия `app.db` (`VACUUM INTO`, по умолчанию `data/backup/`).
2. Создаёт `reference.db` и таблицы `ref_*` (через `database.init_ref`).
3. Копирует `ref_buildings`/`ref_floors`/`ref_rooms`/`ref_meta` из `app.db`;
   `id` и `uid` сохраняются (триггер uid на явных значениях не срабатывает).
4. Сверяет содержимое дайджестом, а не только счётчиками.
5. Удаляет `ref_*` из `app.db` (с квалификатором `app.`) в той же транзакции.

Повторный запуск безопасен: если в `app.db` нет `ref_*`, ничего не меняется.
Перед запуском закройте приложение — оно держит `app.db`.

Запуск: python scripts/move_reference_db.py [--db путь] [--ref путь] [--dry-run]
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import os
import sqlite3
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from core import database  # noqa: E402

TABLES = ("ref_buildings", "ref_floors", "ref_rooms", "ref_meta")
ORDER = {"ref_buildings": "id", "ref_floors": "id", "ref_rooms": "id", "ref_meta": "key"}
DROP_ORDER = ("ref_rooms", "ref_floors", "ref_buildings", "ref_meta")


def _q(name: str) -> str:
    return '"' + name.replace('"', '""') + '"'


def _table_names(connection: sqlite3.Connection, schema: str) -> set[str]:
    return {row[0] for row in connection.execute(
        f"SELECT name FROM {schema}.sqlite_master WHERE type = 'table'")}


def _columns(connection: sqlite3.Connection, schema: str, table: str) -> list[str]:
    return [row[1] for row in connection.execute(f"PRAGMA {schema}.table_info({_q(table)})")]


def _digest(connection: sqlite3.Connection, schema: str, table: str,
            columns: list[str]) -> tuple[str, int]:
    order = ORDER.get(table, columns[0])
    sql = (f"SELECT {', '.join(_q(c) for c in columns)} FROM {schema}.{_q(table)}"
           f" ORDER BY {_q(order)}")
    rows = [tuple(row) for row in connection.execute(sql)]
    return hashlib.sha256(repr(rows).encode("utf-8")).hexdigest(), len(rows)


def backup_app_db(app_path: str, backup_dir: str | None = None) -> str:
    """Согласованная копия app.db; возвращает путь к копии."""
    folder = backup_dir or os.path.join(ROOT, "data", "backup")
    os.makedirs(folder, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    target = os.path.join(folder, f"app_before_reference_split_{stamp}.db")
    source = sqlite3.connect(app_path)
    try:
        source.execute("PRAGMA busy_timeout = 5000")
        source.execute("VACUUM INTO '" + target.replace("'", "''") + "'")
    finally:
        source.close()
    return target


def move(db_path: str | None = None, ref_path: str | None = None, dry_run: bool = False,
         backup_dir: str | None = None) -> dict:
    app_path = os.path.abspath(db_path or database.DB_PATH)
    ref_path = os.path.abspath(ref_path or database.reference_db_path(app_path))
    if not os.path.isfile(app_path):
        raise SystemExit(f"Нет файла БД документов: {app_path}")
    if os.path.abspath(ref_path) == app_path:
        raise SystemExit("Путь справочника совпадает с app.db")
    app = sqlite3.connect(app_path)
    app.row_factory = sqlite3.Row
    try:
        app.execute("PRAGMA busy_timeout = 5000")
        present = [table for table in TABLES if table in _table_names(app, "main")]
        if not present:
            return {"status": "already",
                    "message": "В app.db нет ref_* — разделение уже выполнено",
                    "app": app_path, "reference": ref_path}
        counts = {table: _digest(app, "main", table, _columns(app, "main", table))[1]
                  for table in present}
        if dry_run:
            return {"status": "dry-run", "app": app_path, "reference": ref_path,
                    "tables": counts, "backup": None}
        backup = backup_app_db(app_path, backup_dir)
        # main — reference.db, app подключена; явный путь, чтобы --ref работал
        ref = database.init_ref(app_path, seed=False, ref_path=ref_path)
        try:
            ref.execute("PRAGMA foreign_keys = OFF")
            for table in present:
                main_cols = _columns(ref, "main", table)
                app_cols = _columns(ref, "app", table)
                common = [column for column in main_cols if column in app_cols]
                if not common:
                    raise SystemExit(f"{table}: нет общих колонок для переноса")
                if table != "ref_meta" and "id" not in common:
                    raise SystemExit(f"{table}: в app.db нет колонки id")
                cols = ", ".join(_q(column) for column in common)
                ref.execute(f"DELETE FROM main.{_q(table)}")
                ref.execute(f"INSERT INTO main.{_q(table)} ({cols})"
                            f" SELECT {cols} FROM app.{_q(table)}")
                expected = _digest(ref, "app", table, common)[0]
                actual = _digest(ref, "main", table, common)[0]
                if expected != actual:
                    raise SystemExit(f"{table}: содержимое не совпало после переноса")
            if "ref_meta" not in present:  # не наполнить справочник повторно из xlsx
                ref.execute("INSERT OR REPLACE INTO main.ref_meta (key, value)"
                            " VALUES ('seeded', '1')")
            for table in DROP_ORDER:
                if table in present:
                    ref.execute(f"DROP TABLE app.{_q(table)}")
            left = ref.execute(
                "SELECT COUNT(*) FROM app.sqlite_master WHERE name LIKE 'ref_%'"
                " OR name LIKE 'ix_ref_%' OR name LIKE 'tr_ref_%'").fetchone()[0]
            if left:
                raise SystemExit(f"В app.db остались объекты ref_*: {left}")
            ref.commit()
            moved = {table: ref.execute(
                f"SELECT COUNT(*) FROM main.{_q(table)}").fetchone()[0] for table in TABLES}
        except Exception:
            ref.rollback()
            raise
        finally:
            ref.close()
        return {"status": "done", "app": app_path, "reference": ref_path,
                "backup": backup, "counts": moved, "moved": counts}
    finally:
        app.close()


def main() -> int:
    parser = argparse.ArgumentParser(description="Перенос справочника из app.db в reference.db")
    parser.add_argument("--db", default=None, help="путь к app.db (по умолчанию data/app.db)")
    parser.add_argument("--ref", default=None, help="путь к reference.db")
    parser.add_argument("--dry-run", action="store_true",
                        help="только показать, что будет перенесено")
    args = parser.parse_args()
    try:
        result = move(args.db, args.ref, dry_run=args.dry_run)
    except (SystemExit, sqlite3.Error, RuntimeError) as exc:
        print("ошибка:", exc)
        return 1
    print(result)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
