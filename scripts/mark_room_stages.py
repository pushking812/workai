"""Метка этапа строительства у помещений справочника (`ref_rooms.stage`).

Использование (из корня проекта):

    python -m scripts.mark_room_stages [--ref data/reference.db]
                                       [--before data/backup/reference_before_stage2_*.db]
                                       [--dry-run]

Этапность влияет только на этажи Э3/Э4/Э5 Здания ЕДЦМ (решение владельца
05.12): там планировка 1-го и 2-го этапов разная. Помещения этих этажей,
добавленные для 2-й очереди, получают метку «2»; остальные помещения (холлы,
лестничные клетки, техпомещения, помещения 1-го этапа) — общие, метка пустая,
и подходят документам любого этапа. Метка «1» не ставится: помещение,
которого нет в планировке 2-го этапа, в справочнике не отличить от общего,
а лишняя метка дала бы ложные «не найдено» в книгах 2-го этапа.

Состояние «до» берётся из бэкапа справочника (по умолчанию — последний
`data/backup/reference_before_stage2_*.db`), поэтому скрипт повторяемый:
он не зависит от того, сколько раз его запускали. Перед записью делается
бэкап `data/backup/reference_before_room_stage_<дата>.db`. С меткой ищет
`core.route_rooms.RoomIndex` (этап документа — `core.etap`).
"""

from __future__ import annotations

import argparse
import datetime as dt
import sqlite3
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from core import etap  # noqa: E402
from core import reference_store as rs  # noqa: E402


def _rooms(path: str | Path) -> dict[tuple[str, str, str], tuple[int, str]]:
    """Помещения файла справочника: (здание, этаж, ключ кода) -> (id, код)."""
    connection = sqlite3.connect("file:%s?mode=ro" % Path(path).as_posix(), uri=True)
    connection.row_factory = sqlite3.Row
    try:
        return {
            (row["building"], row["floor"], rs._key(row["code"])): (row["id"], row["code"])
            for row in connection.execute(
                "SELECT b.code AS building, f.code AS floor, r.code AS code, r.id AS id"
                " FROM ref_rooms r"
                " JOIN ref_floors f ON f.id = r.floor_id"
                " JOIN ref_buildings b ON b.id = f.building_id")
        }
    finally:
        connection.close()


def _backup(connection: sqlite3.Connection) -> Path:
    """Копия справочника перед правкой (`VACUUM INTO`), как у других миграций."""
    folder = ROOT / "data" / "backup"
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / ("reference_before_room_stage_%s.db"
                     % dt.datetime.now().strftime("%Y%m%d_%H%M%S"))
    connection.execute("VACUUM INTO '%s'" % str(path).replace("'", "''"))
    return path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--ref", default=str(ROOT / "data" / "reference.db"),
                        help="файл справочника")
    parser.add_argument("--before", default="",
                        help="бэкап справочника до внесения 2-й очереди")
    parser.add_argument("--dry-run", action="store_true", help="только показать, что будет")
    args = parser.parse_args(argv)

    ref_path = Path(args.ref)
    if not ref_path.is_file():
        print("нет файла справочника:", ref_path)
        return 1
    before_path = Path(args.before) if args.before else _latest_before()
    if before_path is None or not before_path.is_file():
        print("не найден бэкап справочника до 2-й очереди — укажите --before")
        return 1

    before = _rooms(before_path)
    connection = sqlite3.connect(str(ref_path))
    connection.row_factory = sqlite3.Row
    try:
        rs.ensure_tables(connection, seed=False)
        current = _rooms(ref_path)
        plan: list[tuple[int, str, str]] = []
        for (building, floor, key), (item_id, code) in current.items():
            if (building == etap.STAGE_BUILDING and floor in etap.STAGE_FLOORS
                    and (building, floor, key) not in before):
                plan.append((item_id, code, "2"))  # появилось вместе с 2-м этапом
            else:
                plan.append((item_id, code, ""))
        print("справочник:", ref_path, "| состояние «до»:", before_path.name)
        for stage in ("", "2"):
            chosen = [code for _id, code, mark in plan if mark == stage]
            print("  этап %-3s помещений: %d" % (stage or "общий", len(chosen)))
        if args.dry_run:
            print("--dry-run: справочник не изменён")
            return 0
        backup = _backup(connection)
        connection.executemany("UPDATE main.ref_rooms SET stage = ? WHERE id = ?",
                               [(mark, item_id) for item_id, _code, mark in plan])
        connection.commit()
        print("бэкап:", backup)
        print("готово: метки этапов записаны")
        return 0
    finally:
        connection.close()


def _latest_before() -> Path | None:
    """Последний бэкап перед внесением 2-й очереди (`*_stage2_*.db`)."""
    folder = ROOT / "data" / "backup"
    if not folder.is_dir():
        return None
    found = sorted(folder.glob("reference_before_stage2_*.db"))
    return found[-1] if found else None


if __name__ == "__main__":
    sys.exit(main())
