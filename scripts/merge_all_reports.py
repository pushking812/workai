"""Объединённые книги по отчётам БД без GUI (`core.report_merge`).

Использование (из корня проекта):

    python -m scripts.merge_all_reports [--db data/app.db] [--out data/reports/_merged]
                                        [--type ВОР] [--type СО] [--code <шифр>] [--dry-run]

Скрипт делает то же, что кнопка «Объединить отчеты» (`api.controller.merge_reports`),
но отчёты выбираются из БД, а не в дереве: по умолчанию — все записи `reports`,
сгруппированные по `report_type` (одна книга на тип, ТЗ §7). `--type` оставляет
только перечисленные типы, `--code` — отчёты комплектов, чей шифр содержит
подстроку (без учёта регистра). `--dry-run` печатает план и ничего не собирает.

Книги `_merged` в БД не регистрируются (в дерево не попадают), поэтому скрипт
пишет только файлы: `<тип>_<ГГГГММДД_ЧЧММСС>.xlsx` в `--out`. Сводные считает
Python, Excel не нужен. Код выхода 1 — если отчёты не выбраны или сборка упала.
"""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from core import database, report_merge  # noqa: E402


def _report_ids(connection, types: list[str], codes: list[str]
                ) -> tuple[dict[str, list[int]], dict[str, int], int]:
    """Отчёты по типам под фильтры: id по типу, число комплектов на тип и всего.

    Фильтр `codes` — подстрока шифра без учёта регистра; пустой список — все
    комплекты. Типы без отчётов в план не попадают.
    """
    wanted = {name.strip() for name in types if name.strip()}
    needles = [name.strip().lower() for name in codes if name.strip()]
    by_type: dict[str, list[int]] = {}
    kits: dict[str, set[str]] = {}
    all_kits: set[str] = set()
    query = ("SELECT r.id, r.report_type, k.code FROM reports r "
             "LEFT JOIN kits k ON k.id = r.kit_id ORDER BY r.report_type, r.id")
    for report_id, report_type, code in connection.execute(query):
        report_type = report_type or "Отчет"
        if wanted and report_type not in wanted:
            continue
        if needles and not any(needle in (code or "").lower() for needle in needles):
            continue
        by_type.setdefault(report_type, []).append(int(report_id))
        kits.setdefault(report_type, set()).add(code or "")
        all_kits.add(code or "")
    return by_type, {name: len(items) for name, items in kits.items()}, len(all_kits)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--db", default=str(ROOT / "data" / "app.db"), help="файл БД")
    parser.add_argument("--out", default=str(ROOT / report_merge.MERGED_ROOT),
                        help="папка объединённых книг")
    parser.add_argument("--type", action="append", default=[],
                        help="тип отчёта (можно повторять); по умолчанию все")
    parser.add_argument("--code", action="append", default=[],
                        help="подстрока шифра комплекта (можно повторять)")
    parser.add_argument("--dry-run", action="store_true", help="только план, без сборки")
    args = parser.parse_args(argv)

    connection = database.init_db(str(args.db))
    try:
        by_type, kit_counts, kit_total = _report_ids(connection, args.type, args.code)
        if not by_type:
            print("Отчёты не выбраны: проверьте --type/--code")
            return 1
        total = sum(len(ids) for ids in by_type.values())
        print("Отчётов: %d, типов: %d, шифров: %d" % (total, len(by_type), kit_total))
        for name in sorted(by_type):
            print("  %-8s отчётов %-3d шифров %d" % (name, len(by_type[name]),
                                                     kit_counts.get(name, 0)))
        if args.dry_run:
            print("План (--dry-run): книги не собирались")
            return 0

        report_ids = [report_id for name in sorted(by_type) for report_id in by_type[name]]
        result = report_merge.merge_reports(connection, report_ids, root=str(args.out))
    finally:
        connection.close()

    if result.get("status") != "ok":
        print("Ошибка: %s" % result.get("message"))
        return 1
    for book in result["books"]:
        size = os.path.getsize(book["path"]) if os.path.isfile(book["path"]) else 0
        print("  %-8s отчётов %-3d строк %-6d %8.1f КБ  %s"
              % (book["report_type"], book["reports"], book["rows"], size / 1024,
                 Path(book["path"]).as_posix()))
    print("Книг: %d" % len(result["books"]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
