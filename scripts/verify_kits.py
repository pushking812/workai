"""Проверка книг комплектов без Excel: листы, шапки, пути, слой Power Query.

Использование (из корня проекта):

    python -m scripts.verify_kits [--db data/app.db] [--root data/reports/kits] [--kit <шифр>]

Скрипт только читает: БД открывается без миграций, книги — на чтение. Для каждой
записи `reports` проверяется:

* файл книги есть, zip цел и открывается openpyxl;
* состав листов совпадает с типом отчёта (порядок листов тоже);
* лист `Данные` не пуст, у `Сводная` последняя строка — «Общий итог» (у `ВОР+СО`
  сводная без итоговой строки, поэтому там это не проверяется);
* `Метаданные.Документ` — пути из `files.path`, файлы на месте;
* в архиве нет частей Power Query (`xl/connections.xml`, `xl/queryTables/*`,
  `xl/pivotCache/*`, `customXml/item1.xml`);
* `reports.template_version` — `python`, `algorithm_version` — текущая версия
  типа (`core.versions`).

Печатает строку на книгу, в конце — итог. Код выхода 1, если есть замечания.
"""

from __future__ import annotations

import argparse
import os
import sqlite3
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import openpyxl  # noqa: E402

from core import (cable_link, kit_report, kit_rows, pivot, report_book,  # noqa: E402
                  rooms_book, versions)
from core.doc_types import CABLE_LOG, SPEC, VOR  # noqa: E402

META = report_book.SHEET_META
DATA = report_book.SHEET_DATA
PIVOT = report_book.SHEET_PIVOT
ERRORS = report_book.SHEET_ERRORS

# Листы по типу отчёта — в том порядке, в каком их пишет сборщик.
# Сводная есть у каждого типа (`core.kit_report._build_type_book`).
SHEETS: dict[str, tuple[str, ...]] = {
    VOR: (META, DATA, PIVOT, ERRORS),
    SPEC: (META, DATA, PIVOT, ERRORS),
    CABLE_LOG: (META, DATA, PIVOT, ERRORS),
    kit_rows.LINKED_TYPE: (META, DATA, PIVOT)
    + tuple(name for name, _, _ in kit_report.LINK_SHEETS) + (ERRORS,),
    kit_rows.CABLE_LINKED_TYPE: (META, DATA, cable_link.SUMMARY_SHEET, PIVOT)
    + tuple(name for name, _, _ in cable_link.SHEETS) + (ERRORS,),
    # `КЖ-ПОМ`: сводной нет — её роль у листа `Сведение` (решения 05.12).
    kit_rows.ROOM_TYPE: (META, DATA, rooms_book.SUMMARY_SHEET, ERRORS),
}
# Типы, у которых сводная кончается строкой «Общий итог». У `ВОР+СО` сводная —
# иерархия комплект → работы → материалы → строки СО без итоговой строки
# (`core.pivot.sheet_rows`, `docs/vor_so.md`).
PIVOT_TOTAL_TYPES = frozenset({VOR, SPEC, CABLE_LOG, kit_rows.CABLE_LINKED_TYPE})
# Части книги, которых в отчётах Python быть не должно.
PQ_PARTS = ("xl/connections.xml", "xl/queryTables/", "xl/pivotCache/",
            "xl/pivotTables/", "customXml/item1.xml")


def _reports(connection: sqlite3.Connection) -> list[sqlite3.Row]:
    connection.row_factory = sqlite3.Row
    return list(connection.execute(
        "SELECT id, kit_id, report_type, file_path, algorithm_version, template_version"
        " FROM reports ORDER BY kit_id, report_type"))


def _file_paths(connection: sqlite3.Connection) -> set[str]:
    return {str(row[0]) for row in connection.execute("SELECT path FROM files") if row[0]}


def _data_rows(sheet) -> int:
    """Строк данных листа (без шапки)."""
    return sum(1 for row in sheet.iter_rows(min_row=2, values_only=True)
               if any(value not in (None, "") for value in row))


def _last_label(sheet) -> str:
    """Подпись последней строки сводной — «Общий итог».

    Первая колонка — не всегда наименование: у ВОР и СО перед ним стоит `Пункт`
    (`NПП`), поэтому колонка берётся по шапке (`pivot.ROW_HEADER`).
    """
    header = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), ())
    index = next((position for position, name in enumerate(header)
                  if str(name or "").strip() == pivot.ROW_HEADER), None)
    label = ""
    column = 1 if index is None else index + 1
    for row in sheet.iter_rows(min_col=column, max_col=column, values_only=True):
        if row and row[0] not in (None, ""):
            label = str(row[0])
    return label


def _check_meta(sheet, paths: set[str]) -> list[str]:
    """`Метаданные.Документ` — пути из `files.path`, файлы на месте."""
    notes: list[str] = []
    header = next(sheet.iter_rows(min_row=1, max_row=1, values_only=True), ())
    index = next((position for position, name in enumerate(header)
                  if str(name or "").strip() == "Документ"), None)
    if index is None:
        return ["в `Метаданные` нет колонки `Документ`"]
    for row in sheet.iter_rows(min_row=2, values_only=True):
        text = str((row[index] if index < len(row) else "") or "").strip()
        if not text:
            continue
        if text not in paths:
            notes.append("в `Метаданные` путь не из `files.path`: " + text)
        elif not os.path.isfile(text):
            notes.append("файл документа не найден: " + text)
    return notes


def check_book(path: str, report_type: str, paths: set[str]) -> list[str]:
    """Замечания по книге; пустой список — книга в порядке."""
    expected = SHEETS.get(report_type)
    if expected is None:
        return ["неизвестный тип отчёта: " + report_type]
    if not os.path.isfile(path):
        return ["файла книги нет: " + path]
    notes: list[str] = []
    try:
        with zipfile.ZipFile(path) as archive:
            broken = archive.testzip()
            if broken:
                notes.append("повреждён файл в архиве: " + broken)
            names = archive.namelist()
    except (OSError, zipfile.BadZipFile) as error:
        return ["zip не открывается: %s" % error]
    for part in PQ_PARTS:
        if any(name == part or name.startswith(part) for name in names):
            notes.append("в книге есть часть Power Query: " + part.rstrip("/"))
    try:
        book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as error:  # noqa: BLE001 — книга пользователя, причина важна
        return notes + ["openpyxl не открыл книгу: %s" % error]
    try:
        sheets = tuple(book.sheetnames)
        if sheets != expected:
            notes.append("листы %s, ожидались %s" % (list(sheets), list(expected)))
        if DATA in sheets and not _data_rows(book[DATA]):
            notes.append("лист `Данные` пуст")
        if META in sheets:
            notes += _check_meta(book[META], paths)
        if PIVOT in sheets and report_type in PIVOT_TOTAL_TYPES:
            label = _last_label(book[PIVOT])
            if label != pivot.TOTAL_LABEL:
                notes.append("сводная кончается «%s», а не «%s»"
                             % (label, pivot.TOTAL_LABEL))
    finally:
        book.close()
    return notes


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--db", default=str(ROOT / "data" / "app.db"), help="файл БД")
    parser.add_argument("--root", default=str(ROOT / kit_report.REPORTS_KITS_ROOT),
                        help="папка книг комплектов")
    parser.add_argument("--kit", default="", help="только книги комплекта с этим шифром")
    args = parser.parse_args(argv)

    if not os.path.isfile(args.db):
        print("нет файла БД:", args.db)
        return 1
    connection = sqlite3.connect("file:%s?mode=ro" % Path(args.db).as_posix(), uri=True)
    try:
        reports = _reports(connection)
        paths = _file_paths(connection)
    finally:
        connection.close()
    if not reports:
        print("в `reports` нет записей: сначала «Сформировать отчеты»")
        return 0
    print("БД:", args.db, "| записей в `reports`:", len(reports))

    checked = 0
    problems = 0
    for number, report in enumerate(reports, 1):
        path = str(report["file_path"] or "")
        if args.kit and args.kit.casefold() not in path.casefold():
            continue
        checked += 1
        notes = check_book(path, str(report["report_type"] or ""), paths)
        expected = versions.algorithm_version(report["report_type"]) or ""
        stored = str(report["algorithm_version"] or "")
        if stored != expected:
            notes.append("версия алгоритма %r, ожидается %r" % (stored, expected))
        if str(report["template_version"] or "") != versions.PYTHON_BOOK:
            notes.append("книга не Python-сборки: %r" % report["template_version"])
        print("[%d/%d] %s %s — %s" % (
            number, len(reports), report["report_type"],
            os.path.basename(path) or "(нет пути)",
            "ок" if not notes else "ЗАМЕЧАНИЯ (%d)" % len(notes)))
        for note in notes:
            print("    -", note)
        problems += bool(notes)

    print("Проверено книг: %d, с замечаниями: %d" % (checked, problems))
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())
