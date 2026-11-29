"""Проверка объединённых книг `_merged` без Excel (сверка с книгами комплектов).

Использование (из корня проекта):

    python -m scripts.check_merged [--db data/app.db] [--out data/reports/_merged]
                                   [--code <подстрока шифра>] [--type <тип>]...

Проверяется каждая книга папки `--out` (или только выбранных `--type`):

* имя книги — `<тип>_<ГГГГММДД_ЧЧММСС>.xlsx`, тип известен `verify_kits.SHEETS`;
* состав и порядок листов совпадают с типом (как у книг комплектов);
* строки `Данные` (без шапки, без пустых) = сумма строк `Данные` книг комплектов
  тех отчётов этого типа, что попали в выборку;
* каждый `Источник` листа `Данные` есть в `Метаданные`, число источников равно
  числу отчётов в выборке;
* пути колонки `Файл отчёта` в `Метаданные` существуют (`files.path`);
* у типов из `verify_kits.PIVOT_TOTAL_TYPES` сводная кончается «Общий итог».

Печатает строку на книгу и итог; код выхода 1, если есть замечания.
"""

from __future__ import annotations

import argparse
import collections
import os
import sqlite3
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import openpyxl  # noqa: E402

from core import cable_link, kit_rows, report_book  # noqa: E402
from core.doc_types import CABLE_LOG, SPEC, VOR  # noqa: E402
from scripts.verify_kits import PIVOT_TOTAL_TYPES  # noqa: E402

TOTAL_MARK = "Общий итог"
# Состав листов объединённых книг (`core.report_merge._build_book`, ТЗ §7):
# четыре листа у всех типов; у `КЖ+СО` перед сводной `Итоговая` и листы
# диагностики связи, у `ВОР+СО` диагностика в объединённую книгу не пишется
# (`tests/test_merge_reports.py`).
FLAT_SHEETS = (report_book.SHEET_META, report_book.SHEET_DATA,
               report_book.SHEET_PIVOT, report_book.SHEET_ERRORS)
MERGED_SHEETS: dict[str, tuple[str, ...]] = {
    VOR: FLAT_SHEETS,
    SPEC: FLAT_SHEETS,
    CABLE_LOG: FLAT_SHEETS,
    kit_rows.LINKED_TYPE: FLAT_SHEETS,
    kit_rows.CABLE_LINKED_TYPE: (report_book.SHEET_META, report_book.SHEET_DATA,
                                 cable_link.SUMMARY_SHEET, report_book.SHEET_PIVOT)
    + tuple(name for name, _, _ in cable_link.SHEETS) + (report_book.SHEET_ERRORS,),
}


def _rows(path: str, sheet: str) -> list[tuple]:
    book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        if sheet not in book.sheetnames:
            return []
        return [row for row in book[sheet].iter_rows(min_row=2, values_only=True)
                if any(float(v) if isinstance(v, (int, float)) else str(v or "").strip()
                       for v in row)]
    finally:
        book.close()


def _sheets(path: str) -> list[str]:
    book = openpyxl.load_workbook(path, read_only=True)
    try:
        return list(book.sheetnames)
    finally:
        book.close()


def _report_type(name: str) -> str:
    return name.split("_")[0]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--db", default=str(ROOT / "data" / "app.db"))
    parser.add_argument("--out", default=str(ROOT / "data" / "reports" / "_merged"))
    parser.add_argument("--code", default="", help="подстрока шифра (как у merge_all_reports)")
    parser.add_argument("--type", action="append", default=[],
                        help="проверять только этот тип отчёта (можно повторять)")
    args = parser.parse_args(argv)
    wanted = {name.strip() for name in args.type if name.strip()}

    connection = sqlite3.connect(str(args.db))
    connection.row_factory = sqlite3.Row
    query = ("SELECT r.id, r.report_type, r.file_path, k.code FROM reports r "
             "LEFT JOIN kits k ON k.id = r.kit_id ORDER BY r.report_type, r.id")
    by_type: dict[str, list[sqlite3.Row]] = collections.defaultdict(list)
    for row in connection.execute(query):
        if args.code and args.code.lower() not in (row["code"] or "").lower():
            continue
        by_type[row["report_type"]].append(row)
    connection.close()

    books = sorted(name for name in os.listdir(args.out) if name.lower().endswith(".xlsx"))
    if wanted:
        books = [name for name in books if _report_type(name) in wanted]
    if not books:
        print("В %s нет книг%s" % (args.out, " выбранных типов" if wanted else ""))
        return 1
    problems = 0
    for name in books:
        path = os.path.join(args.out, name)
        report_type = _report_type(name)
        expected = list(MERGED_SHEETS.get(report_type, ()))
        sheets = _sheets(path)
        rows = _rows(path, report_book.SHEET_DATA)
        kit_rows_total = sum(len(_rows(row["file_path"], report_book.SHEET_DATA))
                             for row in by_type.get(report_type, []))
        meta = _rows(path, report_book.SHEET_META)
        sources_meta = {str(row[0]) for row in meta if row and row[0]}
        sources_data = {str(row[0]) for row in rows if row and row[0]}
        paths = [row[3] for row in meta if len(row) > 3 and row[3]]
        missing_paths = [p for p in paths if not os.path.isfile(p)]
        pivot = _rows(path, report_book.SHEET_PIVOT)
        last = [value for value in pivot[-1] if value not in (None, "")] if pivot else []
        total_ok = (not pivot or report_type not in PIVOT_TOTAL_TYPES
                    or (last and last[0] == TOTAL_MARK))
        issues = []
        if not expected:
            issues.append("неизвестный тип")
        elif sheets != expected:
            issues.append("листы %s вместо %s" % (sheets, expected))
        if len(rows) != kit_rows_total:
            issues.append("строк %d, в книгах комплектов %d" % (len(rows), kit_rows_total))
        if len(meta) < len(by_type.get(report_type, [])):
            issues.append("метаданных %d при %d отчётах" % (len(meta), len(by_type.get(report_type, []))))
        if sources_data - sources_meta:
            issues.append("Источник вне Метаданных: %d" % len(sources_data - sources_meta))
        if missing_paths:
            issues.append("нет файлов книг: %d" % len(missing_paths))
        if not total_ok:
            issues.append("сводная без «Общий итог»")
        problems += len(issues)
        print("%-9s отчётов %-3d строк %-5d сводная %-4d %s"
              % (report_type, len(by_type.get(report_type, [])), len(rows), len(pivot),
                 "ok" if not issues else "ЗАМЕЧАНИЯ: " + "; ".join(issues)))
    print("Книг: %d, замечаний: %d" % (len(books), problems))
    return 1 if problems else 0


if __name__ == "__main__":
    raise SystemExit(main())
