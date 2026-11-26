"""Прогон КЖ по документам папки: сверка канонических строк с Python-эталоном.

Запуск (из корня проекта):
    python -I -X utf8 scripts/kzh_stand.py [--folder РД] [--out data/reports/_kzh_stand] [--books]

Каждый документ Word с шапкой кабельного журнала («КЖ» или «кабельный» в имени)
сохраняется штатным путём (`scripts.process_folder._process_one` →
`core.documents_import.store_document`) во временную БД — рабочая `data/app.db`
не затрагивается. Затем по каждому файлу:

* строки книги КЖ (`core.kzh`) сверяются с эталоном `core.cable_docs.read_kzh`
  (марка, сечение, длина «по проекту»): строки по порядку и сумма длины;
* заголовки без канонической роли (`meta_json.mapping_unresolved`) считаются
  расхождением;
* с `--books` собираются книги КЖ по комплектам в `--out` и проверяется шапка
  листа `Данные` (`core.kzh.COLUMNS`).

Результат — ход работы в консоли и xlsx-сводка `kzh_stand_<метка>.xlsx`; код
возврата 1, если есть расхождения (как у `scripts/run_kit_check.py`).
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Font  # noqa: E402

from core import (  # noqa: E402
    cable_docs, database, documents_store, kit_report, kit_rows, kzh, pivot, report_book,
)
from core.doc_converter import read_doc_stamp_source  # noqa: E402
from core.parsers.numbering_fix import numbering_fixed  # noqa: E402
from scripts import process_folder  # noqa: E402

CONVERTED_DIR = os.path.join("data", "converted")
DEFAULT_FOLDER = "РД"
DEFAULT_OUT = os.path.join("data", "reports", "_kzh_stand")
SUPPORTED = (".doc", ".docx")
NAME_MARKERS = ("кж", "кабел")
# Канонические роли, по которым КЖ сверяется с эталоном: марка, сечение, длина.
CHECK_ROLES = {
    "Марка": "КабельПровод|ПоПроекту|Марка",
    "Сечение": "КабельПровод|ПоПроекту|КолЧислоИСечЖил",
    "Длина": "КабельПровод|ПоПроекту|ДлинаМ",
}
FILES_HEADER = ("Файл", "Профиль", "Таблиц", "Строк", "Сумма длины",
                "Заголовки без роли", "Расхождение")
DIFF_HEADER = ("Файл", "Что", "Ожидалось", "Получено")
BOOKS_HEADER = ("Книга КЖ", "Строк", "Шапка")


def find_files(folder: str) -> list[Path]:
    """Документы Word, похожие на КЖ по имени («КЖ» или «кабельный»)."""
    root = Path(folder)
    if not root.exists():
        return []
    return sorted(
        (path for path in root.rglob("*")
         if path.suffix.lower() in SUPPORTED and path.is_file()
         and not path.name.startswith("~$")
         and any(marker in path.name.lower() for marker in NAME_MARKERS)),
        key=lambda path: str(path).lower(),
    )


def profile_of(connection, file_id: int) -> str:
    """Профиль шапки журнала по каноническим ролям сохранённой таблицы."""
    for table in documents_store.load_tables(connection, int(file_id)):
        names = set(table.get("canonical_headers") or [])
        if names & set(kzh.KZH_ORDER):
            if any(name.startswith("ПроходЧерез|") for name in names):
                return "cable_pipes"
            if "УчастокТрассыКаб" in names:
                return "cable_section"
            return "cable_basic"
    return ""


def canonical_rows(connection, file_id: int) -> list[tuple[str, str, str]]:
    """Строки (марка, сечение, длина) из сохранённых данных документа."""
    rows: list[tuple[str, str, str]] = []
    for table in documents_store.load_tables(connection, int(file_id)):
        for row in documents_store.load_rows(connection, table["id"]):
            canonical = row.get("canonical") or {}
            values = tuple(str(canonical.get(CHECK_ROLES[name]) or "").strip()
                           for name in ("Марка", "Сечение", "Длина"))
            if any(values):
                rows.append(values)
    return rows


def reference_rows(path: str) -> list[tuple[str, str, str]]:
    """Те же строки по Python-эталону `core.cable_docs.read_kzh`."""
    source = read_doc_stamp_source(path, CONVERTED_DIR)
    with numbering_fixed(source) as readable:
        rows = cable_docs.read_kzh(readable, with_code=False)
    out: list[tuple[str, str, str]] = []
    for row in rows:
        values = tuple(str(row.get(name) or "").strip() for name in ("Марка", "Сечение", "Длина"))
        if any(values):
            out.append(values)
    return out


def length_sum(rows: list[tuple[str, str, str]]) -> float:
    """Сумма длин строк: числа с запятой разбирает `pivot.as_length_number`.

    Склеенная ячейка (`'87 130 84'`) числом не считается — это ловит проверка
    `raw_length_sum`, а не тихая сумма в миллионы метров.
    """
    return round(sum(pivot.as_length_number(row[2]) or 0.0 for row in rows), 3)


def raw_length_sum(path: str) -> float:
    """Сумма чисел в ячейках длины «по проекту» прямо по строкам ячеек документа.

    Проверка не зависит от разбора строк (`parse_table`, `cable_positions`):
    если ячейка склеена из нескольких позиций, здесь всё равно видно сумму
    (`87 + 130 + 84`), и расхождение с книгой ловится.
    """
    from core.parsers.cable_positions import cable_roles
    from core.parsers.docx_parser import extract_tables_with_lines
    from core.parsers.header_profiles import join_levels, scan_headers

    source = read_doc_stamp_source(path, CONVERTED_DIR)
    with numbering_fixed(source) as readable:
        tables, lines = extract_tables_with_lines(readable)
    total = 0.0
    index: int | None = None
    for table, table_lines in zip(tables, lines):
        scan = scan_headers(table)
        headers = [join_levels(scan, position) for position in range(scan.width)]
        # Таблица-продолжение журнала приходит без шапки: колонку берём из
        # предыдущей таблицы с шапкой (как `_expand_positions` при разборе).
        own = cable_roles(headers).get("ДлинаМ")
        if own is not None:
            index = own
        if index is None:
            continue
        for row in table_lines[scan.data_start:]:
            cell = row[index] if index < len(row) else []
            total += sum(pivot.as_length_number(part) or 0.0 for part in cell)
    return round(total, 3)


def unresolved(connection, file_id: int) -> list[str]:
    """Заголовки без канонической роли по документу (`meta_json`)."""
    document = database.get_file_by_id(connection, int(file_id)) or {}
    try:
        meta = json.loads(document.get("meta_json") or "{}")
    except ValueError:
        meta = {}
    return list(meta.get("mapping_unresolved") or [])


def _text(value) -> str:
    """Значение расхождения для ячейки: кортеж — через `|`."""
    if value is None:
        return ""
    if isinstance(value, (list, tuple)):
        return " | ".join(str(item) for item in value)
    return str(value)


def compare(connection, file_id: int, path: str) -> dict:
    """Сверка одного файла: строки журнала, сумма длины, заголовки без роли."""
    expected = reference_rows(path)
    actual = canonical_rows(connection, file_id)
    problems: list[tuple[str, object, object]] = []
    for index in range(max(len(actual), len(expected))):
        got = actual[index] if index < len(actual) else None
        want = expected[index] if index < len(expected) else None
        if got != want:
            problems.append(("строка %d" % (index + 1), want, got))
            if len(problems) >= 5:
                break
    if length_sum(actual) != length_sum(expected):
        problems.append(("сумма длины", length_sum(expected), length_sum(actual)))
    raw = raw_length_sum(path)
    if round(length_sum(actual), 3) != raw:
        problems.append(("сумма длин по документу", raw, length_sum(actual)))
    for header in unresolved(connection, file_id):
        problems.append(("заголовок без роли", "", header))
    return {"expected": expected, "actual": actual, "problems": problems}


def _header_ok(path: str) -> bool:
    """Шапка листа `Данные` книги КЖ совпадает с каноническим составом."""
    import openpyxl

    book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        head = next(book[report_book.SHEET_DATA].iter_rows(max_row=1, values_only=True))
    finally:
        book.close()
    return list(head[:len(kzh.COLUMNS)]) == list(kzh.COLUMNS)


def build_books(connection, ids: list[int], db_path: str, out: str) -> list[list]:
    """Книги КЖ по комплектам в `out`: путь, число строк и состояние шапки."""
    if not ids:
        return []
    groups, _skipped = kit_rows.collect_groups(connection, ids)
    if not groups:
        return []
    try:
        books = kit_report.build_kit_reports(groups, out_dir=out, db_path=db_path)
    except kit_report.KitReportError as error:
        return [["ошибка сборки", "", str(error)]]
    built: list[list] = []
    for book in books:
        if book.get("doc_type") != "КЖ":
            continue
        header_ok = _header_ok(book["path"])
        built.append([os.path.abspath(book["path"]), book["rows"],
                      "ок" if header_ok else "НЕ СОВПАЛА"])
        print("      книга %s: строк %s, шапка %s" % (
            os.path.basename(book["path"]), book["rows"],
            "ок" if header_ok else "НЕ СОВПАЛА"), flush=True)
    return built


def summary(out: str, files: list[list], diffs: list[list], books: list[list]) -> str:
    """xlsx-сводка прогона: файлы, расхождения, собранные книги."""
    os.makedirs(out, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    target = os.path.join(out, "kzh_stand_%s.xlsx" % stamp)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Файлы"
    sheet.append(list(FILES_HEADER))
    for row in files:
        sheet.append(row)
    diff_sheet = workbook.create_sheet("Расхождения")
    diff_sheet.append(list(DIFF_HEADER))
    for row in diffs or [["", "", "", "расхождений нет"]]:
        diff_sheet.append(row)
    book_sheet = workbook.create_sheet("Книги")
    book_sheet.append(list(BOOKS_HEADER))
    for row in books or [["", "", "книги не собирались"]]:
        book_sheet.append(row)
    for ws in workbook.worksheets:
        for cell in ws[1]:
            cell.font = Font(bold=True)
    workbook.save(target)
    workbook.close()
    return target


def run(folder: str = DEFAULT_FOLDER, out: str = DEFAULT_OUT,
        books: bool = False, limit: int | None = None) -> int:
    """Прогон папки: сохранение КЖ во временную БД, сверка, книги, сводка."""
    files = find_files(folder)
    if limit:
        files = files[:limit]
    print("Папка %s: документов КЖ %d" % (os.path.abspath(folder), len(files)), flush=True)
    temp_dir = tempfile.mkdtemp(prefix="kzh_stand_")
    db_path = os.path.join(temp_dir, "stand.db")
    connection = database.init_db(db_path)
    file_rows: list[list] = []
    diffs: list[list] = []
    ids: list[int] = []
    book_rows: list[list] = []
    try:
        for number, path in enumerate(files, 1):
            print("  [%d/%d] %s" % (number, len(files), path.name), flush=True)
            result = process_folder._process_one(str(path), connection)
            file_id = int(result["file_id"])
            profile = profile_of(connection, file_id)
            if not profile:
                print("      не КЖ: нет колонок журнала, пропуск", flush=True)
                continue
            ids.append(file_id)
            check = compare(connection, file_id, str(path))
            status = "РАСХОЖДЕНИЕ" if check["problems"] else "ок"
            print("      %s: строк %d, сумма длины %s, %s" % (
                profile, len(check["actual"]), length_sum(check["actual"]), status),
                flush=True)
            file_rows.append([str(path), profile, int(result.get("tables") or 0),
                              len(check["actual"]), length_sum(check["actual"]),
                              len(unresolved(connection, file_id)), status])
            for what, want, got in check["problems"]:
                diffs.append([str(path), what, _text(want), _text(got)])
        if books:
            book_rows = build_books(connection, ids, db_path, out)
    finally:
        connection.close()
        shutil.rmtree(temp_dir, ignore_errors=True)
    target = summary(out, file_rows, diffs, book_rows)
    print("Итог: файлов КЖ %d, строк %d, сумма длины %s, расхождений %d" % (
        len(file_rows), sum(row[3] for row in file_rows),
        round(sum(row[4] for row in file_rows), 3), len(diffs)), flush=True)
    print("Сводка: %s" % os.path.abspath(target), flush=True)
    return 1 if diffs else 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Прогон КЖ и сверка с cable_docs.read_kzh")
    parser.add_argument("--folder", default=DEFAULT_FOLDER, help="папка с документами (по умолчанию РД)")
    parser.add_argument("--out", default=DEFAULT_OUT, help="куда писать книги и сводку")
    parser.add_argument("--books", action="store_true", help="собрать книги КЖ по комплектам")
    parser.add_argument("--limit", type=int, default=0, help="обработать первые N документов")
    args = parser.parse_args(argv)
    return run(args.folder, args.out, args.books, args.limit or None)


if __name__ == "__main__":
    sys.exit(main())

