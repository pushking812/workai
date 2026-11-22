"""Сквозной прогон папки: штамп → хэш/версия → запись в SQLite (Этап 1.5).

Запуск:
    python -m scripts.process_folder ВОР

Для каждого документа папки разбирается штамп, считается SHA-256,
определяется, новый это документ / новая версия / второй вариант, и всё
пишется в `data/app.db` (данные таблиц — в `document_tables`/`document_rows`).
В конце печатается таблица со всеми реквизитами
штампа.
Кроме TSV пишется `_report_<папка>.xlsx`; ход работы и итог - как в остальных
скриптах (см. scripts/README.md), проблемные файлы перечислены с причиной.
"""

from __future__ import annotations

import argparse
import json
import os
import sys

from core import database, exports
from core.doc_converter import is_doc_file, read_doc_stamp_source
from core.documents_import import store_document
from core.hasher import process_file_entry
from core.parsers.stamp_parser import parse_stamp
from core.statuses import FileStatus

CONVERTED_DIR = os.path.join("data", "converted")
EXPORTS_DIR = os.path.join("data", "exports")
SUPPORTED = (".docx", ".doc")
STATUS_SAVED = FileStatus.SAVED.value
STATUS_ERROR = FileStatus.ERROR.value


def collect_documents(folder: str) -> list[str]:
    """Документы Word в папке (без вложенных папок), по алфавиту."""
    paths = [
        os.path.join(folder, name)
        for name in os.listdir(folder)
        if os.path.splitext(name)[1].lower() in SUPPORTED
        and os.path.isfile(os.path.join(folder, name))
    ]
    return sorted(paths, key=lambda path: os.path.basename(path).lower())


def _process_one(path: str, connection) -> dict:
    """Один документ: штамп, хэш/версия, запись в БД и данные таблиц."""
    stamp_path = read_doc_stamp_source(path, CONVERTED_DIR)
    stamp = parse_stamp(stamp_path)
    if is_doc_file(path) and stamp_path == path:
        # Word недоступен: без конвертации штамп не прочитать.
        stamp["stamp_status"] = "UNSUPPORTED"
    result = process_file_entry(path, connection, stamp=stamp)

    document = database.get_file_by_id(connection, result["file_id"]) or {}
    summary = store_document(document, connection)
    if summary.get("rows"):
        database.update_file_status(connection, result["file_id"], STATUS_SAVED)
    else:
        database.update_file_status(
            connection,
            result["file_id"],
            STATUS_ERROR,
            error_message=summary.get("message") or "таблицы не извлечены",
        )
    return {
        **stamp,
        **result,
        "file": os.path.basename(path),
        "status": STATUS_SAVED if summary.get("rows") else STATUS_ERROR,
        "tables": int(summary.get("tables") or 0),
        "rows": int(summary.get("rows") or 0),
        "variant_group": document.get("variant_group"),
        "stage_codes": json.loads(document.get("meta_json") or "{}").get("stage_codes", {}),
    }


def process_folder(
    folder: str,
    db_path: str | None = None,
    progress: bool = False,
    errors: list | None = None,
) -> list[dict]:
    """Прогоняет папку через пайплайн и возвращает строки для таблицы.

    Без `errors` исключение при разборе файла прерывает прогон (как раньше).
    Если передан список, файл с исключением не прерывает прогон: в список
    добавляется (имя файла, причина), в строки он не попадает.
    """
    connection = database.init_db(db_path)
    rows: list[dict] = []
    try:
        documents = collect_documents(folder)
        for number, path in enumerate(documents, start=1):
            if progress:
                print("[%d/%d] %s ..." % (number, len(documents), os.path.basename(path)),
                      end=" ", file=sys.stderr, flush=True)
            try:
                row = _process_one(path, connection)
            except Exception as error:  # noqa: BLE001
                if errors is None:
                    raise
                errors.append((os.path.basename(path), "%s: %s" % (type(error).__name__, str(error)[:150])))
                if progress:
                    print("ОШИБКА: %s" % errors[-1][1], file=sys.stderr, flush=True)
                continue
            rows.append(row)
            if progress:
                print("%s, таблиц: %d, строк: %d" % (row["result"], row["tables"], row["rows"]),
                      file=sys.stderr, flush=True)
    finally:
        connection.close()
    return rows


HEADER = (
    "файл",
    "штамп",
    "статус",
    "шифр",
    "проект",
    "раздел",
    "тип",
    "изм.",
    "дата",
    "лист",
    "листов",
    "результат",
    "текущая",
    "id",
    "таблиц",
    "шифр П",
    "шифр Р",
)


def _row_values(row: dict) -> tuple:
    """Значения одной строки в порядке HEADER (общие для TSV и xlsx)."""
    return (
        row["file"],
        row["stamp_status"],
        row["status"],
        row["doc_code"] or "-",
        row["project_code"] or "-",
        row["section_code"] or "-",
        row["doc_type"] or "-",
        row["revision"],
        row["revision_date"] or "-",
        row["sheet"] if row["sheet"] is not None else "-",
        row["sheets_total"] if row["sheets_total"] is not None else "-",
        row["result"],
        row["is_current"],
        row["file_id"],
        row["tables"],
        (row.get("stage_codes") or {}).get("П", "-"),
        (row.get("stage_codes") or {}).get("Р", "-"),
    )


def format_rows(rows: list[dict]) -> str:
    """Таблица реквизитов штампа в текстовом виде."""
    lines = ["\t".join(HEADER)]
    for row in rows:
        lines.append("\t".join(str(value) for value in _row_values(row)))
    return "\n".join(lines)


def collect_problems(rows: list[dict], errors: list) -> list[tuple[str, str, str]]:
    """Файлы с ошибкой или с неполным штампом: (пометка, файл, причина)."""
    problems = [("ОШИБКА", name, reason) for name, reason in errors]
    for row in rows:
        if row["status"] == STATUS_ERROR:
            problems.append(("ОШИБКА", row["file"], "таблицы не извлечены"))
        if row["stamp_status"] != "OK":
            problems.append(("ШТАМП НЕ ПОЛНЫЙ", row["file"], "stamp_status = %s" % row["stamp_status"]))
    return problems


def write_report_xlsx(rows: list[dict], problems: list, path: str) -> str:
    """Тот же отчёт по штампам в xlsx, ниже - проблемные файлы с причиной."""
    from scripts.report_utils import write_workbook

    sheet = {
        "title": "Штампы",
        "header": list(HEADER),
        "rows": [list(_row_values(row)) for row in rows],
        "problems": problems,
        "freeze": "B2",
        "widths": {1: 48},
    }
    return write_workbook(path, [sheet])


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Разбор штампов папки в БД")
    parser.add_argument("folder", nargs="?", default="ВОР", help="папка с документами")
    parser.add_argument("--db", default=None, help="путь к файлу БД")
    parser.add_argument("--verbose", action="store_true",
                        help="напечатать таблицу реквизитов штампа в stdout")
    args = parser.parse_args(argv)

    db_path = args.db or database.DB_PATH

    if not os.path.isdir(args.folder):
        print("нет папки: " + args.folder, file=sys.stderr)
        return 2

    exports_dir = exports.exports_dir_for(db_path, EXPORTS_DIR)
    # Ход работы (папка, счётчик файлов) идёт в stderr, итог - в stdout.
    print("Папка к обработке:\n  %s (файлов: %d)" % (args.folder, len(collect_documents(args.folder))),
          file=sys.stderr)
    print("БД: %s" % os.path.abspath(db_path), file=sys.stderr)
    print("Папка результата (отчёты): %s" % os.path.abspath(exports_dir), file=sys.stderr, flush=True)

    failed: list[tuple[str, str]] = []
    rows = process_folder(args.folder, args.db, progress=True, errors=failed)

    os.makedirs(exports_dir, exist_ok=True)
    base = "_report_%s" % os.path.basename(os.path.abspath(args.folder))
    report_path = os.path.join(exports_dir, base + ".tsv")
    with open(report_path, "w", encoding="utf-8-sig", newline="") as handle:
        handle.write(format_rows(rows))
    problems = collect_problems(rows, failed)
    xlsx_result = write_report_xlsx(rows, problems, os.path.join(exports_dir, base + ".xlsx"))
    if args.verbose:
        print(format_rows(rows))

    counts: dict[str, int] = {}
    for row in rows:
        counts[row["result"]] = counts.get(row["result"], 0) + 1
    errors = [row["file"] for row in rows if row["status"] == STATUS_ERROR] + [name for name, _ in failed]
    total = len(rows) + len(failed)
    print("Файлов: %d (%s)" % (len(rows), ", ".join("%s: %d" % item for item in sorted(counts.items()))))
    print("Обработано: %d из %d" % (len(rows) - sum(1 for r in rows if r["status"] == STATUS_ERROR), total))
    print("Папка отчётов: %s" % exports_dir)
    print("Отчёт по штампам: %s" % report_path)
    print("Отчёт по штампам (xlsx): %s" % xlsx_result)
    if errors:
        print("Ошибки (%d): %s" % (len(errors), "; ".join(errors)))
    for mark, name, reason in problems:
        print("  %s: %s - %s" % (mark, name, reason))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
