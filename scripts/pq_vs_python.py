"""Сверка Python-таблицы с выводом Power Query (эталон — шаблоны PQ).

Эталон получается инструментами из `scripts/`:
  powershell -File scripts\\pq_eval.ps1 -Workbook <книга.xlsx> -FormulaFile <ФайлBinary.m> -OutFile <файл>
  powershell -File scripts\\pq_refresh_check.ps1 -Workbook <книга.xlsx> -OutDir <папка>
Оба выгружают значения в UTF-16 TSV (pq_eval пишет его с расширением .xlsx, файл не zip).

Запуск:
  python -X utf8 scripts/pq_vs_python.py --pq <эталон> --kind vor|so [--db data/app.db]

Сравниваются состав и порядок колонок, набор строк (ключ: файл, таблица, строка) и
значения по каждой колонке. Код возврата 1 — есть расхождения.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import os
import sys
import zipfile
from typing import Any

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from core import database  # noqa: E402
from core.pq_model import build  # noqa: E402

KEY = ("ИмяФайла", "Таблица", "Строка")
# Таблица связи «строка ВОР — строка СО»: строка идентифицируется парой строк.
LINK_KEY = ("ИмяФайла", "Таблица", "Строка", "СО_ИмяФайла", "СО_Таблица", "СО_Строка")
KEYS = {"vor": KEY, "so": KEY, "link": LINK_KEY}



def read_reference(path: str) -> tuple[list[str], list[list[Any]]]:
    """Эталон: xlsx (openpyxl) или UTF-16 TSV, как его пишут pq_eval/pq_refresh_check."""
    if zipfile.is_zipfile(path):
        import openpyxl

        workbook = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            rows = [list(row) for row in workbook.worksheets[0].iter_rows(values_only=True)]
        finally:
            workbook.close()
    else:
        with open(path, encoding="utf-16", newline="") as handle:
            rows = [list(row) for row in csv.reader(handle, delimiter="\t")]
    if not rows:
        raise SystemExit(f"пустой эталон: {path}")
    header = [str(name or "").strip() for name in rows[0]]
    # Хвостовая пустая строка в выгрузке (Excel иногда пишет её последней) — не данные.
    body = [row for row in rows[1:] if any(str(cell or "").strip() for cell in row)]
    return header, body


def _number(value: Any) -> float | None:
    text = str(value).strip().replace("\xa0", "").replace(" ", "").replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def norm(value: Any) -> Any:
    """Значение в сравнимый вид: пусто -> '', даты -> серийный номер Excel, числа -> float."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return value
    if isinstance(value, (dt.datetime, dt.date)):
        date = value.date() if isinstance(value, dt.datetime) else value
        return date.toordinal() - dt.date(1899, 12, 30).toordinal()
    if isinstance(value, (int, float)):
        number = round(float(value), 9)
        return int(number) if number.is_integer() else number
    text = str(value).strip()
    if not text:
        return ""
    number = _number(text)
    return number if number is not None and any(ch.isdigit() for ch in text) else text


def _key(header: list[str], row: list[Any], names: tuple[str, ...] = KEY) -> tuple:
    values = []
    for name in names:
        index = header.index(name)
        value = row[index] if index < len(row) else ""
        text = str(value if value is not None else "").strip()
        values.append(int(text) if name != "ИмяФайла" and name != "СО_ИмяФайла" and text.isdigit() else text)
    return tuple(values)


def compare(header: list[str], rows: list[list[Any]],
            py_header: list[str], py_rows: list[list[Any]],
            examples: int = 3, names: tuple[str, ...] = KEY) -> dict[str, Any]:
    """Расхождения по колонкам и строкам (без вывода; для тестов и отчёта)."""
    result: dict[str, Any] = {"header_mismatch": False, "missing_rows": 0, "extra_rows": 0,
                              "columns": {}, "compared": 0}
    if header != py_header:
        result["header_mismatch"] = True
    expected = {_key(header, row, names): row for row in rows}
    actual = {_key(py_header, row, names): row for row in py_rows}
    result["missing_rows"] = len(set(expected) - set(actual))
    result["extra_rows"] = len(set(actual) - set(expected))
    limit = min(len(header), len(py_header))
    for name in header[:limit]:
        column: list[str] = []
        index = header.index(name)
        if name not in py_header:
            result["columns"][name] = ["нет колонки в Python"]
            continue
        py_index = py_header.index(name)
        for key in set(expected) & set(actual):
            left, right = norm(expected[key][index]), norm(actual[key][py_index])
            result["compared"] += 1
            if left != right and len(column) < examples:
                column.append(f"{key}: PQ={left!r} Python={right!r}")
        if column:
            result["columns"][name] = column
    return result


def _file_ids(connection: Any, filenames: list[str]) -> list[int]:
    ids: list[int] = []
    for name in filenames:
        rows = connection.execute(
            "SELECT id FROM files WHERE filename = ? ORDER BY is_current DESC, id", (name,)
        ).fetchall()
        if rows:
            ids.append(int(rows[0]["id"]))
        else:
            print(f"  в БД нет файла: {name}")
    return ids


def main() -> int:
    parser = argparse.ArgumentParser(description="Сверка Python-таблицы с эталоном Power Query")
    parser.add_argument("--pq", required=True, help="выгрузка эталона (xlsx или UTF-16 TSV)")
    parser.add_argument("--kind", required=True, choices=("vor", "so", "link"),
                        help="какая таблица строится (link — связь «строка ВОР — строка СО»)")
    parser.add_argument("--db", default=os.path.join(ROOT, "data", "app.db"))
    parser.add_argument("--examples", type=int, default=3)
    args = parser.parse_args()

    header, rows = read_reference(args.pq)
    if "ИмяФайла" not in header:
        print(f"в эталоне нет колонки «ИмяФайла»: {header}")
        return 2
    if args.kind in ("vor", "so") and "ИдСтроки" in header:
        # `ВОР_Строки`/`СО_Строки` отбрасывают строки без `ИдСтроки` (пустая строка таблицы
        # шаблона, подпись «Итог», файл с ошибкой чтения) — выгрузка `ФайлBinary` их показывает.
        index = header.index("ИдСтроки")
        rows = [row for row in rows if index < len(row) and str(row[index] or "").strip()
                and str(row[index]).strip() != "Итог"]
        if "Строка" in header:
            # Строка без номера — обрывок таблицы шаблона, а не данные.
            number = header.index("Строка")
            rows = [row for row in rows if number < len(row) and str(row[number] or "").strip()]
    names = KEYS[args.kind]
    if any(name not in header for name in names):
        print(f"в эталоне нет колонок ключа строки {names}: {header}")
        return 2
    filenames = list(dict.fromkeys(
        str(row[header.index(name)] if header.index(name) < len(row) else "").strip()
        for row in rows for name in names if name.endswith("ИмяФайла")))
    connection = database.init_db(args.db)
    try:
        file_ids = _file_ids(connection, [name for name in filenames if name])
        if not file_ids:
            print("документы эталона не найдены в БД — сверять нечего")
            return 2
        py_header, py_rows = build(args.kind, connection, file_ids)
    finally:
        connection.close()

    result = compare(header, rows, py_header, py_rows, args.examples, names)
    print(f"эталон: {args.pq} ({len(rows)} строк, {len(header)} колонок)")
    print(f"python: {args.kind} ({len(py_rows)} строк, {len(py_header)} колонок)")
    if result["header_mismatch"]:
        print("  РАСХОЖДЕНИЕ ШАПКИ:")
        print(f"    PQ:     {header}")
        print(f"    Python: {py_header}")
    if result["missing_rows"] or result["extra_rows"]:
        print(f"  строки: нет в Python {result['missing_rows']}, лишних {result['extra_rows']}")
    if result["columns"]:
        print(f"  расхождения по колонкам ({len(result['columns'])}):")
        for name, items in result["columns"].items():
            print(f"    {name}:")
            for item in items:
                print(f"      {item}")
    total = sum(len(items) for items in result["columns"].values())
    ok = (not result["header_mismatch"] and not result["missing_rows"]
          and not result["extra_rows"] and not total)
    print("Итог: совпало" if ok else f"Итог: расхождения есть (примеров {total})")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
