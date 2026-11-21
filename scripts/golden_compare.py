"""Сверка книг-эталонов (Этап 0 переработки).

Сравнивает значения и порядок строк по листам, стили и форматирование не
учитываются. Используется скриптами и тестами `tests/test_golden_compare.py`.

    python scripts/golden_compare.py <книга A> <книга B> [--sheets Сводная,...]
"""

from __future__ import annotations

import datetime as dt
import sys
from typing import Any

# Сколько отличий показывать в ответе (остальные только считаются).
MAX_DIFFS = 20
# Допуск сравнения дробных чисел: 0.1 + 0.2 не должно давать отличие.
NUMBER_DIGITS = 9


def normalize(value: Any) -> Any:
    """Значение ячейки в сравнимый вид: пусто -> '', числа -> round, даты -> ISO."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        number = round(float(value), NUMBER_DIGITS)
        return int(number) if number.is_integer() else number
    if isinstance(value, (dt.datetime, dt.date, dt.time)):
        return value.isoformat()
    return str(value).strip()


def sheet_values(path: str, sheet: str) -> list[list[Any]]:
    """Значения листа построчно (без формул, только вычисленные значения)."""
    import openpyxl

    workbook = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        if sheet not in workbook.sheetnames:
            raise KeyError(f"в книге {path} нет листа {sheet}")
        return [list(row) for row in workbook[sheet].iter_rows(values_only=True)]
    finally:
        workbook.close()


def _trim(rows: list[list[Any]]) -> list[list[Any]]:
    """Убирает пустые строки в конце листа (Excel дописывает их сам)."""
    end = len(rows)
    while end > 0 and all(value in ("", None) for value in rows[end - 1]):
        end -= 1
    return [list(row) for row in rows[:end]]


def compare_sheets(rows_a: list[list[Any]], rows_b: list[list[Any]]) -> dict[str, Any]:
    """Сравнивает два листа построчно и по ячейкам."""
    a = [[normalize(v) for v in row] for row in _trim(rows_a)]
    b = [[normalize(v) for v in row] for row in _trim(rows_b)]
    diffs: list[dict[str, Any]] = []
    total = 0
    for index in range(max(len(a), len(b))):
        row_a = a[index] if index < len(a) else []
        row_b = b[index] if index < len(b) else []
        for column in range(max(len(row_a), len(row_b))):
            value_a = row_a[column] if column < len(row_a) else ""
            value_b = row_b[column] if column < len(row_b) else ""
            if value_a == value_b:
                continue
            total += 1
            if len(diffs) < MAX_DIFFS:
                diffs.append({
                    "row": index + 1,
                    "column": column + 1,
                    "a": value_a,
                    "b": value_b,
                })
    return {
        "status": "equal" if total == 0 else "different",
        "diff_count": total,
        "rows_a": len(a),
        "rows_b": len(b),
        "diffs": diffs,
    }


def compare_books(path_a: str, path_b: str, sheets: list[str] | None = None) -> dict[str, Any]:
    """Сравнивает книги по листам. Без `sheets` берётся объединение имён листов."""
    import openpyxl

    names: list[str]
    if sheets:
        names = list(sheets)
    else:
        books = []
        for path in (path_a, path_b):
            workbook = openpyxl.load_workbook(path, read_only=True)
            try:
                books.append(list(workbook.sheetnames))
            finally:
                workbook.close()
        names = list(dict.fromkeys([*books[0], *books[1]]))
    result: dict[str, Any] = {"sheets": {}, "diff_count": 0, "missing_sheets": []}
    for name in names:
        try:
            left = sheet_values(path_a, name)
            right = sheet_values(path_b, name)
        except KeyError:
            result["missing_sheets"].append(name)
            continue
        comparison = compare_sheets(left, right)
        result["sheets"][name] = comparison
        result["diff_count"] += comparison["diff_count"]
    result["status"] = (
        "equal" if not result["diff_count"] and not result["missing_sheets"] else "different"
    )
    return result


def describe(result: dict[str, Any]) -> str:
    """Короткий текст для консоли и сообщений тестов."""
    if result["status"] == "equal":
        return "совпало: листов %d" % len(result["sheets"])
    lines = ["отличий: %d" % result["diff_count"]]
    if result["missing_sheets"]:
        lines.append("нет листа в одной из книг: " + ", ".join(result["missing_sheets"]))
    for name, sheet in result["sheets"].items():
        if sheet["status"] == "equal":
            continue
        lines.append(
            "%s: отличий %d, строк %d/%d"
            % (name, sheet["diff_count"], sheet["rows_a"], sheet["rows_b"])
        )
        for diff in sheet["diffs"][:5]:
            lines.append(
                "  R%dC%d: %r != %r" % (diff["row"], diff["column"], diff["a"], diff["b"])
            )
    return "\n".join(lines)


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    sheets: list[str] | None = None
    if "--sheets" in args:
        index = args.index("--sheets")
        sheets = [name for name in args[index + 1].split(",") if name]
        del args[index:index + 2]
    if len(args) != 2:
        print("Использование: golden_compare.py <книга A> <книга B> [--sheets Лист1,Лист2]")
        return 2
    result = compare_books(args[0], args[1], sheets)
    print(describe(result))
    return 0 if result["status"] == "equal" else 1


if __name__ == "__main__":
    raise SystemExit(main())
