"""Лист `ДанныеДокументов`: в его таблице всегда есть строка данных.

Книгу, где таблица состоит из одной строки заголовка, Excel не открывает (COM отдаёт
0x800A03EC), поэтому `ensure_table` создаёт пустую строку 2, а `fill_table` с пустым
набором строк не сжимает диапазон до шапки. Тест держит это правило.
"""

from __future__ import annotations

import os
import shutil

import openpyxl
import pytest

from core import query_builder, workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
pytestmark = pytest.mark.skipif(
    not os.path.isfile(os.path.join(ROOT, query_builder.TEMPLATES["ВОР"]["path"])),
    reason="нет шаблона ВОР")

COLUMNS = ["КлючФайла", "ИмяФайла", "Таблица"]
SHEET = query_builder.DATA_SHEET


def _book(tmp_path) -> str:
    path = os.path.join(str(tmp_path), "book.xlsx")
    shutil.copy(os.path.join(ROOT, query_builder.TEMPLATES["ВОР"]["path"]), path)
    return path


def _ref(path: str) -> str:
    book = openpyxl.load_workbook(path)
    try:
        return book[SHEET].tables[SHEET].ref
    finally:
        book.close()


def _row_count(ref: str) -> int:
    first, last = ref.split(":")
    return int("".join(ch for ch in last if ch.isdigit())) - int("".join(ch for ch in first if ch.isdigit()))


def test_ensure_table_leaves_data_row(tmp_path):
    path = _book(tmp_path)
    workbook.ensure_table(path, SHEET, SHEET, COLUMNS)
    assert _row_count(_ref(path)) >= 1


def test_fill_table_without_rows_keeps_data_row(tmp_path):
    path = _book(tmp_path)
    workbook.ensure_table(path, SHEET, SHEET, COLUMNS)
    workbook.fill_table(path, SHEET, SHEET, COLUMNS, [])
    assert _row_count(_ref(path)) >= 1
    book = openpyxl.load_workbook(path)
    try:
        assert [cell.value for cell in book[SHEET][1]][:3] == COLUMNS
    finally:
        book.close()
