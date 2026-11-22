"""Добавляет лист `ДанныеДокументов` в шаблоны книг ВОР и СО (этап 4 переработки).

Power Query читает данные документов из таблицы книги, а не из CSV, поэтому лист нужен
в шаблонах. Шаблоны `*.xlsx` в `.gitignore`: лист добавляется этим скриптом (zip-правка
через `core.workbook.ensure_table`), а не руками в Excel. Повторный запуск ничего не меняет.

Запуск: `python -X utf8 scripts/make_data_sheet.py [книга.xlsx ...]` — без аргументов
обрабатываются шаблоны из `core.query_builder.TEMPLATES`. Код запросов пишется отдельно
(`scripts/pq_sync.py import`, `scripts/make_so_template.py`).
"""

from __future__ import annotations

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from core import query_builder, workbook  # noqa: E402


def main(argv: list[str]) -> int:
    books = argv or [spec["path"] for spec in query_builder.TEMPLATES.values()]
    columns = [name for name, _ in query_builder.DATA_COLUMNS]
    code = 0
    for book in books:
        try:
            added = workbook.ensure_table(book, query_builder.DATA_SHEET, query_builder.DATA_SHEET, columns)
        except workbook.WorkbookError as exc:
            print("ОШИБКА: %s: %s" % (book, exc))
            code = 1
            continue
        print("%s: %s" % (book, "лист добавлен/дополнен" if added else "лист уже есть"))
    return code


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
