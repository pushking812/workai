"""Ставит маркер версии шаблонов Power Query (этап 8 переработки, ТЗ п. 10.2).

Версия шаблона живёт в самой книге (имя `TemplateVersion` в `xl/workbook.xml`),
поэтому копия шаблона несёт версию, с которой собрана, а `core/query_builder`
сверяет её с `core.versions.TEMPLATE_VERSION` и останавливает сборку при
расхождении. Шаблоны `*.xlsx` в `.gitignore`: после правки запросов версию
поднимают в `core/versions.py` и прогоняют этот скрипт. Повторный запуск
ничего не меняет.

    python -X utf8 scripts/set_template_version.py            # шаблоны приложения
    python -X utf8 scripts/set_template_version.py --version 2
    python -X utf8 scripts/set_template_version.py "PQ/ВОР/шаблон ВОР.xlsx"
"""

from __future__ import annotations

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from core import query_builder, versions, workbook  # noqa: E402


def templates() -> list[str]:
    """Шаблоны, которые собирает приложение: книги типов и общая книга ВОР+СО."""
    return [spec["path"] for spec in query_builder.TEMPLATES.values()] + [
        query_builder.VOR_SO_TEMPLATE["path"]
    ]


def main(argv: list[str]) -> int:
    args = list(argv)
    version = versions.TEMPLATE_VERSION
    if "--version" in args:
        index = args.index("--version")
        if index + 1 >= len(args):
            print("после --version нужен номер версии", file=sys.stderr)
            return 1
        version = args[index + 1]
        del args[index:index + 2]
    code = 0
    for book in args or templates():
        if not os.path.isfile(book):
            print("ОШИБКА: нет книги %s" % book)
            code = 1
            continue
        try:
            changed = versions.stamp_template(book, version)
        except workbook.WorkbookError as exc:
            print("ОШИБКА: %s: %s" % (book, exc))
            code = 1
            continue
        print("%s: %s" % (book, "версия %s записана" % version if changed
                          else "версия %s уже стоит" % version))
    return code


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
