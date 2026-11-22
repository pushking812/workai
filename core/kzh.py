"""Кабельный журнал (КЖ) в книге отчёта: канонический состав колонок и строки.

Многострочную шапку КЖ разбирает парсер (`core.parsers.header_profiles`): уровни
склеиваются через `|` (`Трасса|Начало`, `КабельПровод|ПоПроекту|Марка`), блок
«Проложен» отбрасывается, пустые колонки-артефакты не сохраняются, строки-разделы
(«КЛ-6кВ») остаются в данных. Роли колонок при сохранении документа раскладывает
`core.documents_import` по справочнику синонимов (`database.KZH_SYNONYMS`).

Здесь задан канонический порядок книги КЖ — 7 колонок. Проход через трубу,
протяжной ящик, кабельный лоток и бирки (`ПроходЧерез|*`, `NКабеляИЦвеБир`,
`МаркировкаКабелей|*`)
остаются только в сохранённых данных документа (БД и отчёт по документу) и в книгу
КЖ не идут — решение пользователя. Поэтому колонки, которых нет в `KZH_ORDER`,
не дописываются и в конец: книга КЖ всегда одинаковой формы.

Строки идут в порядке файлов, таблиц и строк документа; пустые строки
пропускаются. Колонка `ДлинаМ` пишется числом (`report_book.apply_model_formats`),
остальное — текстом как в документе.
"""

from __future__ import annotations

from typing import Any

from core import database, documents_store, pivot

# Колонки-источники строки: документ, номер таблицы и номер строки в документе.
IDENTITY: tuple[str, ...] = ("Документ", "Таблица", "Строка")
# Канонические колонки книги КЖ в порядке листа `Данные` (ключи парсера).
KZH_ORDER: tuple[str, ...] = (
    "ОбозначениеКабеляПро",
    "Трасса|Начало",
    "Трасса|Конец",
    "УчастокТрассыКаб",
    "КабельПровод|ПоПроекту|Марка",
    "КабельПровод|ПоПроекту|КолЧислоИСечЖил",
    "КабельПровод|ПоПроекту|ДлинаМ",
)
# Шапка листа `Данные`.
COLUMNS: tuple[str, ...] = IDENTITY + KZH_ORDER
# Колонки журнала, которые остаются только в сохранённых данных документа и в
# книгу КЖ не идут (решение пользователя). Вместе с `KZH_ORDER` они покрывают
# весь справочник канонических имён КЖ (`database.KZH_SYNONYMS`).
KZH_DROPPED: tuple[str, ...] = (
    "ПроходЧерез|Трубу|Обозначение",
    "ПроходЧерез|Трубу|ДиамПоСтаМм",
    "ПроходЧерез|Трубу|ДлинаМ",
    "ПроходЧерез|ПротяжЯщикN",
    "ПроходЧерез|КабЛотокМ",
    "NКабеляИЦвеБир",
    "МаркировкаКабелей|СторонаБирки|Лицевая",
    "МаркировкаКабелей|СторонаБирки|Оборотная",
)
# Колонки, значение которых пишется числом, а не текстом.
LENGTH_COLUMNS = frozenset({"КабельПровод|ПоПроекту|ДлинаМ"})


def value(name: str, raw: Any) -> Any:
    """Значение ячейки листа `Данные`: длина — числом, остальное как в документе."""
    if name in LENGTH_COLUMNS:
        number = pivot.as_number(raw)
        return number if number is not None else raw
    return raw


def build(connection: Any, file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    """Колонки и строки книги КЖ по сохранённым данным документов.

    Колонки берутся из правил окна «Роли столбцов…» (`core.column_rules`), по
    умолчанию — `KZH_ORDER`. Файлы идут по возрастанию id, таблицы — по `table_no`,
    строки — по `row_index`. Пустые строки документа и строки, где не заполнена
    ни одна каноническая колонка книги, пропускаются: в книгу идут только данные.
    """
    roles = _book_columns(connection)
    columns = list(IDENTITY) + roles
    rows: list[list[Any]] = []
    for file_id in sorted({int(i) for i in file_ids or []}):
        document = database.get_file_by_id(connection, file_id) or {}
        filename = document.get("filename") or ""
        for table in documents_store.load_tables(connection, file_id):
            for row in documents_store.load_rows(connection, table["id"]):
                canonical = row.get("canonical") or {}
                values = [canonical.get(name) or "" for name in roles]
                if row.get("is_empty") or not any(str(item).strip() for item in values):
                    continue
                rows.append([filename, table["table_no"], row["row_index"]]
                            + [value(name, item) for name, item in zip(roles, values)])
    return columns, rows


def _book_columns(connection: Any) -> list[str]:
    """Колонки книги по правилам; локальный импорт — `column_rules` берёт роли отсюда."""
    from core import column_rules

    return column_rules.book_columns(connection) or list(KZH_ORDER)
