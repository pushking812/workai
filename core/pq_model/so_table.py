"""Таблица `ФайлBinary` СО (21 колонка) — эталон `PQ/СО/шаблон СО.xlsx`.

Заполняются идентификация строки и роли документа. Вычисляемые PQ поля
(`Раздел`, `РазделНПП`, `Комплект`, `Проверка`, `КлючСО`) пока пустые —
переносятся шагами `СО/ФайлBinary.pq`, см. `docs/pq_parity.md`.
"""

from __future__ import annotations

from typing import Any

from core.pq_model import common

COLUMNS = (
    "ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица", "Строка",
    "Раздел", "РазделНПП", "Комплект", "NПП", "НаименованиеИТехХар", "ТипМаркаОбозначение",
    "КодПродукции", "Поставщик", "ЕдИзм", "КолВо", "Масса1ЕдКг", "Примечание", "Проверка",
    "КлючСО",
)

# Роли, которые берутся из канонической строки документа: имя в книге -> каноническое имя.
ROLES = {
    "NПП": "NПП",
    "НаименованиеИТехХар": "НаименованиеИТехХар",
    "ТипМаркаОбозначение": "ТипМаркаОбозначение",
    "КодПродукции": "КодПродукции",
    "Поставщик": "Поставщик",
    "ЕдИзм": "ЕдИзм",
    "КолВо": "КолВо",
    "Масса1ЕдКг": "Масса1ЕдКг",
    "Примечание": "Примечание",
}

# Поля, которые PQ вычисляет запросом, а Python пока не переносил.
PENDING = ("Раздел", "РазделНПП", "Комплект", "Проверка", "КлючСО")


def build(connection: Any, file_ids: list[int]) -> tuple[list[str], list[list[Any]]]:
    rows: list[dict[str, Any]] = []
    for file_id in file_ids:
        rows.extend(common.document_rows(connection, int(file_id)))
    rows.sort(key=common.sort_key)
    table: list[list[Any]] = []
    for row in rows:
        item: list[Any] = [row.get(name) if name in common.IDENTITY else "" for name in COLUMNS]
        for name, canonical in ROLES.items():
            item[COLUMNS.index(name)] = common.role_value(row, canonical)
        table.append(item)
    return list(COLUMNS), table
