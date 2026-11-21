"""Таблица `ФайлBinary` ВОР (18 колонок) — эталон `PQ/ВОР/шаблон ВОР.xlsx`.

Заполняются идентификация строки и роли документа. Вычисляемые PQ поля
(`ДопКолВО`, `ЛистыРД`, `NППРДСО`, `Раздел`, `Проверка`) пока пустые —
переносятся шагами `ВОР_База.pq` / `ВОР/ФайлBinary.pq`, см. `docs/pq_parity.md`.
"""

from __future__ import annotations

from typing import Any

from core.pq_model import common

COLUMNS = (
    "ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица", "Строка",
    "NПП", "NВЛСР", "НаименованиеРабот", "ЕдИзм", "КолВо", "ДопКолВО", "ЛистыРД", "NППРДСО",
    "ФормулаРасРасОбъРабИРасМат", "Раздел", "Проверка",
)

# Роли, которые берутся из канонической строки документа: имя в книге -> каноническое имя.
ROLES = {
    "NПП": "NПП",
    "NВЛСР": "NЛСР",
    "НаименованиеРабот": "НаименованиеРабот",
    "ЕдИзм": "ЕдИзм",
    "КолВо": "КолВо",
    "ФормулаРасРасОбъРабИРасМат": "ФормулаРасчета",
}

# Поля, которые PQ вычисляет запросом, а Python пока не переносил.
PENDING = ("ДопКолВО", "ЛистыРД", "NППРДСО", "Раздел", "Проверка")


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
