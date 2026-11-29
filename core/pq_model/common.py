"""Чтение строк документа из БД для таблиц, сверяемых с выводом Power Query.

Эталон — листы-выгрузки шаблонов (`PQ/ВОР/шаблон ВОР.xlsx` → `ФайлBinary` и т.д.).
Здесь собираются только те поля, которые Python знает из БД: идентификация строки
и канонические роли документа. Вычисляемые поля PQ (Раздел, Проверка, КлючСО,
ЛистыРД, NППРДСО…) добавляются в модулях типов по мере переноса шагов `.pq`.

Нумерация `Строка`/`ИдСтроки` повторяет `fnReadTable` шаблонов: пустые строки
удаляются до нумерации (`БезПустых`), поэтому они не занимают номер. Ключ таблицы
документа — `<ИдФайла>_table_<N>` (пишется в `КлючФайла` листа `ДанныеДокументов`),
номера строк уникальны в книге.
"""

from __future__ import annotations

import datetime as dt
from typing import Any

from core import database, documents_store, kits

IDENTITY = ("ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица", "Строка")


def excel_serial(value: Any) -> int | None:
    """Дата → номер серийной даты Excel (как в PQ: 2026-05-20 → 46162)."""
    try:
        return (dt.date.fromisoformat(str(value)[:10]) - dt.date(1899, 12, 30)).days
    except ValueError:
        return None


def excel_date(value: Any) -> str:
    """Номер серийной даты Excel → «гггг-мм-дд» (в PQ `Date.ToText(ДатаИзм, "yyyy-MM-dd")`).

    Пустое или нечисловое значение даёт пустую строку, как `ДатаИзм = null` в PQ.
    """
    try:
        days = int(value)
    except (TypeError, ValueError):
        return ""
    return (dt.date(1899, 12, 30) + dt.timedelta(days=days)).isoformat()


def table_key(file_id: int, table_no: int) -> str:
    """Ключ таблицы документа для `ИдСтроки`: `<ИдФайла>_table_<N>`.

    Пишется в `КлючФайла` листа `ДанныеДокументов`; запросы PQ строят из него
    `ИдСтроки` (`КлючФайла & "|" & NСтроки`), поэтому Python обязан брать тот же ключ.
    """
    return "%d_table_%d" % (int(file_id), int(table_no))


def document_rows(connection: Any, file_id: int) -> list[dict[str, Any]]:
    """Строки документа: идентификация + канонические роли.

    Пустые строки отбрасываются до нумерации, как `БезПустых` в `fnReadTable`, а
    первая строка таблицы, где все значения — числа (`1;3;4;5`), считается
    нумерацией граф (`ЭтоНумерация`) и тоже не попадает в данные. Поэтому
    `Строка` и `ИдСтроки` совпадают с номерами строк таблицы в книге запросов.
    """
    document = database.get_file_by_id(connection, int(file_id))
    if document is None:
        return []
    kit_row = documents_store.get_kit(connection, document.get("kit_id")) or {}
    info = kits.kit_info(document, kit_date=kit_row.get("kit_date"))
    code = info.get("kit_code") or ""
    revision = info.get("kit_revision")
    revision_date = excel_serial(
        kit_row.get("kit_date") or info.get("kit_date") or document.get("revision_date"))
    rows: list[dict[str, Any]] = []
    for table in documents_store.load_tables(connection, int(file_id)):
        key = table_key(int(file_id), table["table_no"])
        headers = list(table.get("canonical_headers") or [])
        position = 0
        first_row = True
        for row in documents_store.load_rows(connection, table["id"]):
            cells = ["" if cell is None else str(cell) for cell in row.get("cells") or []]
            if not any(cell.strip() for cell in cells):
                continue  # PQ удаляет пустые строки до нумерации
            if first_row:
                first_row = False
                if _is_numbering_row(cells):
                    continue  # PQ пропускает строку нумерации граф
            position += 1
            rows.append({
                "ИдСтроки": f"{key}|{position}",
                "ШифрПроекта": code,
                "НомИзмПроекта": revision,
                "ДатаИзм": revision_date,
                "ИмяФайла": document.get("filename") or "",
                "Таблица": int(table["table_no"]),
                "Строка": position,
                "_canonical": row.get("canonical") or {},
                "_cells": cells,
                "_headers": headers,
            })
    return rows


def text(value: Any) -> str:
    """Значение в текст без крайних пробелов (None и пустое → "")."""
    return "" if value is None else str(value).strip()


def _is_numbering_row(cells: list[str]) -> bool:
    """`ЭтоНумерация` из `fnReadCsv`: все непустые значения строки — числа."""
    values = [cell.strip() for cell in cells if cell.strip()]
    if not values:
        return False
    for value in values:
        text_value = value.replace("\xa0", "").replace(" ", "").replace(",", ".")
        try:
            float(text_value)
        except ValueError:
            return False
    return True


def role_text(row: dict[str, Any], name: str, aliases: dict[str, str] | None = None) -> str:
    """Текст роли строки — как `role_value`, но всегда строка без крайних пробелов."""
    return text(role_value(row, name, aliases))


def role_value(row: dict[str, Any], name: str, aliases: dict[str, str] | None = None) -> Any:
    """Значение роли из канонической строки с учётом имён шаблона (`NВЛСР` ← `NЛСР`)."""
    canonical = row.get("_canonical") or {}
    for key in (name, *[alias for alias, target in (aliases or {}).items() if target == name]):
        if key in canonical:
            value = canonical[key]
            return "" if value is None else value
    return ""


def sort_key(row: dict[str, Any]) -> tuple:
    """Порядок строк эталона: файл → таблица → строка."""
    return (str(row.get("ИмяФайла") or ""), int(row.get("Таблица") or 0), int(row.get("Строка") or 0))
