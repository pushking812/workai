"""Чтение строк документа из БД для таблиц, сверяемых с выводом Power Query.

Эталон — листы-выгрузки шаблонов (`PQ/ВОР/шаблон ВОР.xlsx` → `ФайлBinary` и т.д.).
Здесь собираются только те поля, которые Python знает из БД: идентификация строки
и канонические роли документа. Вычисляемые поля PQ (Раздел, Проверка, КлючСО,
ЛистыРД, NППРДСО…) добавляются в модулях типов по мере переноса шагов `.pq`.

Нумерация `Строка`/`ИдСтроки` повторяет `fnReadCsv` шаблонов: пустые строки
удаляются до нумерации (`БезПустых`), поэтому в CSV-эталоне они не занимают номер.
"""

from __future__ import annotations

import datetime as dt
import os
import re
from typing import Any

from core import database, documents_store, kits

IDENTITY = ("ИдСтроки", "ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "ИмяФайла", "Таблица", "Строка")

_TABLE_NO = re.compile(r"_table_(\d+)\.csv$", re.IGNORECASE)


def excel_serial(value: Any) -> int | None:
    """Дата → номер серийной даты Excel (как в PQ: 2026-05-20 → 46162)."""
    try:
        return (dt.date.fromisoformat(str(value)[:10]) - dt.date(1899, 12, 30)).days
    except ValueError:
        return None


def _csv_for_table(csv_path: str | None, table_no: int) -> str:
    """Имя CSV (без папки) для таблицы документа: `<hash>_table_<N>.csv`."""
    for path in str(csv_path or "").split(";"):
        path = path.strip()
        match = _TABLE_NO.search(path)
        if path and match and int(match.group(1)) == int(table_no):
            return os.path.basename(path)
    return ""


def document_rows(connection: Any, file_id: int) -> list[dict[str, Any]]:
    """Строки документа: идентификация + канонические роли.

    Пустые строки отбрасываются до нумерации, как `БезПустых` в `fnReadCsv`:
    `Строка` и `ИдСтроки` считаются по непустым строкам таблицы, поэтому номер
    совпадает с номером строки таблицы в книге запросов.
    """
    document = database.get_file_by_id(connection, int(file_id))
    if document is None:
        return []
    info = kits.kit_info(document)
    code = info.get("kit_code") or ""
    revision = info.get("kit_revision")
    revision_date = excel_serial(info.get("kit_date") or document.get("revision_date"))
    csv_path = document.get("csv_path")
    rows: list[dict[str, Any]] = []
    for table in documents_store.load_tables(connection, int(file_id)):
        csv_name = _csv_for_table(csv_path, table["table_no"])
        headers = list(table.get("canonical_headers") or [])
        position = 0
        for row in documents_store.load_rows(connection, table["id"]):
            cells = ["" if cell is None else str(cell) for cell in row.get("cells") or []]
            if not any(cell.strip() for cell in cells):
                continue  # PQ удаляет пустые строки до нумерации
            position += 1
            rows.append({
                "ИдСтроки": f"{csv_name}|{position}" if csv_name else "",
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
