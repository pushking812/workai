"""Даты и номер изменения из имени файла.

Вынесено из `core.parsers.stamp_parser` (этап 6 ТЗ `docs/REFACTORING_TZ.md`):
эти функции не читают DOCX — на входе только имя файла, поэтому их можно
проверять и использовать отдельно от разбора штампа.
"""

from __future__ import annotations

import os
import re
import time
from typing import Any

FILENAME_DATE_RE = re.compile(
    r"(?:^|[^0-9])([0-9]{1,2})[.\-_]([0-9]{1,2})[.\-_]([0-9]{2,4})(?:[^0-9]|$)"
)


def parse_date_from_filename(filename: str) -> str | None:
    """Дата выпуска из имени файла для неофициальных документов."""
    base = os.path.basename(filename)
    for match in FILENAME_DATE_RE.finditer(base):
        day, month, year = match.groups()
        if not (1 <= int(month) <= 12 and 1 <= int(day) <= 31):
            continue
        if len(year) == 2:
            year = "20" + year
        return year + "-" + month.zfill(2) + "-" + day.zfill(2)
    return None


def fallback_revision_date(file_path: str) -> tuple[str | None, str]:
    """Дата, если в штампе её нет: сначала из имени файла, затем дата
    последнего изменения файла. Возвращает (ISO-дата, источник), источник —
    `filename`, `modified` или пустая строка."""
    from_name = parse_date_from_filename(file_path)
    if from_name:
        return from_name, "filename"
    try:
        return time.strftime("%Y-%m-%d", time.localtime(os.path.getmtime(file_path))), "modified"
    except OSError:
        return None, ""


_NAME_YMD_RE = re.compile(r"(?<![0-9])(20[0-9]{2})[.\-_]([0-9]{1,2})[.\-_]([0-9]{1,2})(?![0-9])")
_NAME_DMY_RE = re.compile(r"(?<![0-9])([0-9]{1,2})[.\-_]([0-9]{1,2})[.\-_]([0-9]{4}|[0-9]{2})(?![0-9])")
_NAME_YM_RE = re.compile(r"(?<![0-9])(20[0-9]{2})[.\-_]([0-9]{1,2})(?![0-9])")
_NAME_REVISION_RE = re.compile(r"изм\.?\s*([0-9]{1,2})(?![0-9])(?![.\-][0-9])", re.IGNORECASE)


def find_dates_in_filename(filename: str) -> list[str]:
    """Все даты из имени файла: `YYYY-MM-DD` или `YYYY-MM` (если дня нет).

    Понимает `2025.08.15`, `2026-09-17`, `17.06.26`, `1.02.2023` и
    `2026.04`. Список отсортирован по возрастанию.
    """
    text = os.path.basename(filename)
    found: list[str] = []

    def blank(match: Any) -> str:
        return " " * len(match.group(0))

    def valid(day: int, month: int) -> bool:
        return 1 <= month <= 12 and 1 <= day <= 31

    for match in _NAME_YMD_RE.finditer(text):
        year, month, day = match.groups()
        if valid(int(day), int(month)):
            found.append(year + "-" + month.zfill(2) + "-" + day.zfill(2))
    text = _NAME_YMD_RE.sub(blank, text)
    for match in _NAME_DMY_RE.finditer(text):
        day, month, year = match.groups()
        if valid(int(day), int(month)):
            if len(year) == 2:
                year = "20" + year
            found.append(year + "-" + month.zfill(2) + "-" + day.zfill(2))
    text = _NAME_DMY_RE.sub(blank, text)
    for match in _NAME_YM_RE.finditer(text):
        year, month = match.groups()
        if 1 <= int(month) <= 12:
            found.append(year + "-" + month.zfill(2))
    return sorted(set(found))


def newest_filename_date(filename: str) -> str | None:
    """Самая поздняя дата из имени файла в виде `YYYY-MM-DD`.

    Дата без дня (`2026.04`) считается первым числом месяца.
    """
    dates = [d if len(d) == 10 else d + "-01" for d in find_dates_in_filename(filename)]
    return max(dates) if dates else None


def find_revision_in_filename(filename: str) -> str:
    """Номер изменения из имени файла (`Изм.2` -> `2`), `""` если не указан."""
    matches = _NAME_REVISION_RE.findall(os.path.basename(filename))
    if not matches:
        return ""
    return matches[-1].lstrip("0") or "0"


def compare_with_filename(filename: str, revision: str, revision_date: str | None) -> list[dict[str, str]]:
    """Расхождения между штампом и именем файла для решения пользователя.

    Парсер ничего не исправляет: каждое расхождение попадает в результат
    как запись `field`, `stamp`, `filename`, `message`.
    """
    issues: list[dict[str, str]] = []
    name_dates = find_dates_in_filename(filename)
    if name_dates and revision_date:
        latest = name_dates[-1]
        if not revision_date.startswith(latest):
            issues.append(
                {
                    "field": "revision_date",
                    "stamp": revision_date,
                    "filename": latest,
                    "message": "дата в штампе " + revision_date + " не совпадает с датой в имени файла " + latest,
                }
            )
    name_revision = find_revision_in_filename(filename)
    if name_revision and revision and name_revision != (revision.lstrip("0") or "0"):
        issues.append(
            {
                "field": "revision",
                "stamp": revision,
                "filename": name_revision,
                "message": "изменение в штампе " + revision + " не совпадает с изменением в имени файла " + name_revision,
            }
        )
    return issues
