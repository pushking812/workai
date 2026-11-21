"""Единый набор статусов файла (Этап 3.3, переработка этап 2).

В БД (`files.status`) хранятся только `FileStatus`. Статусы `FOUND`, `EXISTS`
и `VARIANTS` вычисляются в момент отрисовки таблицы и в БД не пишутся.
"""

from __future__ import annotations

from enum import Enum


class FileStatus(str, Enum):
    """Статусы в БД: `SAVED` — «Сохранён», `PROCESSED` — «Обработан» (ТЗ п. 3.1).

    Качество маппинга шапки статусом не является: несопоставленные заголовки
    пишутся в `files.error_message` и `meta_json.mapping_unresolved`.
    """

    SAVED = "SAVED"
    PROCESSED = "PROCESSED"
    PROCESSING = "PROCESSING"
    ERROR = "ERROR"
    HIDDEN = "HIDDEN"


class UiStatus(str, Enum):
    """Статусы только для интерфейса."""

    FOUND = "FOUND"
    EXISTS = "EXISTS"
    VARIANTS = "VARIANTS"


DB_STATUSES = tuple(status.value for status in FileStatus)


def is_db_status(value: str) -> bool:
    return value in DB_STATUSES
