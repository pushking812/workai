"""Очистка текста ячейки DOCX, общая для разбора штампа и шифра.

Вынесено из `core.parsers.stamp_parser` (этап 6 ТЗ `docs/REFACTORING_TZ.md`):
шифр документа и даты разбираются по тому же тексту ячейки, что и штамп,
поэтому правило очистки живёт отдельным модулем без встречных импортов.
"""

from __future__ import annotations

import re
from typing import Any

SPACES_RE = re.compile(r"\s+")


def clean_text(value: Any) -> str:
    """Склеивает содержимое ячейки в строку без служебных меток картинок."""
    if value is None:
        return ""
    if isinstance(value, (list, tuple)):
        parts = [clean_text(item) for item in value]
        text = " ".join(part for part in parts if part)
    else:
        text = str(value)
    text = text.replace("\u00a0", " ")
    text = SPACES_RE.sub(" ", text)
    return text.strip()
