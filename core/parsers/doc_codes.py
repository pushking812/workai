"""Шифр документа: нормализация, проверка и разбор.

`ЕСТ-ПМ-80825-Р-1-ИСВН.ВОР` -> проект `ЕСТ-ПМ-80825-Р`, раздел `ИСВН`,
тип `ВОР`. Шифр приходит из ячейки штампа (`core.parsers.stamp_parser`),
поэтому функции вынесены отдельно от чтения таблицы штампа: правило разбора
используют и другие подсистемы (например, этап строительства в `core.etap`).
"""

from __future__ import annotations

import re

from core.parsers.text import clean_text

# Шифр: группы из заглавных букв/цифр через дефис, тип — после точки.
DOC_CODE_RE = re.compile(r"^[А-ЯЁA-Z][А-ЯЁA-Z0-9]*(?:-[А-ЯЁA-Z0-9]+)*\.[А-ЯЁA-Z][А-ЯЁA-Z0-9]*$")
DOC_TYPE_RE = re.compile(r"\.[А-ЯЁA-Z][А-ЯЁA-Z0-9]*$")
# Шифр без типа документа после точки: `ЕСТ-ПМ-80825-Р-1-АСДУ`.
DOC_CODE_BARE_RE = re.compile(r"^[А-ЯЁA-Z][А-ЯЁA-Z0-9]*(?:-[А-ЯЁA-Z0-9]+){3,}$")
HYPHEN_SPACES_RE = re.compile(r"\s*-\s*")


def normalize_doc_code(text: str) -> str:
    """Шифр в верхнем регистре, без пробелов вокруг дефисов и перед точкой.

    В части штампов набрано `Р-1- АСТУЭ.КЖ`: пробел после дефиса.
    """
    cleaned = HYPHEN_SPACES_RE.sub("-", clean_text(text).upper())
    return re.sub(r"\s+\.", ".", cleaned)


DEFAULT_DOC_TYPE = "XN"  # тип для шифров, где тип документа не указан


def is_bare_doc_code(text: str) -> bool:
    """Шифр без типа документа (`…-АСДУ`): не меньше четырёх групп через дефис."""
    cleaned = normalize_doc_code(text)
    return bool(DOC_CODE_BARE_RE.match(cleaned)) and bool(re.findall(r"[0-9]", cleaned))


def is_doc_code(text: str) -> bool:
    """Похоже ли значение на шифр документа (дефисы, цифры, без пробелов)."""
    cleaned = normalize_doc_code(text)
    if not cleaned or not DOC_CODE_RE.match(cleaned):
        return False
    if "-" not in cleaned:
        return False
    if not re.findall(r"[0-9]", cleaned):
        return False
    return len(cleaned) >= 6


def looks_like_doc_code(text: str) -> bool:
    """Похоже ли значение на шифр документа: дефисы, цифры и тип.

    Мягче `is_doc_code` (не требует длины), но тоже требует структуру
    `XXX-NNN-...` с типом документа после точки.
    """
    cleaned = normalize_doc_code(text)
    if not cleaned or not DOC_CODE_RE.match(cleaned):
        return False
    if "-" not in cleaned:
        return False
    return bool(re.findall(r"[0-9]", cleaned))


def parse_doc_code(doc_code: str) -> dict[str, str]:
    """Разбирает шифр документа на проект, раздел и тип.

    `ЕСТ-ПМ-80825-Р-1-ИСВН.ВОР` -> проект `ЕСТ-ПМ-80825-Р`, раздел `ИСВН`,
    тип `ВОР`. Граница проекта — последняя группа после дефиса, состоящая
    только из цифр (номер проекта).
    """
    code = clean_text(doc_code).upper()
    if not code:
        return {"doc_code": "", "project_code": "", "section_code": "", "doc_type": ""}

    type_match = DOC_TYPE_RE.search(code)
    if type_match:
        doc_type = type_match.group(0)[1:]
        base = code[: type_match.start()]
    else:
        doc_type = ""
        base = code

    parts = [part for part in base.split("-") if part]
    # Граница проекта — последний `-N`, где N — номер комплекта (только
    # цифры). Всё до него — проект, всё после — раздел.
    split_at = -1
    for index in range(1, len(parts) - 1):
        if parts[index].isdigit():
            split_at = index
    if split_at < 0:
        project_code = "-".join(parts)
        section_code = ""
    else:
        project_code = "-".join(parts[:split_at])
        section_code = "-".join(parts[split_at + 1 :])

    return {
        "doc_code": code,
        "project_code": project_code,
        "section_code": section_code,
        "doc_type": doc_type,
    }
