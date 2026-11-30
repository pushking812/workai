"""Точное сопоставление заголовков со справочником (`dictionary.json`)."""

from __future__ import annotations

from core import header_dictionary
from core.transformer.fuzzy_matcher import find_exact_match


def test_exact_match_by_synonym():
    result = find_exact_match("Ед. изм.")
    assert result["suggested_canonical"] == "ЕдИзм"
    assert result["score"] == 100.0
    assert result["is_exact_match"] is True
    assert result["requires_manual_review"] is False
    assert result["source_header"] == "Ед. изм."


def test_exact_match_accepts_normalized_and_spelling_variants():
    assert find_exact_match("ЕдИзм")["suggested_canonical"] == "ЕдИзм"
    assert find_exact_match("№п/п")["suggested_canonical"] == "NПП"
    assert find_exact_match("Количество")["suggested_canonical"] == "КолВо"


def test_exact_match_unknown_or_empty_returns_none():
    assert find_exact_match("Совсем другой заголовок") is None
    assert find_exact_match("") is None


def test_exact_match_sees_manual_synonym():
    header_dictionary.set_alias("КолВо", "Кол-во по проекту")
    assert find_exact_match("Кол-во по проекту")["suggested_canonical"] == "КолВо"
