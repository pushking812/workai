"""Нечёткое сопоставление заголовков: справочник `dictionary.json` + rapidfuzz."""

from __future__ import annotations

from core import header_dictionary
from core.transformer.fuzzy_matcher import find_best_match


def _drop(key: str) -> None:
    """Убирает ключ из справочника так, чтобы слияние с базой его не вернуло."""
    header_dictionary.remove_alias(key)


def _empty_dictionary() -> None:
    """Словарь без единого ключа: все базовые написания помечены удалёнными."""
    data = header_dictionary.load()
    data["removed"] = sorted({key for entry in data["canonical"].values()
                              for key in entry["synonyms"]})
    data["canonical"] = {}
    header_dictionary.save(data)


def test_best_match_prefers_exact():
    result = find_best_match("Ед. изм.")
    assert result["suggested_canonical"] == "ЕдИзм"
    assert result["score"] == 100.0
    assert result["is_exact_match"] is True
    assert result["requires_manual_review"] is False


def test_fuzzy_finds_work_name_from_tz():
    for header in ("Наименование работы", "Наименование работ"):
        result = find_best_match(header)
        assert result["suggested_canonical"] == "НаименованиеРабот"
        assert result["score"] >= 85
        assert result["requires_manual_review"] is False
    assert find_best_match("Наименование работы")["is_exact_match"] is False


def test_low_score_requires_manual_review():
    result = find_best_match("Совсем другой заголовок")
    assert result["is_exact_match"] is False
    assert result["score"] < 85
    assert result["requires_manual_review"] is True


def test_threshold_is_configurable():
    strict = find_best_match("Наименование работы", threshold=99)
    assert strict["suggested_canonical"] == "НаименованиеРабот"
    assert strict["requires_manual_review"] is True


def test_empty_header_and_empty_dictionary():
    empty = find_best_match("")
    assert empty["suggested_canonical"] is None
    assert empty["requires_manual_review"] is True
    _empty_dictionary()
    none = find_best_match("Количество")
    assert none["suggested_canonical"] is None
    assert none["requires_manual_review"] is True


def test_hyphen_abbreviation_matches_full_word():
    _drop("колво")
    for header in ("Кол-во", "кол.-во", "Колич-во"):
        result = find_best_match(header)
        assert result["suggested_canonical"] == "КолВо", header
        assert result["score"] == 90.0
        assert result["requires_manual_review"] is False
        assert result["method"] == "abbreviation"


def test_hyphen_abbreviation_for_non_seed_word():
    result = find_best_match("Наим-ние")
    assert result["suggested_canonical"] == "НаименованиеРабот"
    assert result["requires_manual_review"] is False


def test_hyphen_abbreviation_ignores_short_or_foreign():
    for header in ("р-н", "в-во", "Кол-вы", "Ж-д путь"):
        result = find_best_match(header)
        assert result.get("method") != "abbreviation", header
        assert result["requires_manual_review"] is True, header


def test_kol_vo_is_exact_synonym():
    for header in ("Кол-во", "Количество"):
        result = find_best_match(header)
        assert result["suggested_canonical"] == "КолВо"
        assert result["is_exact_match"] is True
