"""Заголовки кабельного журнала: марка, жильность, длина, участок трассы."""

from __future__ import annotations

from core import header_dictionary as hd
from core.transformer.fuzzy_matcher import find_exact_match

MARKA = "КабельПровод|ПоПроекту|Марка"
JILY = "КабельПровод|ПоПроекту|КолЧислоИСечЖил"
DLINA = "КабельПровод|ПоПроекту|ДлинаМ"


def test_kzh_headers_from_parser_match_exactly():
    expected = {
        "ОбозначениеКабеляПро": "ОбозначениеКабеляПро",
        "Трасса|Начало": "Трасса|Начало",
        "Трасса|Конец": "Трасса|Конец",
        MARKA: MARKA,
        JILY: JILY,
        DLINA: DLINA,
        "УчастокТрассыКаб": "УчастокТрассыКаб",
    }
    for header, canonical in expected.items():
        found = find_exact_match(header)
        assert found is not None, header
        assert found["suggested_canonical"] == canonical


def test_short_variants_map_to_same_canonical():
    assert hd.canonical_for("ПоПроекту|Марка") == MARKA
    assert hd.canonical_for("ПоПроекту|КолЧислоИСечЖил") == JILY
    assert hd.canonical_for("ПоПроекту|ДлинаМ") == DLINA


def test_xlsx_and_extra_column_names():
    assert hd.canonical_for("Участок трассы кабеля") == "УчастокТрассыКаб"
    assert hd.canonical_for("Кабель, провод|По проекту|Длина, м") == DLINA
    assert hd.canonical_for("Обозначение кабеля, провода") == "ОбозначениеКабеляПро"


def test_user_alias_survives_seed_merge():
    hd.add_canonical("МойСтолбец")
    hd.set_alias("МойСтолбец", "моя колонка")
    hd.load()
    assert hd.canonical_for("Участок трассы кабеля") == "УчастокТрассыКаб"
    assert hd.canonical_for("Моя колонка") == "МойСтолбец"
