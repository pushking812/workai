"""Заголовки КЖ: блок «Проход через»."""

from __future__ import annotations

from core import header_dictionary as hd
from core.transformer.fuzzy_matcher import find_exact_match

NAMES = (
    "ПроходЧерез|Трубу|Обозначение",
    "ПроходЧерез|Трубу|ДиамПоСтаМм",
    "ПроходЧерез|Трубу|ДлинаМ",
    "ПроходЧерез|ПротяжЯщикN",
)


def test_pass_through_headers_match_exactly():
    for name in NAMES:
        found = find_exact_match(name)
        assert found is not None, name
        assert found["suggested_canonical"] == name


def test_user_alias_survives_seed_merge():
    hd.add_canonical("МойСтолбец")
    hd.set_alias("МойСтолбец", "моя колонка")
    hd.load()
    for name in NAMES:
        assert hd.canonical_for(name) == name
    assert hd.canonical_for("Моя колонка") == "МойСтолбец"
