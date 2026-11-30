"""Заголовки ВОР: «ФормулаРасчета», «NЛСР» и «Примечание» как роль СО."""

from __future__ import annotations

from core import header_dictionary as hd


def test_v4_names_present_and_primechanie_is_so_role():
    full = "Формула расчета, расчет объемов работ и расхода материалов"
    assert hd.canonical_for(full) == "ФормулаРасчета"
    assert hd.canonical_for("№ в ЛСР") == "NЛСР"
    # «примечание» убрано из связи с чертежами, с версии 8 это роль СО «Примечание».
    assert hd.canonical_for("Примечание") == "Примечание"
    assert hd.canonical_for("Примечания") is None


def test_moved_synonym_survives_seed_merge():
    """Синоним, назначенный вручную, слияние с базовым набором не перебивает."""
    hd.set_alias("Примечание", "примечание")
    hd.load()
    assert hd.canonical_for("Примечание") == "Примечание"
