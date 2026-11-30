"""Справочник заголовков в `dictionary.json` (Этап 2, коммит 2)."""

from __future__ import annotations

from core import database as db
from core import header_dictionary as hd


def test_file_is_created_from_seed_on_first_load():
    data = hd.load()
    assert data["canonical"], "базовый набор должен попасть в файл"
    assert sum(len(entry["synonyms"]) for entry in data["canonical"].values()) > 0
    # Повторная загрузка ничего не добавляет: слияние идемпотентно.
    before = hd.load()
    after = hd.load()
    assert {name: entry["synonyms"] for name, entry in before["canonical"].items()} == \
           {name: entry["synonyms"] for name, entry in after["canonical"].items()}


def test_keys_are_casefolded_normalized():
    keys = {key for entry in hd.load()["canonical"].values() for key in entry["synonyms"]}
    assert "едизм" in keys
    assert "nпп" in keys
    assert all(key == key.casefold() and " " not in key for key in keys)


def test_lookup_by_raw_or_normalized():
    assert hd.canonical_for("Ед. изм.") == "ЕдИзм"
    assert hd.canonical_for("ЕдИзм") == "ЕдИзм"
    assert hd.canonical_for("№ п/п") == "NПП"
    assert hd.canonical_for("№п/п") == "NПП"
    assert hd.canonical_for("Количество") == "КолВо"
    assert hd.canonical_for("Вид работ") == "НаименованиеРабот"
    assert hd.canonical_for("Ссылка на чертежи, спецификации") == "СсылкаНаЧерСпе"
    assert hd.canonical_for("Что-то странное") is None
    assert hd.canonical_for("") is None


def test_manual_alias_is_not_overwritten_by_seed():
    hd.add_canonical("Марка")
    hd.set_alias("Марка", "Марка кабеля")
    assert hd.canonical_for("марка кабеля") == "Марка"
    hd.load()  # слияние с базовым набором
    assert hd.canonical_for("марка кабеля") == "Марка"


def test_deleted_seed_synonym_not_restored():
    hd.remove_alias(db.synonym_key("№"))
    assert hd.canonical_for("№") is None
    assert hd.canonical_for("Ед. изм.") == "ЕдИзм"


def test_seed_synonyms_do_not_collide():
    seen: dict[str, str] = {}
    for canonical, synonyms in db.SEED_SYNONYMS.items():
        for synonym in (canonical, *synonyms):
            key = db.synonym_key(synonym)
            assert seen.setdefault(key, canonical) == canonical, (key, canonical)
