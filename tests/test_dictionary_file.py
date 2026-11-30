"""Файловый словарь заголовков: `dictionary.json` вместо таблиц БД.

Правила этапа: ручные правки словаря не должны теряться при пересборке
`data/app.db`, должны ехать вместе с клоном (файл в git) и подхватываться
без перезапуска окна.
"""

from __future__ import annotations

import json
import os

from core import database, header_dictionary as hd


def test_first_load_creates_file_from_seed():
    path = hd.dictionary_path()
    assert not os.path.exists(path), "словарь должен создаваться при первой загрузке"
    data = hd.load()
    assert os.path.isfile(path)
    assert data["canonical"], "базовый набор из кода попадает в файл"
    raw = json.loads(open(path, encoding="utf-8").read())
    assert raw["version"] == hd.FILE_VERSION
    assert "canonical" in raw and "ignored" in raw and "removed" in raw


def test_edit_is_written_to_file_and_visible_after_cache_reset():
    hd.add_canonical("МояРоль")
    hd.set_alias("МояРоль", "Мой заголовок")
    raw = json.loads(open(hd.dictionary_path(), encoding="utf-8").read())
    assert raw["canonical"]["МояРоль"]["user_created"] is True
    assert raw["canonical"]["МояРоль"]["synonyms"][hd.database.synonym_key("Мой заголовок")] == \
        "Мой заголовок"
    hd.reset_cache()
    assert hd.canonical_for("мой заголовок") == "МояРоль"
    assert hd.user_roles() == ["МояРоль"]


def test_ignored_header_round_trip():
    hd.ignore_header("Мусор")
    assert hd.ignored_keys() == {hd.database.synonym_key("Мусор")}
    assert [item["raw"] for item in hd.list_dictionary()["ignored"]] == ["Мусор"]
    hd.unignore_header(hd.database.synonym_key("Мусор"))
    assert hd.ignored_keys() == set()


def test_renamed_base_name_is_not_resurrected_by_seed():
    """Переименование базового имени: старое написание остаётся синонимом нового."""
    hd.rename_canonical("Примечание", "Примечание2")
    hd.load()  # слияние с базовым набором кода
    assert hd.canonical_for("Примечание") == "Примечание2"
    names = {item["name"] for item in hd.list_dictionary()["canonical"]}
    assert "Примечание" not in names


def test_path_override_by_env(tmp_path, monkeypatch):
    target = tmp_path / "custom" / "dictionary.json"
    monkeypatch.setenv(hd.PATH_ENV, str(target))
    hd.reset_cache()
    hd.load()
    assert target.is_file()
    assert hd.dictionary_path() == str(target)


def test_dictionary_does_not_depend_on_db(tmp_path):
    db_path = tmp_path / "app.db"
    connection = database.init_db(str(db_path))
    connection.close()
    hd.add_canonical("МояРоль")
    os.remove(db_path)

    assert not os.path.exists(db_path)
    assert hd.canonical_for("МояРоль") == "МояРоль"
    names = {item["name"] for item in hd.list_dictionary()["canonical"]}
    assert "МояРоль" in names
