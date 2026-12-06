"""Правки из окна: справочник заголовков, роли столбцов, справочник помещений.

Этап 5 `docs/REFACTORING_TZ.md`: сценарии окна, которые меняют данные. До сих
пор они проверялись только через `core` (справочник и словарь), а сам путь
«окно -> controller -> файл/БД» и тексты ошибок для пользователя — нет.
Временные `app.db`, `reference.db` и `dictionary.json` создаёт фикстура:
рабочие файлы проекта тесты не трогают.
"""

from __future__ import annotations

import os

import openpyxl
import pytest

from api import controller as controller_module
from api.controller import Controller
from core import database, reference_store


@pytest.fixture
def ctl(tmp_path, monkeypatch):
    """Окно на временной БД: app.db и пустой справочник помещений рядом с ней."""
    monkeypatch.setattr(reference_store, "SEED_PATH", tmp_path / "нет.xlsx")
    monkeypatch.setattr(reference_store, "USAGES", [])
    db = str(tmp_path / "t.db")
    database.init_db(db).close()
    database.init_ref(db, seed=False).close()
    return Controller(db_path=db)


def _by_code(ctl, kind):
    return {item["code"]: item for item in ctl.get_reference()[kind]}


def _synonyms(ctl, name):
    item = next(c for c in ctl.get_dictionary()["canonical"] if c["name"] == name)
    return item["synonyms"]


# --- справочник помещений -----------------------------------------------------


def test_reference_editing_adds_updates_and_deletes(ctl):
    assert ctl.get_reference() == {"status": "ok", "buildings": [], "floors": [], "rooms": []}

    added = ctl.edit_reference(
        "add_building", {"code": "СЕН", "name": "Сенная", "full": "Сенная пл."})
    assert added["status"] == "ok"
    building = _by_code(ctl, "buildings")["СЕН"]
    assert building["name"] == "Сенная" and building["full"] == "Сенная пл."

    ctl.edit_reference("add_floor", {"building_id": building["id"], "code": "ПС3",
                                     "name": "3 подземный", "ground": "подземный"})
    floor = _by_code(ctl, "floors")["ПС3"]
    assert floor["building_id"] == building["id"] and floor["ground"] == "подземный"

    ctl.edit_reference("add_room", {"floor_id": floor["id"], "code": "1", "name": "Релейная"})
    room = _by_code(ctl, "rooms")["1"]
    assert room["floor_id"] == floor["id"] and room["effective_ground"] == "подземный"

    ctl.edit_reference("update_room", {"id": room["id"], "code": "1", "name": "Камера",
                                       "ground": "подземный"})
    assert _by_code(ctl, "rooms")["1"]["name"] == "Камера"

    ctl.edit_reference("update_floor", {"id": floor["id"], "code": "ПС4",
                                        "name": "4 подземный", "ground": "подземный"})
    assert "ПС4" in _by_code(ctl, "floors")

    # name = None: краткое название в окне не правят, оно остаётся прежним.
    ctl.edit_reference("update_building", {"id": building["id"], "code": "СЕН",
                                           "full": "Сенная площадь"})
    changed = _by_code(ctl, "buildings")["СЕН"]
    assert changed["full"] == "Сенная площадь" and changed["name"] == "Сенная"

    ctl.edit_reference("delete_room", {"id": room["id"]})
    assert _by_code(ctl, "rooms") == {}
    ctl.edit_reference("delete_floor", {"id": floor["id"]})
    assert _by_code(ctl, "floors") == {}
    ctl.edit_reference("delete_building", {"id": building["id"]})
    assert _by_code(ctl, "buildings") == {}


def test_reference_editing_returns_user_errors(ctl):
    """Ошибки ввода окно показывает текстом, данные при этом не меняются."""
    assert ctl.edit_reference("нет_такой", {})["status"] == "error"

    ctl.edit_reference("add_building", {"code": "СЕН"})
    duplicate = ctl.edit_reference("add_building", {"code": "сен"})
    assert duplicate["status"] == "error" and "уже есть" in duplicate["message"]

    empty = ctl.edit_reference("add_building", {"code": "  "})
    assert empty["status"] == "error" and empty["message"] == "Введите код."

    building = _by_code(ctl, "buildings")["СЕН"]
    bad_ground = ctl.edit_reference("add_floor", {"building_id": building["id"],
                                                  "code": "Э1", "ground": "первый"})
    assert bad_ground["status"] == "error" and "наземный" in bad_ground["message"]

    missing = ctl.edit_reference("delete_room", {"id": 999})
    assert missing["status"] == "error" and "не найден" in missing["message"]
    assert _by_code(ctl, "floors") == {}


def test_reference_export_and_import_through_dialogs(ctl, tmp_path, monkeypatch):
    ctl.edit_reference("add_building", {"code": "ФСТ", "name": "Фрунзенская"})
    building = _by_code(ctl, "buildings")["ФСТ"]
    ctl.edit_reference("add_floor", {"building_id": building["id"], "code": "ПС2",
                                     "name": "2 подземный", "ground": "подземный"})
    floor = _by_code(ctl, "floors")["ПС2"]
    ctl.edit_reference("add_room", {"floor_id": floor["id"], "code": "5", "name": "Камера"})

    # Расширение дописывается, путь возвращается окну.
    exported = ctl.export_reference(str(tmp_path / "Справочник"))
    assert exported["status"] == "ok"
    assert exported["path"] == str(tmp_path / "Справочник.xlsx")
    assert (exported["buildings"], exported["floors"], exported["rooms"]) == (1, 1, 1)
    assert os.path.isfile(exported["path"])
    assert ctl.export_reference("") == {"status": "cancelled"}

    # Загрузка в другой справочник добавляет записи и отдаёт новый список.
    monkeypatch.setenv("WORKAI_REFERENCE_DB", str(tmp_path / "other" / "reference.db"))
    other = Controller(db_path=str(tmp_path / "t.db"))
    imported = other.import_reference(exported["path"])
    assert imported["status"] == "ok"
    assert imported["added"] == {"buildings": 1, "floors": 1, "rooms": 1}
    assert [b["code"] for b in imported["reference"]["buildings"]] == ["ФСТ"]
    assert other.import_reference("") == {"status": "cancelled"}


def test_reference_export_and_import_errors(ctl, tmp_path):
    folder = tmp_path / "Справочник.xlsx"
    folder.mkdir()
    failed = ctl.export_reference(str(folder))
    assert failed["status"] == "error"
    assert failed["message"].startswith("Не удалось записать файл")

    empty = tmp_path / "пусто.xlsx"
    book = openpyxl.Workbook()
    book.active.title = "Прочее"
    book.save(empty)
    book.close()
    no_sheets = ctl.import_reference(str(empty))
    assert no_sheets["status"] == "error" and "нет листов" in no_sheets["message"]

    broken = tmp_path / "битый.xlsx"
    broken.write_bytes(b"not an xlsx")
    bad = ctl.import_reference(str(broken))
    assert bad["status"] == "error"
    assert bad["message"].startswith("Не удалось прочитать файл")


# --- роли столбцов ------------------------------------------------------------


def test_header_roles_and_column_rule_errors(ctl):
    types = ctl.get_header_roles()["types"]
    by_type = {item["doc_type"]: item for item in types}
    assert set(by_type) == {"ВОР", "СО", "КЖ"}
    assert by_type["КЖ"]["book_supported"] is True
    assert by_type["ВОР"]["book_supported"] is False
    assert by_type["КЖ"]["book"] and by_type["КЖ"]["unresolved"] == []

    bad_action = ctl.edit_column_rule("КЖ", "УчастокТрассыКаб", "skip")
    assert bad_action["status"] == "error"
    assert "неизвестное действие" in bad_action["message"]

    unknown_type = ctl.edit_column_rule("СВОР", "Роль", "db")
    assert unknown_type["status"] == "error"
    assert "модель отчёта" in unknown_type["message"]


# --- справочник заголовков ----------------------------------------------------


def test_edit_dictionary_adds_renames_and_removes(ctl):
    assert ctl.edit_dictionary("add_canonical", {"name": "РольПроверки"})["status"] == "ok"

    ctl.edit_dictionary("ignore", {"text": "Мусор"})
    ignored = ctl.get_dictionary()["ignored"]
    assert [item["raw"] for item in ignored] == ["Мусор"]
    ctl.edit_dictionary("rename_ignored", {"key": ignored[0]["key"], "text": "Мусор 2"})
    assert [item["raw"] for item in ctl.get_dictionary()["ignored"]] == ["Мусор 2"]
    ctl.edit_dictionary("unignore", {"key": database.synonym_key("Мусор 2")})
    assert ctl.get_dictionary()["ignored"] == []

    ctl.edit_dictionary("add_alias", {"canonical": "РольПроверки", "text": "Синоним"})
    assert database.synonym_key("Синоним") in _synonyms(ctl, "РольПроверки")
    ctl.edit_dictionary("rename_alias", {"key": database.synonym_key("Синоним"),
                                         "canonical": "РольПроверки", "text": "Синоним 2"})
    assert _synonyms(ctl, "РольПроверки") == [database.synonym_key("Синоним 2")]
    ctl.edit_dictionary("remove_alias", {"key": database.synonym_key("Синоним 2")})
    assert _synonyms(ctl, "РольПроверки") == []

    result = ctl.edit_dictionary("delete_canonical", {"name": "РольПроверки"})
    assert "РольПроверки" not in {item["name"] for item in result["canonical"]}


def test_edit_dictionary_returns_user_errors(ctl):
    assert ctl.edit_dictionary("add_canonical", {"name": "КолВо"})["status"] == "error"
    assert ctl.edit_dictionary("add_alias", {"canonical": "НетТакого",
                                             "text": "X"})["status"] == "error"
    assert ctl.edit_dictionary("add_alias", {"canonical": "КолВо",
                                             "text": " "})["status"] == "error"
    assert ctl.edit_dictionary("rename_canonical", {"old": "НетТакого",
                                                    "new": "Другое"})["status"] == "error"
    assert ctl.edit_dictionary("нет_такой", {})["status"] == "error"

    ctl.edit_dictionary("add_canonical", {"name": "ОднаРоль"})
    last = ctl.edit_dictionary("remove_alias", {"key": database.synonym_key("ОднаРоль")})
    assert last["status"] == "error" and "последний синоним" in last["message"]
    clash = ctl.edit_dictionary("rename_canonical", {"old": "ОднаРоль", "new": "КолВо"})
    assert clash["status"] == "error"


def test_apply_header_decisions_reports_errors(ctl):
    result = ctl.apply_header_decisions([
        {"header": "Столбец", "action": "assign", "role": "НетТакогоИмени"},
        {"header": "Столбец", "action": "skip"},
        {"header": "Другой", "action": "что-то"},
    ])
    assert result["status"] == "error"
    assert result["applied"] == 0
    assert result["errors"] == ["Столбец: Нет канонического имени «НетТакогоИмени»"]

    ok = ctl.apply_header_decisions([{"header": "Мусор", "action": "ignore"}])
    assert ok == {"status": "ok", "applied": 1, "errors": [], "message": ""}


# --- прочие действия окна -----------------------------------------------------


def test_clear_database_is_refused_while_work_runs(ctl, monkeypatch):
    monkeypatch.setattr(ctl.tasks, "is_running", lambda: True)
    assert ctl.clear_database() == {"status": "busy",
                                    "message": "Дождитесь окончания поиска и обработки"}


def test_stop_tasks_asks_the_queue_to_stop(ctl, monkeypatch):
    calls = []
    monkeypatch.setattr(ctl.tasks, "stop", lambda: calls.append("stop"))
    assert ctl.stop_tasks() == {"status": "stopping"}
    assert calls == ["stop"]


def test_open_document_checks_kind_and_presence(ctl, tmp_path):
    opened = []
    assert ctl.open_document(str(tmp_path / "a.txt"), opener=opened.append)["status"] == "error"
    assert ctl.open_document(str(tmp_path / "нет.docx"), opener=opened.append)["status"] == "error"
    document = tmp_path / "a.docx"
    document.write_bytes(b"x")
    result = ctl.open_document(str(document), opener=opened.append)
    assert result == {"status": "ok", "opened": str(document)}
    assert opened == [os.path.abspath(document)]


def test_list_subfolders_sorted_skips_hidden(tmp_path):
    for name in ("ЭС1", "апт", ".git"):
        (tmp_path / name).mkdir()
    (tmp_path / "файл.docx").write_bytes(b"x")
    assert controller_module.list_subfolders(str(tmp_path)) == {
        "status": "ok", "folders": ["апт", "ЭС1"]}
    missing = controller_module.list_subfolders(str(tmp_path / "нет"))
    assert missing == {"status": "error", "message": "Корневая папка не найдена", "folders": []}
    assert controller_module.list_subfolders("")["folders"] == []
