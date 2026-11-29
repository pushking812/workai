"""Окно «Роли столбцов…»: столбцы без канонической роли по типам документов.

Данные берутся из сохранённых таблиц (`document_tables`), роли типа — из
справочника: ВОР — базовый набор, СО — базовый + колонки СО, КЖ — колонки
журнала (`core.kzh`). Назначение делает справочник, отдельного хранилища нет.
"""

from __future__ import annotations

from api.controller import Controller
from core import database, documents_store, header_dictionary, header_roles, kzh


def _add(connection, name, doc_type, headers, canonical, dropped=None):
    file_id = database.add_file(
        connection, "h_" + name, f"/x/{name}", name,
        {"doc_code": f"EST-{name}", "doc_type": doc_type, "revision": "0",
         "revision_date": "2026-05-20", "stamp_status": "OK"},
        status="SAVED",
    )
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": headers,
        "canonical_headers": canonical,
        "dropped": dropped or [],
        "rows": [],
    }])
    return file_id


def _db(tmp_path):
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    _add(connection, "vor.doc", "ВОР",
         ["NПП", "Наименование работ", "Ед. изм.", "Кол-во", "СтранныйЗаголовок"],
         ["NПП", "НаименованиеРабот", "ЕдИзм", "КолВо", ""])
    _add(connection, "kzh.doc", "КЖ",
         ["ОбозначениеКабеляПро", "Трасса|Начало", "Новый|Столбец", "Трасса|УчастокТрассыКаб"],
         ["ОбозначениеКабеляПро", "Трасса|Начало", "", ""])
    connection.close()
    return db


def _types(db):
    connection = database.init_db(db)
    try:
        return header_roles.unresolved_by_type(connection)
    finally:
        connection.close()


def test_unresolved_columns_by_type(tmp_path):
    types = _types(_db(tmp_path))
    assert [group["doc_type"] for group in types] == ["ВОР", "СО", "КЖ"]
    vor, _spec, kzh_group = types
    assert [item["header"] for item in vor["unresolved"]] == ["СтранныйЗаголовок"]
    assert vor["unresolved"][0]["count"] == 1
    assert vor["unresolved"][0]["files"] == [{"id": 1, "filename": "vor.doc"}]
    assert [item["header"] for item in kzh_group["unresolved"]] == [
        "Новый|Столбец", "Трасса|УчастокТрассыКаб",
    ]
    # у каждого столбца есть подсказки справочника (может быть пустой список)
    assert all(isinstance(item["candidates"], list) for item in kzh_group["unresolved"])


def test_roles_follow_document_type(tmp_path):
    vor, spec, kzh_group = _types(_db(tmp_path))
    assert "КолВо" in vor["roles"] and "ФормулаРасчета" in vor["roles"]
    assert "NПП" not in kzh_group["roles"]
    assert {"Трасса|Начало", "ПроходЧерез|КабЛотокМ"} <= set(kzh_group["roles"])
    assert "НаименованиеИТехХар" in spec["roles"] and "НаименованиеИТехХар" not in vor["roles"]


def test_dropped_columns_and_book_are_reported(tmp_path):
    """Отброшенные при разборе столбцы видны в окне; состав книги — из правил."""
    db = _db(tmp_path)
    connection = database.init_db(db)
    try:
        _add(connection, "kzh2.doc", "КЖ", ["ОбозначениеКабеляПро"],
             ["ОбозначениеКабеляПро"],
             dropped=[{"header": "Проложен|Марка", "reason": "заготовка по факту, не используется"},
                      {"header": "КабельПровод", "reason": "пустая колонка-группа"}])
    finally:
        connection.close()
    vor, _spec, kzh_group = _types(db)
    assert [item["header"] for item in kzh_group["dropped"]] == ["КабельПровод", "Проложен|Марка"]
    assert all(item["count"] == 1 for item in kzh_group["dropped"])
    assert kzh_group["book_supported"] is True
    assert kzh_group["book"] == list(kzh.KZH_ORDER)
    assert vor["book_supported"] is False and vor["book"] == []


def test_role_type_sets_cover_document_types():
    """Наборы ролей по типам: по ним «Справочник заголовков…» фильтрует имена."""
    sets = header_roles.role_type_sets()
    assert [group["doc_type"] for group in sets] == ["ВОР", "СО", "КЖ"]
    roles = {group["doc_type"]: group["roles"] for group in sets}
    assert "КолВо" in roles["ВОР"] and "Примечание" not in roles["ВОР"]
    assert {"КолВо", "Примечание"} <= set(roles["СО"])
    assert {"Трасса|Начало", "ПроходЧерез|КабЛотокМ"} <= set(roles["КЖ"])
    assert "КолВо" not in roles["КЖ"]


def test_controller_dictionary_has_type_sets(tmp_path):
    result = Controller(db_path=_db(tmp_path)).get_dictionary()
    assert result["status"] == "ok"
    assert [group["doc_type"] for group in result["type_sets"]] == ["ВОР", "СО", "КЖ"]
    assert result["canonical"]


def test_ignored_header_is_not_shown(tmp_path):
    db = _db(tmp_path)
    connection = database.init_db(db)
    try:
        header_dictionary.ignore_header(connection, "СтранныйЗаголовок")
    finally:
        connection.close()
    vor = _types(db)[0]
    assert vor["unresolved"] == []


def test_assigned_role_removes_column_from_window(tmp_path):
    """Назначение роли — это синоним справочника, поэтому столбец уходит из окна."""
    db = _db(tmp_path)
    connection = database.init_db(db)
    try:
        header_dictionary.set_alias(connection, "КолВо", "СтранныйЗаголовок")
    finally:
        connection.close()
    assert _types(db)[0]["unresolved"] == []


def test_controller_returns_header_roles(tmp_path):
    result = Controller(db_path=_db(tmp_path)).get_header_roles()
    assert result["status"] == "ok"
    assert [group["doc_type"] for group in result["types"]] == ["ВОР", "СО", "КЖ"]


def test_trace_sub_columns_resolve_and_stay_out_of_book(tmp_path):
    """Подколонки трассы находят роль в справочнике и не расширяют книгу КЖ."""
    db_path = str(tmp_path / "t.db")
    connection = database.init_db(db_path)
    try:
        _add(connection, "sub.doc", "КЖ",
             ["Трасса|Начало|Стойка", "Трасса|Конец|Шкаф", "Трасса|Конец|Марка"],
             ["", "", ""])
    finally:
        connection.close()

    kzh_group = {group["doc_type"]: group for group in _types(db_path)}["КЖ"]
    assert kzh_group["unresolved"] == []
    assert "Трасса|Конец|Марка" in kzh_group["roles"]
    # новая роль — только для БД: в книгу идут те же 7 колонок
    assert kzh_group["book"] == list(kzh.KZH_ORDER)
