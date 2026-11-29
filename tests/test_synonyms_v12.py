"""Справочник КЖ (версия 12): подколонки трассы и дубль марки.

Шапка «Трасса → Начало/Конец → подколонка» встречается в 11 журналах (ИСЦ, СКС
абонентский/магистральный, СЧ). Каждая подколонка — вариант написания роли
`Трасса|Начало` / `Трасса|Конец`, а «Марка» в блоке конца — отдельная роль только
для БД (`core.kzh.KZH_DROPPED`).

`normalize_header` усекает слова с третьего, поэтому ключей меньше, чем заголовков:
`Трасса|Конец|ПатчПанельКроПан`, `…|ОптКро` и `…|Роз` дают один ключ
`трассаконецпат`. Тест держит все фактические написания — если усечение изменится,
он упадёт первым.
"""

from __future__ import annotations

from core import database as db
from core import doc_types, kzh
from core.transformer.fuzzy_matcher import find_exact_match

START, END = kzh.KZH_ORDER[1], kzh.KZH_ORDER[2]
MARK_ROLE = "Трасса|Конец|Марка"

# Заголовки так, как их отдаёт парсер в сохранённых таблицах журналов.
TRACE_HEADERS = {
    "Трасса|Начало|Стойка": START,
    "Трасса|Начало|СтойкаИсц": START,
    "Трасса|Начало|ПатчПанельКом": START,
    "Трасса|Начало|ПатчПанельКроПан": START,
    "Трасса|Начало|Порт": START,
    "Трасса|Начало|ПортПлинт": START,
    "Трасса|Начало|Помещение": START,
    "Трасса|Начало|Устройство": START,
    "Трасса|Конец|Стойка": END,
    "Трасса|Конец|ПатчПанельКроПан": END,
    "Трасса|Конец|ПатчПанельОптКро": END,
    "Трасса|Конец|ПатчПанельРоз": END,
    "Трасса|Конец|Помещение": END,
    "Трасса|Конец|Порт": END,
    "Трасса|Конец|ПортПлинт": END,
    "Трасса|Конец|Устройство": END,
    "Трасса|Конец|Шкаф": END,
    "Трасса|Конец|Марка": MARK_ROLE,
}


def test_trace_sub_columns_match_exactly(tmp_path):
    """Каждая подколонка трассы находит роль точным поиском (без нечёткого)."""
    con = db.init_db(str(tmp_path / "t.db"))
    for header, role in TRACE_HEADERS.items():
        found = find_exact_match(con, header)
        assert found is not None, header
        assert found["suggested_canonical"] == role, header


def test_mark_duplicate_is_db_only():
    """Дубль марки — роль только для БД: в книгу КЖ и в роли книги не попадает."""
    assert MARK_ROLE in kzh.KZH_DROPPED
    assert MARK_ROLE not in kzh.KZH_ORDER
    assert MARK_ROLE in db.KZH_SYNONYMS


def test_migration_v11_to_v12(tmp_path):
    """БД версии 11 -> 12: подколонки трассы добавляются, ручной синоним не теряется."""
    path = str(tmp_path / "t.db")
    con = db.init_db(path)
    con.execute("DELETE FROM header_synonyms WHERE canonical_name IN (?, ?, ?)",
                (START, END, MARK_ROLE))
    db.add_synonym(con, "МойСтолбец", "моя колонка")
    con.execute("PRAGMA user_version = 11")
    con.commit()
    con.close()

    con = db.init_db(path)
    assert con.execute("PRAGMA user_version").fetchone()[0] == db.SCHEMA_VERSION
    for header, role in TRACE_HEADERS.items():
        assert db.get_canonical_for_synonym(con, header) == role, header
    assert db.get_canonical_for_synonym(con, "Моя колонка") == "МойСтолбец"


def test_trace_roles_are_kzh_roles(tmp_path):
    """Роли подколонок принадлежат набору ролей КЖ (окно «Роли столбцов…»)."""
    con = db.init_db(str(tmp_path / "t.db"))
    roles = db.KZH_SYNONYMS
    assert set(roles) == set(kzh.KZH_ORDER) | set(kzh.KZH_DROPPED)
    assert db.get_canonical_for_synonym(con, "Трасса|Конец|Шкаф") in roles
    assert doc_types.CABLE_LOG == "КЖ"
