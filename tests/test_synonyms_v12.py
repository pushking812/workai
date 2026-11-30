"""Справочник КЖ: подколонки трассы и дубль марки.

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
from core import doc_types, header_dictionary as hd, kzh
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


def test_trace_sub_columns_match_exactly():
    """Каждая подколонка трассы находит роль точным поиском (без нечёткого)."""
    for header, role in TRACE_HEADERS.items():
        found = find_exact_match(header)
        assert found is not None, header
        assert found["suggested_canonical"] == role, header


def test_mark_duplicate_is_db_only():
    """Дубль марки — роль только для БД: в книгу КЖ и в роли книги не попадает."""
    assert MARK_ROLE in kzh.KZH_DROPPED
    assert MARK_ROLE not in kzh.KZH_ORDER
    assert MARK_ROLE in db.KZH_SYNONYMS


def test_new_seed_keys_reach_existing_file():
    """Файл, записанный до появления новых подколонок, дополняется при загрузке."""
    data = hd.load()
    for canonical in (START, END, MARK_ROLE):
        data["canonical"].pop(canonical, None)
    hd.save(data)  # словарь «старой» версии: ключей трассы ещё нет
    hd.add_canonical("МойСтолбец")
    hd.set_alias("МойСтолбец", "моя колонка")

    hd.load()  # слияние с базовым набором кода

    for header, role in TRACE_HEADERS.items():
        assert hd.canonical_for(header) == role, header
    assert hd.canonical_for("Моя колонка") == "МойСтолбец"


def test_trace_roles_are_kzh_roles():
    """Роли подколонок принадлежат набору ролей КЖ (окно «Роли столбцов…»)."""
    roles = db.KZH_SYNONYMS
    assert set(roles) == set(kzh.KZH_ORDER) | set(kzh.KZH_DROPPED)
    assert hd.canonical_for("Трасса|Конец|Шкаф") in roles
    assert doc_types.CABLE_LOG == "КЖ"
