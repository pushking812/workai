"""Помещения в тексте трассы КЖ: «пом.» → запись справочника (только чтение)."""
import sqlite3

import pytest

from core import reference_store as rs
from core import route_rooms


@pytest.fixture
def conn(tmp_path, monkeypatch):
    c = sqlite3.connect(tmp_path / "ref.db")
    c.row_factory = sqlite3.Row
    monkeypatch.setattr(rs, "USAGES", [])
    monkeypatch.setattr(rs, "SEED_PATH", tmp_path / "нет-такого-файла.xlsx")
    rs.ensure_tables(c, seed=False)
    yield c
    c.close()


def _tree(connection):
    """Два здания: у ЗДЦ коды вида «1.4.5», у ФСТ — с префиксом «пом.»."""
    zdc = rs.add_building(connection, "ЗДЦ", "ЕДЦ", "Единый диспетчерский центр")
    e1 = rs.add_floor(connection, zdc, "Э1", "1 этаж", "наземный")
    ep = rs.add_floor(connection, zdc, "ЭП", "Подземный этаж", "подземный")
    rs.add_room(connection, e1, "1.4.5", "Вестибюль")
    rs.add_room(connection, e1, "1.4.6", "Кассы")
    rs.add_room(connection, ep, "-1.16.1", "выс. отм. -7.400")
    fst = rs.add_building(connection, "ФСТ", "ст.Фрунзенская", "")
    ps = rs.add_floor(connection, fst, "ПС", "Помещения станции", "подземный")
    rs.add_room(connection, ps, "пом.4", "Радиоузел")
    rs.add_room(connection, ps, "пом.8в", "Машинное помещение")
    return connection


def test_read_rooms_flat_fields(conn):
    _tree(conn)
    rooms = rs.read_rooms(conn)
    assert {"building", "floor", "code", "name", "uid"} <= set(rooms[0])
    assert any(room["building"] == "ЗДЦ" and room["floor"] == "Э1"
               and room["code"] == "1.4.5" for room in rooms)
    assert all(room["uid"].startswith("ROM-") for room in rooms)


def test_index_from_connection(conn):
    _tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    assert len(index.rooms) == 5


def test_extracts_code_after_pom(conn):
    _tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("X1.01.11 пом. 1.4.5 (Вестибюль)")
    assert mention.code == "1.4.5"
    assert mention.status == route_rooms.FOUND
    assert mention.room.label == "ЗДЦ / Э1 / 1.4.5"


def test_minus_floor_code(conn):
    _tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("X1.01.10.1 пом. -1.16.1")
    assert mention.code == "-1.16.1"
    assert mention.status == route_rooms.FOUND
    assert mention.room.floor == "ЭП"


def test_prefix_in_reference_codes(conn):
    """У ФСТ коды записаны с префиксом «пом.» — при сравнении он снимается."""
    _tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("X1.01.01 пом. 4")
    assert mention.status == route_rooms.FOUND
    assert mention.room.building == "ФСТ"
    assert mention.room.code == "пом.4"


def test_case_and_spaces_dont_matter(conn):
    _tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("ПОМ . 8В")
    assert mention.status == route_rooms.FOUND
    assert mention.room.code == "пом.8в"


def test_key_normalizes():
    assert route_rooms.key(" Пом.4 ") == "4"
    assert route_rooms.key("ПОМ 8В") == "8в"


def test_ambiguous_across_buildings(conn):
    """Один код в двух зданиях — «неоднозначно», выбор не делаем."""
    _tree(conn)
    second = rs.add_building(conn, "ТИ2", "ТИ2", "")
    floor = rs.add_floor(conn, second, "ПС3", "", "подземный")
    rs.add_room(conn, floor, "1.4.5", "Аппаратная")
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("пом. 1.4.5")
    assert mention.status == route_rooms.AMBIGUOUS
    assert mention.room is None
    assert {room.building for room in mention.candidates} == {"ЗДЦ", "ТИ2"}


def test_missing_code(conn):
    _tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("пом. 3.13.10")
    assert mention.status == route_rooms.MISSING
    assert mention.candidates == ()


def test_no_code_in_text(conn):
    _tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    endpoint = index.endpoint("АГО Риком № 1 БУ № 1")
    assert endpoint.status == route_rooms.NO_CODE
    assert endpoint.mentions == ()


def test_several_mentions_in_segment(conn):
    _tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    endpoint = index.endpoint(
        "пом. 4 в лотке – закладная труба – пом. 8в по кабельным конструкциям")
    assert [mention.code for mention in endpoint.mentions] == ["4", "8в"]
    assert endpoint.status == route_rooms.FOUND
    assert [room.code for room in endpoint.rooms] == ["пом.4", "пом.8в"]


def test_status_prefers_found(conn):
    _tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    endpoint = index.endpoint("пом. 4 (Радиоузел) и пом. 3.13.10")
    assert [mention.status for mention in endpoint.mentions] == [
        route_rooms.FOUND, route_rooms.MISSING]
    assert endpoint.status == route_rooms.FOUND


def test_duplicate_suffix_maps_to_plain_code(conn):
    """«350а (#2)» — повтор того же номера; текст «пом. 350а» ищет основной код."""
    _tree(conn)
    zdc = conn.execute("SELECT id FROM ref_buildings WHERE code = 'ЗДЦ'").fetchone()[0]
    floor = conn.execute("SELECT id FROM ref_floors WHERE building_id = ? AND code = 'Э1'",
                         (zdc,)).fetchone()[0]
    rs.add_room(conn, floor, "350а", "Санузел")
    rs.add_room(conn, floor, "350а (#2)", "Санузел")
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("пом. 350а")
    assert mention.status == route_rooms.FOUND
    assert mention.room.code == "350а"


def _add(connection, building, floor, *codes):
    """Добавляет помещения в существующее здание и этаж дерева `_tree`."""
    zdc = connection.execute("SELECT id FROM ref_buildings WHERE code = ?",
                             (building,)).fetchone()[0]
    floor_id = connection.execute(
        "SELECT id FROM ref_floors WHERE building_id = ? AND code = ?",
        (zdc, floor)).fetchone()[0]
    for code in codes:
        rs.add_room(connection, floor_id, code, "")


def test_word_after_pom_is_not_code(conn):
    """«пом. коридор» — слово, а не код: упоминаний нет, текст «кода нет»."""
    _tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    endpoint = index.endpoint("пом. коридор по кабельным металлоконструкциям")
    assert endpoint.mentions == ()
    assert endpoint.status == route_rooms.NO_CODE


def test_word_glue_is_not_code(conn):
    """«по помещению» цепляет «ещению» — цифр нет, значит кода нет."""
    _tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    endpoint = index.endpoint("по помещению кабельного коллектора")
    assert endpoint.mentions == ()
    assert endpoint.status == route_rooms.NO_CODE


def test_number_sign_in_code(conn):
    """«№458в» и «№ 458в» — знак номера снимается, код ищется в справочнике."""
    _tree(conn)
    _add(conn, "ЗДЦ", "Э1", "458в")
    index = route_rooms.RoomIndex.from_connection(conn)
    for text in ("помещение №458в", "помещение № 458в", "Пом.№ 458в"):
        mention, = index.resolve(text)
        assert mention.code == "458в"
        assert mention.status == route_rooms.FOUND


def test_composite_sheet_mark_takes_code(conn):
    """«1/1-1.16.8» — пометка листа и код: берётся часть, которая есть."""
    _tree(conn)
    _add(conn, "ЗДЦ", "Э1", "1.16.8")
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("пом. 1/1-1.16.8 ПКД № 1.2.6")
    assert mention.code == "1.16.8"
    assert mention.status == route_rooms.FOUND


def test_composite_range_is_two_rooms(conn):
    """«1.16.4-1.2.1» — диапазон: два помещения, оба найдены."""
    _tree(conn)
    _add(conn, "ЗДЦ", "Э1", "1.16.4", "1.2.1")
    index = route_rooms.RoomIndex.from_connection(conn)
    endpoint = index.endpoint("пом. 1.16.4-1.2.1 (ось Г) Геркон")
    assert [(mention.code, mention.status) for mention in endpoint.mentions] == [
        ("1.16.4", route_rooms.FOUND), ("1.2.1", route_rooms.FOUND)]
    assert endpoint.status == route_rooms.FOUND


def test_composite_without_match_is_missing(conn):
    """«СТП-24» не превращается в помещение «24»: части с точкой нет — «не найдено»."""
    _tree(conn)
    _add(conn, "ЗДЦ", "Э1", "24")
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("пом. СТП-24 по кабельным конструкциям")
    assert mention.code == "СТП-24"
    assert mention.status == route_rooms.MISSING


def test_letter_suffix_is_ambiguous(conn):
    """«1.4.2» при «1.4.2а»/«1.4.2б» — «неоднозначно» с кандидатами."""
    _tree(conn)
    _add(conn, "ЗДЦ", "Э1", "1.4.2а", "1.4.2б")
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("Пункт досмотра (пом. 1.4.2)")
    assert mention.code == "1.4.2"
    assert mention.status == route_rooms.AMBIGUOUS
    assert mention.room is None
    assert {room.code for room in mention.candidates} == {"1.4.2а", "1.4.2б"}


def test_numeric_suffix_stays_missing(conn):
    """«5.16.4» не «находит» «5.16.40»/«5.16.41»: остаток из цифр не годится."""
    _tree(conn)
    _add(conn, "ЗДЦ", "Э1", "5.16.40", "5.16.41")
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("Пом. 5.16.4, ХМ1")
    assert mention.status == route_rooms.MISSING
    assert mention.candidates == ()


def test_longer_letter_code_is_ambiguous(conn):
    """«3.13.10в» при «3.13.10» — кандидат один, но статус «неоднозначно»."""
    _tree(conn)
    _add(conn, "ЗДЦ", "Э1", "3.13.10")
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("пом. 3.13.10в")
    assert mention.code == "3.13.10в"
    assert mention.status == route_rooms.AMBIGUOUS
    assert [room.code for room in mention.candidates] == ["3.13.10"]


def _floor(connection, building, floor, kind="наземный"):
    """Добавляет этаж в здание дерева `_tree`."""
    bld = connection.execute("SELECT id FROM ref_buildings WHERE code = ?",
                             (building,)).fetchone()[0]
    return rs.add_floor(connection, bld, floor, "", kind)


def _alias_tree(connection):
    """Справочник под алиасы: коды-цели тех решений владельца 05.12."""
    _tree(connection)
    _add(connection, "ЗДЦ", "ЭП", "0.16.1", "0.16.7", "0.16.22", "0.16.25")
    _floor(connection, "ЗДЦ", "Э2")
    _add(connection, "ЗДЦ", "Э2", "2/3", "2.16.9", "2.10.3")
    _floor(connection, "ЗДЦ", "Э3")
    _add(connection, "ЗДЦ", "Э3", "3.13.2", "3.13.4")
    _floor(connection, "ЗДЦ", "Э5")
    _add(connection, "ЗДЦ", "Э5", "5.16.5", "5.16.25")
    ds = rs.add_building(connection, "ДС1", "ДС1", "")
    floor = rs.add_floor(connection, ds, "Э3", "", "наземный")
    rs.add_room(connection, floor, "351б", "Ситуационный центр")
    return connection


@pytest.mark.parametrize("written, correct", [
    ("0.16.27", "0.16.1"),
    ("0.15.25", "0.16.25"),
    ("0.16.4", "0.16.7"),
    ("2.10.23", "2.10.3"),
    ("2.16.19", "2.16.9"),
    ("5.16.4", "5.16.5"),
    ("5.16.52", "5.16.25"),
    ("3.12.2", "3.13.2"),
    ("3.12.4", "3.13.4"),
    ("315б", "351б"),
])
def test_alias_typo_resolves_to_reference_code(conn, written, correct):
    """Опечатки журнала (решения владельца 05.12): находится верный код."""
    _alias_tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve(f"пом. {written}")
    assert mention.code == written
    assert mention.status == route_rooms.FOUND
    assert mention.room.code == correct


def test_exact_code_wins_over_alias(conn):
    """Алиас не перебивает точное совпадение: есть и `0.16.4`, и `0.16.7`."""
    _alias_tree(conn)
    _add(conn, "ЗДЦ", "ЭП", "0.16.4")
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("пом. 0.16.4")
    assert mention.status == route_rooms.FOUND
    assert mention.room.code == "0.16.4"


def test_alias_code_broken_by_space(conn):
    """«пом. 3.13. 4» — разрыв после точки: «3.13.» находится как `3.13.4`."""
    _alias_tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("АСР-03.1.6 2.01.21 пом. 3.13. 4")
    assert mention.code == "3.13"
    assert mention.status == route_rooms.FOUND
    assert mention.room.code == "3.13.4"


def test_alias_code_written_with_spaces(conn):
    """«пом. 0 16 22» — код через пробелы вместо точек: `0.16.22`."""
    _alias_tree(conn)
    _add(conn, "ЗДЦ", "Э1", "0.1.1")
    index = route_rooms.RoomIndex.from_connection(conn)
    endpoint = index.endpoint("по пом. 0 16 22 и пом. 0.1.1 в лотке")
    first, second = endpoint.mentions
    assert (first.code, first.room.code) == ("0", "0.16.22")
    assert (second.code, second.room.code) == ("0.1.1", "0.1.1")
    assert endpoint.status == route_rooms.FOUND


def test_alias_staircase(conn):
    """«помещение ЛК2/3» — лестничная клетка: код справочника `2/3`."""
    _alias_tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve(
        "вход в холл (2.16.7) со стороны лестничной клетки ЛК3 (помещение ЛК2/3)")
    assert mention.code == "ЛК2/3"
    assert mention.status == route_rooms.FOUND
    assert mention.room.floor == "Э2"
    assert mention.room.code == "2/3"


def test_alias_does_not_guess(conn):
    """Незнакомый код алиасом не становится: «не найдено»."""
    _alias_tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    mention, = index.resolve("пом. 9.9.99")
    assert mention.code == "9.9.99"
    assert mention.status == route_rooms.MISSING
    assert mention.candidates == ()


def test_alias_inside_composite_code(conn):
    """«1.2.1-5.16.4» — алиас работает и в частях составного кода."""
    _alias_tree(conn)
    _add(conn, "ЗДЦ", "Э1", "1.2.1")
    index = route_rooms.RoomIndex.from_connection(conn)
    endpoint = index.endpoint("пом. 1.2.1-5.16.4 (ось Г)")
    assert [(mention.code, mention.status) for mention in endpoint.mentions] == [
        ("1.2.1", route_rooms.FOUND), ("5.16.5", route_rooms.FOUND)]


def test_alias_function_keeps_unknown_codes():
    """`alias` — только таблица решений: регистр/пробелы не важны, догадок нет."""
    assert route_rooms.alias(" Пом.0.16. 27 ") == "0.16.1"
    assert route_rooms.alias("ЛК2/3") == "2/3"
    assert route_rooms.alias("1.4.5") == "1.4.5"
    assert route_rooms.alias(None) == ""


def _stage_tree(connection):
    """Э3 Здания ЕДЦМ: помещение 1-го этапа, 2-го этапа и общее (без метки)."""
    _tree(connection)
    floor = _floor(connection, "ЗДЦ", "Э3")
    rs.add_room(connection, floor, "3.13.4", "Кабинет главного инженера", stage="1")
    rs.add_room(connection, floor, "3.13.10", "Серверная", stage="2")
    rs.add_room(connection, floor, "3.9.1", "Коридор", stage="")
    return connection


def test_stage_skips_rooms_of_other_stage(conn):
    """Помещение чужого этапа не кандидат: для 1-го этапа «3.13.10» — «не найдено»."""
    _stage_tree(conn)
    text = "пом. 3.13.4, пом. 3.13.10, пом. 3.9.1"
    first = route_rooms.RoomIndex.from_connection(conn, stage="1")
    assert [(m.status, m.room and m.room.code) for m in first.resolve(text)] == [
        (route_rooms.FOUND, "3.13.4"), (route_rooms.MISSING, None),
        (route_rooms.FOUND, "3.9.1")]
    second = route_rooms.RoomIndex.from_connection(conn, stage="2")
    assert [(m.status, m.room and m.room.code) for m in second.resolve(text)] == [
        (route_rooms.MISSING, None), (route_rooms.FOUND, "3.13.10"),
        (route_rooms.FOUND, "3.9.1")]


def test_no_stage_searches_every_room(conn):
    """Без этапа (шифр без номера) ищутся все помещения, как раньше."""
    _stage_tree(conn)
    index = route_rooms.RoomIndex.from_connection(conn)
    assert [m.status for m in index.resolve("пом. 3.13.4, пом. 3.13.10")] == [
        route_rooms.FOUND, route_rooms.FOUND]


def test_stage_filters_suffix_candidates(conn):
    """Буквенный остаток по чужому этапу не показывается в кандидатах.

    Статус такой находки остаётся «неоднозначно» (код в журнале отличается от
    кода справочника), но кандидат — только помещение своего этапа.
    """
    _tree(conn)
    floor = _floor(conn, "ЗДЦ", "Э3")
    rs.add_room(conn, floor, "3.13.1а", "Приёмная", stage="1")
    rs.add_room(conn, floor, "3.13.1б", "Приёмная", stage="2")
    plain, = route_rooms.RoomIndex.from_connection(conn).resolve("пом. 3.13.1")
    assert {room.code for room in plain.candidates} == {"3.13.1а", "3.13.1б"}
    mention, = route_rooms.RoomIndex.from_connection(conn, stage="2").resolve("пом. 3.13.1")
    assert [room.code for room in mention.candidates] == ["3.13.1б"]


def test_read_rooms_carries_stage(conn):
    """`read_rooms` отдаёт метку этапа; у помещения без метки она пустая."""
    _stage_tree(conn)
    rooms = {room["code"]: room["stage"] for room in rs.read_rooms(conn)}
    assert rooms["3.13.10"] == "2"
    assert rooms["3.13.4"] == "1"
    assert rooms["3.9.1"] == ""

