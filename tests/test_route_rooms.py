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

