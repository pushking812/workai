"""Книга `КЖ-ПОМ`: помещения концов трассы, `Сведение`, `Ошибки` (решения 05.12).

Коды помещений ищутся в справочнике `data/reference.db` (`core.route_rooms`);
здесь справочник — файл `reference.db` рядом с временной app.db, как в продукте.
"""

from __future__ import annotations

import datetime as dt
import sqlite3

import openpyxl
import pytest

from core import database, documents_store, kit_report, kit_rows, kzh, report_merge
from core import reference_store as rs
from core import rooms_book, route_rooms, versions


@pytest.fixture()
def rooms(tmp_path, monkeypatch):
    """Справочник в файле `reference.db` рядом с БД: ЗДЦ Э1 и ФСТ ПС.

    Код `1.4.6` есть в двух зданиях (проверка «неоднозначно»), `1.4.5` — только
    в ЗДЦ, `пом.4` — у ФСТ (код в справочнике с префиксом «пом.»).
    """
    monkeypatch.delenv("WORKAI_REFERENCE_DB", raising=False)
    monkeypatch.setattr(rs, "USAGES", [])
    monkeypatch.setattr(rs, "SEED_PATH", tmp_path / "нет-такого-файла.xlsx")
    connection = sqlite3.connect(tmp_path / "reference.db")
    connection.row_factory = sqlite3.Row
    rs.ensure_tables(connection, seed=False)
    zdc = rs.add_building(connection, "ЗДЦ", "ЕДЦ", "Единый диспетчерский центр")
    e1 = rs.add_floor(connection, zdc, "Э1", "1 этаж", "наземный")
    rs.add_room(connection, e1, "1.4.5", "Вестибюль")
    rs.add_room(connection, e1, "1.4.6", "Кассы")
    fst = rs.add_building(connection, "ФСТ", "ст.Фрунзенская", "")
    ps = rs.add_floor(connection, fst, "ПС", "Помещения станции", "подземный")
    rs.add_room(connection, ps, "пом.4", "Радиоузел")
    rs.add_room(connection, ps, "1.4.6", "Кассы станции")
    yield connection
    connection.close()


COLUMNS = list(kzh.COLUMNS)


def _row(number=1, document="kzh.doc", section="", code="КЛ-1", start="", end="",
         mark="ВВГнг(А)-LS", length=""):
    """Строка журнала в порядке `kzh.COLUMNS` (12 колонок)."""
    return [document, 1, number, section, code, "", start, end, "", mark, "", length]


def _data(rooms, rows):
    index = route_rooms.RoomIndex.from_connection(rooms)
    return rooms_book.data_rows(COLUMNS, rows, index)


def test_data_rows_adds_room_columns(rooms):
    """`Данные`: помещение и статус обоих концов; помещение — только у «найдено»."""
    columns, rows = _data(rooms, [
        _row(number=1, start="X1.01.11 пом. 1.4.5", end="пом. 3.13.10"),
        _row(number=2, start="пом. 1.4.6", end="АГО Риком № 1"),
    ])
    assert columns == COLUMNS + list(rooms_book.ROOM_COLUMNS)
    assert rows[0][-8:] == ["ЗДЦ", "Э1", "1.4.5", "найдено", "", "", "", "не найдено"]
    assert rows[1][-8:] == ["", "", "", "неоднозначно", "", "", "", "кода нет"]


def test_summary_counts_row_once(rooms):
    """Сведение: строка с обоими концами в одном помещении считается один раз."""
    columns, data = _data(rooms, [
        _row(number=1, start="пом. 1.4.5", end="пом. 1.4.5", length=10, mark="ВВГ"),
        _row(number=2, start="пом. 1.4.5", end="пом. 1.4.6", length=5, mark="ВВГ"),
        _row(number=3, start="пом. 1.4.5", end="пом. 4", length=7, mark=""),
    ])
    assert rooms_book.summary(columns, data) == [
        ["ЗДЦ", "Э1", "1.4.5", 3, 3, 1, 22, 2],
        ["ФСТ", "ПС", "пом.4", 1, 0, 1, 7, 1],
    ]


def test_summary_skips_text_length(rooms):
    """Склейка позиций (`'87 130 84'`) в сумму не идёт: длина остаётся текстом."""
    columns, data = _data(rooms, [
        _row(number=1, start="пом. 1.4.5", end="", length="87 130 84"),
        _row(number=2, start="пом. 1.4.5", end="", length="0,5"),
    ])
    summary = rooms_book.summary(columns, data)
    assert [row[3:] for row in summary] == [[2, 2, 0, 0.5, 1]]


def test_errors_only_unresolved_ends(rooms):
    """`Ошибки`: «не найдено»/«неоднозначно» с кандидатами; «кода нет» не ошибка."""
    index = route_rooms.RoomIndex.from_connection(rooms)
    rows = rooms_book.errors(COLUMNS, [
        _row(number=1, section="КЛ-6кВ", code="КЛ-1",
             start="пом. 1.4.6", end="пом. 3.13.10"),
        _row(number=2, start="пом. 1.4.5", end="АГО Риком № 1"),
    ], index)
    assert [row[3] for row in rows] == ["начало", "конец"]
    first, second = rows
    assert first[:3] == ["kzh.doc", "КЛ-6кВ", "КЛ-1"]
    assert (first[4], first[5]) == ("пом. 1.4.6", "неоднозначно")
    assert first[6] == "ЗДЦ / Э1 / 1.4.6; ФСТ / ПС / 1.4.6"
    assert (second[4], second[5], second[6]) == ("пом. 3.13.10", "не найдено", "")


def test_errors_empty_when_all_resolved(rooms):
    """Все концы разрешены — список пуст (лист пишет «Замечаний нет»)."""
    index = route_rooms.RoomIndex.from_connection(rooms)
    assert rooms_book.errors(COLUMNS, [
        _row(number=1, start="пом. 1.4.5", end="АГО Риком № 1"),
    ], index) == []


def _kzh_document(connection, code="КОМПЛЕКТ.КЖ", start="пом. 1.4.5", end="пом. 1.4.6"):
    """Документ КЖ в app.db: строка «пом. 1.4.5 → пом. 1.4.6», длина 10."""
    file_id = database.add_file(
        connection, "h_kzh", "/x/КОМПЛЕКТ/ИЗМ0/kzh.docx", "kzh.docx",
        {"doc_code": code, "doc_type": "КЖ", "revision": "0",
         "revision_date": "2026-05-20", "stamp_status": "OK"})
    documents_store.save_document_tables(connection, file_id, [{
        "table_no": 1,
        "headers": list(COLUMNS),
        "canonical_headers": list(COLUMNS),
        "rows": [{"row_index": 1, "cells": ["1"], "is_empty": False, "canonical": {
            "ОбозначениеКабеляПро": "КЛ-1",
            "Трасса|Начало": start,
            "Трасса|Конец": end,
            "КабельПровод|ПоПроекту|Марка": "ВВГнг(А)-LS",
            "КабельПровод|ПоПроекту|ДлинаМ": "10"}}],
    }])
    return file_id


def _document(tmp_path, **options):
    """КЖ в временной app.db рядом со справочником (`reference.db`)."""
    connection = database.init_db(str(tmp_path / "t.db"))
    try:
        return _kzh_document(connection, **options)
    finally:
        connection.close()


def _build(tmp_path, file_id, code="КОМПЛЕКТ"):
    """Сборка книг комплекта из одного КЖ: папка `kits`, дата фиксирована."""
    group = {"kit_id": None, "code": code, "revision": 0, "date": "2026-05-20",
             "by_type": {"КЖ": []}, "ids_by_type": {"КЖ": [file_id]},
             "file_ids": [file_id]}
    return kit_report.build_kit_reports(
        [group], out_dir=str(tmp_path / "kits"), db_path=str(tmp_path / "t.db"),
        now=dt.datetime(2026, 5, 20, 12, 0, 0))


def test_kit_book_kzh_pom(tmp_path, rooms):
    """Книга комплекта: листы владельца, `Сведение` и `Ошибки` по справочнику."""
    file_id = _document(tmp_path)
    books = _build(tmp_path, file_id)
    assert [book["doc_type"] for book in books] == ["КЖ", "КЖ-ПОМ"]
    book = books[-1]
    assert book["path"].endswith("КЖ-ПОМ_20260520_120000.xlsx")
    assert (book["rows"], book["summary_rows"], book["errors"]) == (1, 1, 1)
    assert book["algorithm_version"] == versions.algorithm_version(kit_rows.ROOM_TYPE) == "4"
    assert book["template_version"] == versions.PYTHON_BOOK

    workbook = openpyxl.load_workbook(book["path"])
    try:
        assert workbook.sheetnames == ["Метаданные", "Данные", "Сведение", "Ошибки"]
        data = workbook["Данные"]
        header = [cell.value for cell in data[1]]
        assert header[-8:] == list(rooms_book.ROOM_COLUMNS)
        row = dict(zip(header, [cell.value for cell in data[2]]))
        assert (row["ЗданиеНачала"], row["ПомещениеНачала"], row["СтатусНачала"]) == \
            ("ЗДЦ", "1.4.5", "найдено")
        # Пустая ячейка книги читается как None: помещение не найдено однозначно.
        assert (row["ПомещениеКонца"], row["СтатусКонца"]) == (None, "неоднозначно")
        assert "ДанныеКЖПОМ" in data.tables
        summary = workbook["Сведение"]
        assert [cell.value for cell in summary[1]] == list(rooms_book.SUMMARY_COLUMNS)
        assert [cell.value for cell in summary[2]] == ["ЗДЦ", "Э1", "1.4.5", 1, 1, 0, 10, 1]
        assert summary["G2"].number_format == "#,##0"
        errors = workbook["Ошибки"]
        assert [cell.value for cell in errors[1]] == list(rooms_book.ERROR_HEADER)
        assert [cell.value for cell in errors[2]][3:6] == [
            "конец", "пом. 1.4.6", "неоднозначно"]
    finally:
        workbook.close()


def test_kit_book_uses_stage_from_code(tmp_path, rooms):
    """Шифр комплекта задаёт этап: помещение другого этапа на Э3 — «не найдено»."""
    zdc = rooms.execute("SELECT id FROM ref_buildings WHERE code = 'ЗДЦ'").fetchone()[0]
    floor = rs.add_floor(rooms, zdc, "Э3", "3 этаж", "наземный")
    rs.add_room(rooms, floor, "3.13.9", "Кабинет 1-го этапа", stage="1")
    rs.add_room(rooms, floor, "3.13.10", "Серверная 2-го этапа", stage="2")
    file_id = _document(tmp_path, code="ЕСТ-ПМ-80825-Р-1-СКС.КЖ",
                        start="пом. 3.13.10", end="пом. 3.13.9")
    book = _build(tmp_path, file_id, code="ЕСТ-ПМ-80825-Р-1-СКС")[-1]
    assert (book["summary_rows"], book["errors"]) == (1, 1)

    workbook = openpyxl.load_workbook(book["path"])
    try:
        data = workbook["Данные"]
        header = [cell.value for cell in data[1]]
        row = dict(zip(header, [cell.value for cell in data[2]]))
        assert (row["ПомещениеНачала"], row["СтатусНачала"]) == (None, "не найдено")
        assert (row["ПомещениеКонца"], row["СтатусКонца"]) == ("3.13.9", "найдено")
        errors = workbook["Ошибки"]
        assert [cell.value for cell in errors[2]][4:6] == ["пом. 3.13.10", "не найдено"]
    finally:
        workbook.close()


def test_no_reference_no_room_book(tmp_path, monkeypatch):
    """Без справочника книга `КЖ-ПОМ` не собирается (план на неё не зациклится)."""
    monkeypatch.delenv("WORKAI_REFERENCE_DB", raising=False)
    file_id = _document(tmp_path)
    assert not kit_report.room_book_available(str(tmp_path / "t.db"))
    assert [book["doc_type"] for book in _build(tmp_path, file_id)] == ["КЖ"]


def test_merge_reports_skips_kzh_pom(tmp_path, monkeypatch):
    """Объединённая книга `КЖ-ПОМ` не собирается: тип уходит в `skipped`."""
    monkeypatch.delenv("WORKAI_REFERENCE_DB", raising=False)
    db = str(tmp_path / "t.db")
    connection = database.init_db(db)
    try:
        file_id = _kzh_document(connection)
        report_id = documents_store.add_report(connection, kit_rows.ROOM_TYPE,
                                               [file_id], file_path=None)
    finally:
        connection.close()
    connection = database.init_db(db)
    try:
        result = report_merge.merge_reports(connection, [report_id],
                                            root=str(tmp_path / "merged"))
    finally:
        connection.close()
    assert result["books"] == []
    assert result["skipped"] == [{
        "report_type": kit_rows.ROOM_TYPE,
        "message": "объединённая книга КЖ-ПОМ не собирается"}]

