"""Проверка книг комплектов (`scripts.verify_kits`) — без Excel и без сборки книг."""

from __future__ import annotations

import zipfile

import openpyxl

from scripts import verify_kits


def test_types_have_expected_sheets():
    """Состав листов по типам: журнал и связки — со сводной и листами отладки."""
    assert verify_kits.SHEETS["ВОР"] == ("Метаданные", "Данные", "Ошибки")
    assert verify_kits.SHEETS["КЖ"][2] == "Сводная"
    assert "Только_в_ВОР" in verify_kits.SHEETS["ВОР+СО"]
    assert "Только_в_КЖ" in verify_kits.SHEETS["КЖ+СО"]
    assert verify_kits.SHEETS["КЖ+СО"][2] == "Итоговая"


def test_missing_book_is_reported(tmp_path):
    notes = verify_kits.check_book(str(tmp_path / "нет.xlsx"), "ВОР", set())
    assert notes and "файла книги нет" in notes[0]


def test_unknown_type_is_reported(tmp_path):
    notes = verify_kits.check_book(str(tmp_path / "книга.xlsx"), "СВОР", set())
    assert notes == ["неизвестный тип отчёта: СВОР"]


def test_pq_parts_are_reported(tmp_path):
    """Книга со слоем Power Query — замечание, даже если остальное в порядке."""
    path = tmp_path / "книга.xlsx"
    book = openpyxl.Workbook()
    book.active.title = "Метаданные"
    book.create_sheet("Данные")
    book.create_sheet("Ошибки")
    book.save(path)
    book.close()
    with zipfile.ZipFile(path, "a") as archive:
        archive.writestr("xl/connections.xml", "<connections/>")
    notes = verify_kits.check_book(str(path), "ВОР", set())
    assert any("Power Query" in note for note in notes)


def test_pivot_total_is_read_from_row_header_column(tmp_path):
    """У сводной ВОР/СО первая колонка — `Пункт`, итог ищется по `Названия строк`."""
    path = tmp_path / "книга.xlsx"
    book = openpyxl.Workbook()
    sheet = book.active
    sheet.title = "Сводная"
    sheet.append(["Пункт", "Названия строк", "СуммаВОР"])
    sheet.append(["1", "Работа", 10])
    sheet.append(["", "Общий итог", 10])
    book.save(path)
    book.close()
    opened = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        assert verify_kits._last_label(opened["Сводная"]) == "Общий итог"
    finally:
        opened.close()
