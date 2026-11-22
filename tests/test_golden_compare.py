"""Golden-сверка (Этап 0 переработки): сравнение книг и сбор эталонов."""

import datetime as dt
import importlib.util
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]


def _load(name: str):
    spec = importlib.util.spec_from_file_location(name, ROOT / "scripts" / f"{name}.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


compare = _load("golden_compare")
collect = _load("golden_collect")


def _book(path, rows, sheet="Данные", bold=False):
    import openpyxl

    workbook = openpyxl.Workbook()
    sheet_obj = workbook.active
    sheet_obj.title = sheet
    for row in rows:
        sheet_obj.append(list(row))
    if bold and sheet_obj.max_row:
        sheet_obj.cell(row=1, column=1).font = openpyxl.styles.Font(bold=True)
        sheet_obj.cell(row=1, column=1).number_format = "0.00"
    workbook.save(path)
    return str(path)


def test_normalize_numbers_dates_and_empty():
    assert compare.normalize(None) == ""
    assert compare.normalize("  текст ") == "текст"
    assert compare.normalize(0.1 + 0.2) == compare.normalize(0.3)
    assert compare.normalize(5.0) == 5
    assert compare.normalize(dt.date(2026, 11, 21)) == "2026-11-21"


def test_compare_sheets_value_and_order():
    same = compare.compare_sheets([["a", 1], ["b", 2]], [["a", 1], ["b", 2]])
    assert same["status"] == "equal" and same["diff_count"] == 0
    changed = compare.compare_sheets([["a", 1], ["b", 2]], [["a", 1], ["b", 3]])
    assert changed["status"] == "different"
    assert changed["diffs"] == [{"row": 2, "column": 2, "a": 2, "b": 3}]
    reordered = compare.compare_sheets([["a"], ["b"]], [["b"], ["a"]])
    assert reordered["diff_count"] == 2


def test_compare_ignores_styles_and_trailing_empty_rows(tmp_path):
    left = _book(tmp_path / "a.xlsx", [["Итог", 1], ["Строка", 2]])
    right = _book(tmp_path / "b.xlsx", [["Итог", 1], ["Строка", 2], [None, None], [None, None]], bold=True)
    result = compare.compare_books(left, right)
    assert result["status"] == "equal" and result["diff_count"] == 0


def test_compare_books_reports_difference(tmp_path):
    left = _book(tmp_path / "a.xlsx", [["Итог", 10]])
    right = _book(tmp_path / "b.xlsx", [["Итог", 11]])
    result = compare.compare_books(left, right)
    assert result["status"] == "different"
    assert "Данные" in result["sheets"]
    assert "R1C2" in compare.describe(result)


def test_compare_books_checks_requested_sheets(tmp_path):
    left = _book(tmp_path / "a.xlsx", [["x"]])
    right = _book(tmp_path / "b.xlsx", [["x"]])
    result = compare.compare_books(left, right, ["НетЛиста"])
    assert result["status"] == "different"
    assert result["missing_sheets"] == ["НетЛиста"]


def test_find_sets_and_collect(tmp_path):
    source = tmp_path / "queries"
    source.mkdir()
    for name in ("ВОР_20260101_000000.xlsx", "СО_20260101_000000.xlsx",
                 "ВОР+СО_20260101_000000.xlsx", "ВОР_20260202_000000.xlsx"):
        (source / name).write_bytes(b"x")
    sets = collect.find_sets(str(source))
    assert collect.latest_key(sets) == ("", "20260101_000000")  # 20260202 без СО и ВОР+СО
    result = collect.collect(None, folder=str(source), target_root=str(tmp_path / "golden"))
    assert result["status"] == "ok"
    assert result["missing"] == []
    assert len(list((tmp_path / "golden" / "20260101_000000").iterdir())) == 3


def test_collect_reports_missing_books(tmp_path):
    source = tmp_path / "queries"
    source.mkdir()
    (source / "ВОР_20260101_000000.xlsx").write_bytes(b"x")
    result = collect.collect(None, folder=str(source), target_root=str(tmp_path / "golden"))
    assert result["status"] == "ok"
    assert set(result["missing"]) == {"СО", "ВОР+СО"}


def test_collect_kit_folders(tmp_path):
    """Книги в папках комплектов: одна метка времени на несколько комплектов."""
    source = tmp_path / "queries"
    for kit in ("ЕСТ-АПС_Изм1_2026-05-20", "ЕСТ-КСОБ_Изм1_2026-06-01"):
        folder = source / kit
        folder.mkdir(parents=True)
        for name in ("ВОР", "СО", "ВОР+СО"):
            (folder / f"{name}_20260101_000000.xlsx").write_bytes(b"x")
    sets = collect.find_sets(str(source))
    assert collect.latest_key(sets) == ("ЕСТ-КСОБ_Изм1_2026-06-01", "20260101_000000")
    result = collect.collect(None, folder=str(source), target_root=str(tmp_path / "golden"))
    assert result["status"] == "ok" and result["kit"] == "ЕСТ-КСОБ_Изм1_2026-06-01"
    # метка одна на два комплекта: каждый комплект получает свой подкаталог
    assert Path(result["target"]) == tmp_path / "golden" / "20260101_000000" / "ЕСТ-КСОБ_Изм1_2026-06-01"
    assert len(list(Path(result["target"]).iterdir())) == 3
    other = collect.collect(None, folder=str(source), target_root=str(tmp_path / "golden2"), kit="АПС")
    assert other["kit"] == "ЕСТ-АПС_Изм1_2026-05-20"
    assert Path(other["target"]) == tmp_path / "golden2" / "20260101_000000" / "ЕСТ-АПС_Изм1_2026-05-20"


def test_golden_matches_current_books(tmp_path):
    """Собранный эталон совпадает с книгой в `data/queries` (если эталон собран)."""
    golden = ROOT / "РД" / "_golden"
    labels = sorted(p.name for p in golden.glob("*")) if golden.is_dir() else []
    if not labels:
        pytest.skip("эталоны не собраны: python scripts/golden_collect.py")
    checked = 0
    for label in labels:
        for book in (golden / label).glob("*.xlsx"):
            source = ROOT / "data" / "queries" / book.name
            if not source.is_file():
                continue
            result = compare.compare_books(str(book), str(source))
            assert result["status"] == "equal", compare.describe(result)
            checked += 1
    if not checked:
        pytest.skip("в data/queries нет книг, совпадающих с эталоном")
