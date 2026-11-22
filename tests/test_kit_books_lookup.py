"""Поиск книг комплекта для scripts/make_reconcile.py и scripts/run_kit_check.py.

Excel не запускается: проверяется только раскладка, которую создаёт
«Сформировать отчеты» (`data/queries/<шифр>_Изм<N>_<дата>/`) и `run_kit_check build`
(`data/_pq_work/<метка>/books/<шифр>_Изм<N>_<дата>/`).
"""

import importlib.util
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
STAMP = "20261122_101500"
KIT = "ЕСТ-ПМ-80825-Р-1-АПС_Изм1_2026-05-20"


def _load(name: str):
    spec = importlib.util.spec_from_file_location(name, ROOT / "scripts" / f"{name}.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


reconcile = _load("make_reconcile")
kit_check = _load("run_kit_check")


def _books(folder: Path, names=("ВОР", "СО", "ВОР+СО"), stamp: str = STAMP) -> Path:
    folder.mkdir(parents=True, exist_ok=True)
    for name in names:
        (folder / f"{name}_{stamp}.xlsx").write_bytes(b"x")
    return folder


def test_reconcile_finds_kit_folder(tmp_path):
    """Книги в папке комплекта: частичный набор (без ВОР+СО) не считается комплектом."""
    kit = _books(tmp_path / KIT)
    _books(tmp_path / "ЕСТ-ПМ-80825-Р-1-АПС_Изм0_2023-06-19", names=("ВОР", "СО"), stamp="20261122_090000")
    assert reconcile.find_book_set(tmp_path) == (kit, STAMP)
    with pytest.raises(FileNotFoundError, match="нет комплекта"):
        reconcile.find_book_set(tmp_path, stamp="20261122_090000")


def test_reconcile_flat_folder_and_stamp_filter(tmp_path):
    """Старая раскладка: книги прямо в папке; метка ограничивает выбор."""
    _books(tmp_path, stamp="20260101_000000")
    later = _books(tmp_path, stamp="20260202_000000")
    assert reconcile.find_book_set(tmp_path) == (later, "20260202_000000")
    assert reconcile.find_book_set(tmp_path, stamp="20260101_000000") == (tmp_path, "20260101_000000")


def test_reconcile_reports_missing_set(tmp_path):
    _books(tmp_path / KIT, names=("ВОР", "СО"))
    with pytest.raises(FileNotFoundError, match="нет комплекта"):
        reconcile.find_book_set(tmp_path)
    with pytest.raises(FileNotFoundError, match="нет папки"):
        reconcile.find_book_set(tmp_path / "нет-такой")


def test_kit_check_books_of_kit_folder(tmp_path):
    """Книги рекурсивно из папки комплекта, в порядке ВОР, СО, ВОР+СО."""
    _books(tmp_path / "books" / KIT)
    (tmp_path / "books" / f"Сверка_итогов_{STAMP}.xlsx").write_bytes(b"x")
    names = [path.name for path in kit_check.books_of(tmp_path)]
    assert names == [f"ВОР_{STAMP}.xlsx", f"СО_{STAMP}.xlsx", f"ВОР+СО_{STAMP}.xlsx"]
