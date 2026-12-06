"""Golden-сверка (Этап 0 переработки): сравнение книг и сбор эталонов."""

import datetime as dt
import importlib.util
import json
from pathlib import Path

import pytest

from core import versions

ROOT = Path(__file__).resolve().parents[1]
# Книги комплектов — `data/reports/kits`; `data/queries` — папка стенда PQ,
# оставлена запасным путём для старых раскладок.
BOOK_FOLDERS = (ROOT / "data" / "reports" / "kits", ROOT / "data" / "queries")
MANIFEST_NAME = "эталон.json"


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


def test_number_and_its_text_are_equal():
    """PQ пишет числа текстом, модель Python — числом: это одно и то же значение."""
    assert compare.same_value(1, "1")
    assert compare.same_value(2.12, "2.12")
    assert compare.same_value("2.12", 2.12)
    assert not compare.same_value(1.1, "1.10")   # написание текста не подменяется
    assert not compare.same_value(1, "01")
    assert not compare.same_value("1,5", 1.5)
    assert compare.compare_sheets([[1, "шт"]], [["1", "шт"]])["status"] == "equal"


def test_compare_unordered_keeps_multiplicity():
    rows = [["a"], ["b"]]
    assert compare.compare_sheets(rows, [["b"], ["a"]])["status"] == "different"
    assert compare.compare_sheets(rows, [["b"], ["a"]], ordered=False)["status"] == "equal"
    repeated = compare.compare_sheets([["a"], ["a"]], [["a"]], ordered=False)
    assert repeated["status"] == "different" and repeated["diff_count"] == 1
    assert repeated["ordered"] is False


def test_compare_books_unordered_sheet(tmp_path):
    left = _book(tmp_path / "a.xlsx", [["Строка"], ["a"], ["b"]])
    right = _book(tmp_path / "b.xlsx", [["Строка"], ["b"], ["a"]])
    assert compare.compare_books(left, right)["status"] == "different"
    result = compare.compare_books(left, right, ["Данные"], unordered=("Данные",))
    assert result["status"] == "equal" and result["sheets"]["Данные"]["ordered"] is False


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


def _manifests() -> list[Path]:
    root = ROOT / "РД" / "_golden"
    return sorted(root.rglob(MANIFEST_NAME)) if root.is_dir() else []


def _recollect(label: str, folder: Path) -> str:
    return (f"эталон {label} собран другой версией — пересоберите его: "
            f"python scripts/golden_collect.py {label} --folder \"{folder}\" --kit <комплект> "
            "(docs/testing_baseline.md, «Пересборка эталона»)")


def _stale(manifest: dict) -> bool:
    """Эталон снят с прежних версий шаблона или алгоритмов."""
    versions_info = manifest.get("versions") or {}
    algorithms = versions_info.get("algorithms") or {}
    return (versions_info.get("template") != versions.TEMPLATE_VERSION
            or any(algorithms.get(book["doc_type"]) != versions.algorithm_version(book["doc_type"])
                   for book in manifest.get("books") or []))


def _kit_folder(manifest: dict) -> Path | None:
    """Папка комплекта `<шифр>_Изм<N>_<дата>` (манифест пишет её поля)."""
    kit = manifest.get("kit") or {}
    if not kit.get("code"):
        return None
    name = f"{kit['code']}_Изм{kit.get('revision', 0)}_{kit.get('kit_date') or ''}"
    for root in BOOK_FOLDERS:
        if not root.is_dir():
            continue
        matches = sorted(root.rglob(name))
        if matches:
            return matches[0]
    return None


def _latest_book(folder: Path, doc_type: str) -> Path | None:
    """Самая свежая книга типа: имя `<тип>_<YYYYmmdd_HHMMSS>.xlsx`."""
    best: tuple[str, Path] | None = None
    for path in folder.glob(f"{doc_type}_*.xlsx"):
        parts = path.stem.split("_")
        if len(parts) < 3:
            continue
        stamp = "_".join(parts[-2:])
        if best is None or stamp > best[0]:
            best = (stamp, path)
    return best[1] if best else None


def test_golden_matches_current_books():
    """Эталон совпадает с самой свежей книгой своего комплекта в `data/reports/kits`."""
    manifests = _manifests()
    if not manifests:
        pytest.skip("эталоны не собраны: python scripts/golden_collect.py")
    loaded = [(path, json.loads(path.read_text(encoding="utf-8"))) for path in manifests]
    fresh = [(path, data) for path, data in loaded if not _stale(data)]
    if not fresh:
        pytest.skip(_recollect(manifests[-1].parent.name, BOOK_FOLDERS[0]))

    checked, missing = 0, []
    for manifest_path, manifest in fresh:
        folder = _kit_folder(manifest)
        if folder is None:
            missing.append(f"{manifest_path.parent.name}: папки комплекта нет")
            continue
        for book in manifest.get("books") or []:
            found = _latest_book(folder, book["doc_type"])
            if found is None:
                missing.append(f"{folder.name}/{book['doc_type']}")
                continue
            result = compare.compare_books(str(manifest_path.parent / book["file"]), str(found))
            assert result["status"] == "equal", compare.describe(result)
            checked += 1
    if not checked:
        reason = "; ".join(missing) if missing else "в эталоне нет книг"
        pytest.skip(f"книг для сверки нет: {reason}")
