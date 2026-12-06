"""Golden-тесты (этап 8): книги эталона и пересборка из БД.

Эталон — `РД/_golden/<метка>/` (папка в `.gitignore`, поэтому проверка локальная):
книги ВОР/СО/ВОР+СО, `эталон.json` с происхождением и версиями и `данные.db` —
снимок БД. Тест копирует снимок во временную папку, собирает книги текущим кодом
(`query_builder.collect_kit_rows` + `build_kit_books`, без Excel) и сверяет их с
эталоном через `scripts/golden_compare.py`.

Сверяются листы, которые заполняет Python: `СписокВОР`/`СписокСО`,
`Справочники`, `ФайлBinary`, `ДанныеДокументов` и листы книги ВОР+СО
(`Связь_ВОР_СО`, `Пересечение`, `Только_в_СО`, `Только_в_ВОР`, `Ошибки`, `Сводная`).
Кэши запросов (`СписокФайлов`, `РабочаяДиректория`) без Excel не обновляются, их
сравнивать нельзя. `Сводная` с этапа 10 считается Python (`core/pivot.py`), поэтому
она тоже сверяется значениями. Порядок строк `Пересечение` в PQ
культуро-зависимый — этот лист сравнивается набором строк с кратностью.

Эталон бывает двух видов: query-книги стенда (`СписокВОР`…, `run_kit_check.py build`)
и продуктовые книги (`Метаданные | Данные | Сводная | Ошибки`). Этот тест сверяет
только query-книги; продуктовый эталон уходит в `skip` с командой пересбора
(продукт↔продукт сверяет `test_golden_compare`).

Расхождение версий шаблона или алгоритма — блокер: эталон надо пересобрать
(процедура — `docs/rework_plan.md`, этап 8).
"""

from __future__ import annotations

import datetime as dt
import importlib.util
import json
import shutil
from pathlib import Path

import openpyxl
import pytest

from core import database, pivot, query_builder, versions

ROOT = Path(__file__).resolve().parents[1]
GOLDEN_ROOT = ROOT / "РД" / "_golden"
MANIFEST_NAME = "эталон.json"
DATA_DB_NAME = "данные.db"
UNORDERED = ("Пересечение",)
# Листы продуктовой книги (`core/kit_report.py`): эталон с таким составом — не query-книги.
PRODUCT_SHEETS = ("Метаданные", "Данные", "Сводная", "Ошибки",
                  "Пересечение", "Только_в_СО", "Только_в_ВОР", "Сводка")


def _load(name: str):
    spec = importlib.util.spec_from_file_location(name, ROOT / "scripts" / f"{name}.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


compare = _load("golden_compare")
collect = _load("golden_collect")


def _manifests() -> list[Path]:
    return sorted(GOLDEN_ROOT.rglob(MANIFEST_NAME)) if GOLDEN_ROOT.is_dir() else []


def _book_types(doc_type: str) -> tuple[str, ...]:
    """Типы документов книги: у общей книги их два."""
    return (query_builder.VOR, query_builder.SPEC) if doc_type == versions.VOR_SO else (doc_type,)


def _expected_sheets(doc_type: str) -> list[str]:
    """Листы книги, которые заполняет Python."""
    if doc_type == versions.VOR_SO:
        return ([sheet for sheet, _ in query_builder.VOR_SO_RESULTS]
                + [query_builder.ERRORS_SHEET, pivot.SHEET])
    spec = query_builder.TEMPLATES[doc_type]
    names = (spec.get("sheet"), spec.get("ref_sheet"),
             query_builder.RESULT_SHEET, query_builder.DATA_SHEET)
    return [name for name in names if name]


def _stand_sheets(doc_type: str) -> list[str]:
    """Листы, которых нет в продуктовой книге: признак query-книги стенда."""
    return [name for name in _expected_sheets(doc_type) if name not in PRODUCT_SHEETS]


def _product_books(manifest_path: Path, books: list[dict]) -> list[str]:
    """Типы книг эталона без листов стенда: эталон собран из продуктовых книг."""
    product = []
    for book in books:
        path = manifest_path.parent / book["file"]
        if not path.is_file():
            continue
        workbook = openpyxl.load_workbook(path, read_only=True)
        try:
            names = workbook.sheetnames
        finally:
            workbook.close()
        if not set(names) & set(_stand_sheets(book["doc_type"])):
            product.append(book["doc_type"])
    return product


def _product_golden_message(manifest_path: Path, books: list[str]) -> str:
    return (f"эталон {manifest_path.parent.name} собран из продуктовых книг "
            f"({', '.join(books)}; листы Метаданные/Данные/Сводная/Ошибки), а test_golden "
            "сверяет query-книги стенда (СписокВОР, Справочники, ФайлBinary, "
            "ДанныеДокументов, Связь_ВОР_СО); продукт↔продукт сверяет test_golden_compare. "
            "Пересборка эталона из query-книг: python scripts/run_kit_check.py build <комплект> "
            "→ python scripts/golden_collect.py <метка> --folder data/_pq_work/<метка>/books "
            "--kit <подстрока> (docs/backlog.md, golden)")


def _label_time(label: str) -> dt.datetime | None:
    try:
        return dt.datetime.strptime(label, "%Y%m%d_%H%M%S")
    except ValueError:
        return None


def _recollect(manifest_path: Path, label: str) -> str:
    return (f"эталон {manifest_path.parent.name} собран другой версией — пересоберите его: "
            f"python scripts/golden_collect.py {label} --folder <папка книг> --kit <комплект> "
            f"(docs/rework_plan.md, этап 8)")


@pytest.mark.parametrize("manifest_path", _manifests() or [None],
                         ids=lambda path: path.parent.name if path else "нет-эталонов")
def test_golden_rebuild_matches(manifest_path, tmp_path):
    """Книги из снимка БД совпадают с эталоном по данным и порядку строк."""
    if manifest_path is None:
        pytest.skip("эталоны не собраны: python scripts/golden_collect.py "
                    "--folder <папка книг> --kit <комплект>")
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    label = str(manifest.get("label") or manifest_path.parent.name)

    stale = (manifest["versions"]["template"] != versions.TEMPLATE_VERSION
             or any(manifest["versions"]["algorithms"].get(book["doc_type"])
                    != versions.algorithm_version(book["doc_type"])
                    for book in manifest["books"]))
    if stale:
        # эталон снят с прежних версий алгоритмов: сравнение невозможно, нужна пересборка
        # (docs/backlog.md, «Golden 29.11»); тест не маскирует расхождение данных.
        pytest.skip(_recollect(manifest_path, label))

    product = _product_books(manifest_path, manifest["books"])
    if product:
        # эталон из продуктовых книг сверяет test_golden_compare; здесь были бы
        # «нет листа СписокВОР…», а не расхождение данных (docs/backlog.md, golden).
        pytest.skip(_product_golden_message(manifest_path, product))

    documents = [int(item["file_id"]) for item in manifest.get("documents") or []]
    if not documents:
        pytest.skip(f"эталон {manifest_path.parent.name} без документов: пересоберите его "
                    "с --db, когда комплект есть в БД")
    snapshot = manifest_path.parent / (manifest.get("data") or DATA_DB_NAME)
    if not snapshot.is_file():
        pytest.skip(f"эталон {manifest_path.parent.name}: нет снимка данных {snapshot.name}")

    work = tmp_path / DATA_DB_NAME
    shutil.copyfile(snapshot, work)
    connection = database.init_db(str(work))
    try:
        marks = ",".join("?" for _ in documents)
        hashes = {int(row["id"]): row["hash"]
                  for row in connection.execute(f"SELECT id, hash FROM files WHERE id IN ({marks})",
                                                documents)}
        groups, skipped = query_builder.collect_kit_rows(connection, documents)
    finally:
        connection.close()
    assert hashes == {int(item["file_id"]): item["hash"] for item in manifest["documents"]}, \
        "снимок данных эталона не совпадает с манифестом"
    assert skipped == [], "в снимке эталона нет данных документов: " + repr(skipped)
    assert groups, "в снимке эталона нет комплектов"

    for book in manifest["books"]:
        for doc_type in _book_types(book["doc_type"]):
            template = query_builder.TEMPLATES[doc_type]["path"]
            assert Path(template).is_file(), (f"нет шаблона {template} (xlsx в .gitignore): "
                                              f"без него эталон не проверить")
        if book["doc_type"] == versions.VOR_SO:
            template = query_builder.VOR_SO_TEMPLATE["path"]
            assert Path(template).is_file(), f"нет шаблона {template} (xlsx в .gitignore)"

    built = {book["doc_type"]: book for book in query_builder.build_kit_books(
        groups, out_dir=str(tmp_path / "books"), db_path=str(work),
        now=_label_time(label) or dt.datetime.now())}

    for book in manifest["books"]:
        doc_type = book["doc_type"]
        assert doc_type in built, f"книга {doc_type} не собралась"
        golden = manifest_path.parent / book["file"]
        assert golden.is_file(), f"нет книги эталона {golden}"
        sheets = _expected_sheets(doc_type)
        result = compare.compare_books(str(golden), built[doc_type]["path"], sheets, UNORDERED)
        assert result["status"] == "equal", f"{doc_type}: " + compare.describe(result)
        assert result["missing_sheets"] == [], \
            f"{doc_type}: нет листа в одной из книг — {result['missing_sheets']}"
        for sheet in sheets:
            expected = book["sheets"].get(sheet)
            built_rows = compare.row_count(built[doc_type]["path"], sheet)
            assert compare.row_count(str(golden), sheet) == expected, \
                f"{doc_type}/{sheet}: в эталоне {expected} строк"
            assert built_rows == expected, \
                f"{doc_type}/{sheet}: собрано {built_rows} строк вместо {expected}"


def _database(path: Path) -> Path:
    """Временная БД: комплект, документ ВОР и одна строка его таблицы."""
    connection = database.init_db(str(path))
    try:
        connection.execute(
            "INSERT INTO kits (id, code, revision, folder, kit_date) "
            "VALUES (1, 'ЕСТ-АПС', 1, 'РД/АПС', '2026-05-20')")
        connection.execute(
            "INSERT INTO files (id, hash, path, filename, status, doc_type, revision, "
            "revision_date, stamp_status, is_current, kit_id) "
            "VALUES (1, 'hash-1', 'РД/АПС/вор.docx', 'вор.docx', 'SAVED', 'ВОР', 1, "
            "'2026-05-20', 'ok', 0, 1)")
        connection.execute(
            "INSERT INTO document_tables (id, file_id, table_no, headers_json, canonical_headers_json) "
            "VALUES (1, 1, 1, '[\"Наименование\"]', '[\"Наименование\"]')")
        connection.execute(
            "INSERT INTO document_rows (id, table_id, row_index, cells_json, canonical_json, is_empty) "
            "VALUES (1, 1, 1, '[\"Кабель\"]', '[\"Кабель\"]', 0)")
        connection.commit()
    finally:
        connection.close()
    return path


def _books(folder: Path) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    for kind in ("ВОР", "СО", "ВОР+СО"):
        book = openpyxl.Workbook()
        sheet = book.active
        sheet.title = "Данные"
        sheet.append(["Шифр", "Строк"])
        sheet.append(["ЕСТ-АПС", 3])
        book.save(folder / f"{kind}_20260101_000000.xlsx")


def test_collect_writes_manifest_and_snapshot(tmp_path):
    """Сбор эталона с БД: манифест с документами и версиями, снимок для пересборки."""
    source = tmp_path / "books"
    _books(source / "ЕСТ-АПС_Изм1_2026-05-20")
    db = _database(tmp_path / "app.db")

    result = collect.collect("20260101_000000", folder=str(source),
                             target_root=str(tmp_path / "golden"), db_path=str(db))

    assert result["status"] == "ok" and not result["warning"]
    target = Path(result["target"])
    manifest = json.loads((target / MANIFEST_NAME).read_text(encoding="utf-8"))
    assert manifest["label"] == "20260101_000000"
    assert manifest["kit"]["code"] == "ЕСТ-АПС" and manifest["kit"]["revision"] == 1
    assert manifest["documents"] == [{"file_id": 1, "filename": "вор.docx", "hash": "hash-1"}]
    assert manifest["data"] == DATA_DB_NAME and (target / DATA_DB_NAME).is_file()
    assert {book["doc_type"] for book in manifest["books"]} == {"ВОР", "СО", "ВОР+СО"}
    assert all(book["sha256"] for book in manifest["books"])
    assert {book["doc_type"]: book["sheets"]["Данные"] for book in manifest["books"]} == \
        {"ВОР": 2, "СО": 2, "ВОР+СО": 2}
    assert manifest["versions"]["template"] == versions.TEMPLATE_VERSION
    assert manifest["versions"]["algorithms"] == versions.ALGORITHM_VERSIONS

    import sqlite3

    connection = sqlite3.connect(str(target / DATA_DB_NAME))
    try:
        assert connection.execute("SELECT COUNT(*) FROM document_rows").fetchone()[0] == 1
        assert connection.execute("SELECT hash FROM files WHERE id = 1").fetchone()[0] == "hash-1"
    finally:
        connection.close()


def test_collect_without_kit_writes_empty_documents(tmp_path):
    """Книги лежат без папки комплекта: манифест пишется, документы не определены."""
    source = tmp_path / "queries"
    _books(source)
    db = _database(tmp_path / "app.db")

    result = collect.collect("20260101_000000", folder=str(source),
                             target_root=str(tmp_path / "golden"), db_path=str(db))

    assert result["status"] == "ok"
    assert "не найден в БД" in result["warning"]
    manifest = json.loads((Path(result["target"]) / MANIFEST_NAME).read_text(encoding="utf-8"))
    assert manifest["kit"] is None
    assert manifest["documents"] == []
    assert manifest["data"] is None
    assert not (Path(result["target"]) / DATA_DB_NAME).exists()
