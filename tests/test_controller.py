"""API-слой (Этап 3.6) и остановка долгого поиска (Этап 3.7)."""

from __future__ import annotations

import time

import os

from api import controller
from api.controller import Controller
from core import database, documents_store, query_builder
from core.search.manager import SearchManager
from core.search.registrar import FileRegistrar
from core.search.tasks import TaskManager


def _make(tmp_path, delay=0.0):
    db = str(tmp_path / "t.db")

    def reader(path):
        if delay:
            time.sleep(delay)
        name = path.replace("\\", "/").split("/")[-1]
        return {
            "doc_code": f"CODE-{name}",
            "revision": "0",
            "revision_date": "2025-08-01",
            "stamp_status": "OK",
        }

    registrar = FileRegistrar(db, reader)
    tasks = TaskManager(db, saver=lambda document, connection: {"tables": 1, "rows": 1})
    return Controller(db, SearchManager(), tasks, registrar), db


def test_start_search_blocking_and_files(tmp_path):
    folder = tmp_path / "docs"
    folder.mkdir()
    for i in range(3):
        (folder / f"f{i}_ВОР.docx").write_bytes(bytes([i]))
    ctl, _ = _make(tmp_path)
    assert ctl.start_search([str(folder)], "*ВОР*", background_mode=False) == {"status": "started"}
    status = ctl.get_status()
    assert status["search"]["total_found"] == 3
    assert not status["search"]["running"]
    data = ctl.get_files()
    assert len(data["files"]) == 3
    assert {i["ui_status"] for i in data["found"]} == {"FOUND"}


def test_start_search_validation_and_double_start(tmp_path):
    ctl, _ = _make(tmp_path, delay=0.2)
    assert ctl.start_search([])["status"] == "error"
    folder = tmp_path / "docs"
    folder.mkdir()
    (folder / "a.docx").write_bytes(b"a")
    assert ctl.start_search(str(folder))["status"] == "started"
    assert ctl.start_search(str(folder))["status"] == "already_running"
    ctl.search.wait(10)


def test_process_selected_saves_files(tmp_path):
    folder = tmp_path / "docs"
    folder.mkdir()
    (folder / "a.docx").write_bytes(b"a")
    ctl, db = _make(tmp_path)
    ctl.start_search(str(folder), background_mode=False)
    ids = [f["id"] for f in ctl.get_files()["files"]]
    assert ctl.process_selected(ids) == {"status": "started", "queued": 1}
    assert ctl.tasks.wait(10)
    assert ctl.get_status()["tasks"]["processed"] == 1


def test_get_files_links_documents_to_kits(tmp_path):
    folder = tmp_path / "docs"
    folder.mkdir()
    (folder / "a.docx").write_bytes(b"a")
    ctl, db = _make(tmp_path)
    ctl.start_search(str(folder), background_mode=False)
    rows = ctl.get_files()["files"]
    assert rows and rows[0]["kit_id"]
    ctl.get_files()  # повторное чтение не должно создавать дубли комплектов
    connection = database.init_db(db)
    try:
        kits = connection.execute("SELECT COUNT(*) FROM kits").fetchone()[0]
        linked = connection.execute("SELECT COUNT(*) FROM files WHERE kit_id IS NOT NULL").fetchone()[0]
    finally:
        connection.close()
    assert kits == 1 and linked == 1


def test_get_files_returns_kits_and_reports(tmp_path):
    folder = tmp_path / "docs"
    folder.mkdir()
    (folder / "a.docx").write_bytes(b"a")
    ctl, db = _make(tmp_path)
    ctl.start_search(str(folder), background_mode=False)
    data = ctl.get_files()
    assert "kits" in data and "reports" in data
    assert data["kits"] and data["kits"][0]["files_count"] == 1
    assert data["reports"] == []


def test_open_and_delete_report(tmp_path):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        file_id = database.add_file(connection, "c" * 64, "/x/a.docx", "a.docx", {"doc_type": "ВОР"})
        book = tmp_path / "report.xlsx"
        book.write_bytes(b"book")
        report_id = documents_store.add_report(connection, "ВОР", [file_id], file_path=str(book))
    finally:
        connection.close()
    opened = []
    assert ctl.open_report(report_id, opener=opened.append)["status"] == "ok"
    assert opened == [str(book)]

    result = ctl.delete_report(report_id)
    assert result == {"status": "ok", "file_removed": True, "reverted": []}
    assert not book.exists()
    connection = database.init_db(db)
    try:
        assert documents_store.get_report(connection, report_id) is None
    finally:
        connection.close()


def test_delete_report_with_processing_data_reverts_documents(tmp_path):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        file_id = database.add_file(connection, "d" * 64, "/x/b.docx", "b.docx", {"doc_type": "ВОР"})
        documents_store.save_document_tables(connection, file_id, [{
            "table_no": 1, "headers": ["№ п/п"], "canonical_headers": ["NПП"],
            "rows": [{"row_index": 1, "row_no_original": "1", "cells": ["1"], "canonical": {"NПП": "1"}}],
        }])
        report_id = documents_store.add_report(connection, "ВОР", [file_id], file_path=None)
    finally:
        connection.close()

    result = ctl.delete_report(report_id, with_processing_data=True)
    assert result["status"] == "ok" and result["reverted"] == [file_id]
    connection = database.init_db(db)
    try:
        assert documents_store.load_tables(connection, file_id) == []
        assert database.get_file_by_id(connection, file_id)["status"] == "SAVED"
    finally:
        connection.close()


def test_open_report_without_file_returns_error(tmp_path):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        file_id = database.add_file(connection, "e" * 64, "/x/c.docx", "c.docx", {"doc_type": "ВОР"})
        report_id = documents_store.add_report(connection, "ВОР", [file_id], file_path=str(tmp_path / "none.xlsx"))
    finally:
        connection.close()
    assert ctl.open_report(report_id, opener=lambda path: None)["status"] == "error"


def test_open_document_data_can_skip_excel(tmp_path, monkeypatch):
    """«Сохранённые данные» при включённом просмотре: книга собирается без Excel."""
    from core import document_report

    book = str(tmp_path / "book.xlsx")
    monkeypatch.setattr(
        document_report, "build_document_report",
        lambda connection, file_id: {"status": "ok", "path": book, "tables": 1, "rows": 1},
    )
    ctl, _ = _make(tmp_path)
    opened = []
    result = ctl.open_document_data(1, opener=opened.append, open_file=False)
    assert result["status"] == "ok" and result["path"] == book
    assert opened == []
    ctl.open_document_data(1, opener=opened.append)
    assert opened == [book]


def test_open_document_data_wrapper_passes_viewer_mode(monkeypatch):
    calls = []

    class FakeController:
        def open_document_data(self, file_id, opener=None, applier=None, open_file=True):
            calls.append((file_id, open_file))
            return {"status": "ok"}

    monkeypatch.setattr(controller, "get_controller", lambda: FakeController())
    controller.open_document_data(3)
    controller.open_document_data(4, viewer_mode=True)
    assert calls == [(3, True), (4, False)]



def test_queries_mode_is_chosen_by_document_types(tmp_path, monkeypatch):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        vor = database.add_file(connection, "f" * 64, "/x/v.docx", "v.docx", {"doc_type": "ВОР"})
        spec = database.add_file(connection, "g" * 64, "/x/s.docx", "s.docx", {"doc_type": "СО"})
        only_vor = database.add_file(connection, "h" * 64, "/x/v2.docx", "v2.docx", {"doc_type": "ВОР"})
    finally:
        connection.close()
    seen = []

    def fake_build(ids, db_path, mode=None, **kwargs):
        seen.append(mode)
        return {"books": [{"path": "x.xlsx", "rows": 1}], "skipped": []}

    monkeypatch.setattr(controller.query_builder, "build_queries", fake_build)
    assert ctl.build_queries([vor, spec], opener=lambda path: None)["status"] == "ok"
    assert ctl.build_queries([only_vor], opener=lambda path: None)["status"] == "ok"
    assert seen == [query_builder.MODE_VOR_SO, query_builder.MODE_BY_TYPE]


def test_get_files_reports_data_counts(tmp_path):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        file_id = database.add_file(connection, "j" * 64, "/x/e.docx", "e.docx", {"doc_type": "ВОР"})
        documents_store.save_document_tables(connection, file_id, [{
            "table_no": 1, "headers": ["№ п/п"], "canonical_headers": ["NПП"],
            "rows": [{"row_index": index, "cells": [str(index)], "canonical": {}} for index in (1, 2, 3)],
        }])
    finally:
        connection.close()
    item = next(row for row in ctl.get_files()["files"] if row["id"] == file_id)
    assert item["has_data"] is True
    assert item["data_tables"] == 1 and item["data_rows"] == 3


def _add_with_csv(db, tmp_path, kit_code, name, doc_type):
    """Документ комплекта с данными таблиц в БД (как после «Сохранить»)."""
    connection = database.init_db(db)
    try:
        file_id = database.add_file(
            connection, f"{name}-{kit_code}", f"/x/{kit_code}/ИЗМ0/{name}", name,
            {"doc_code": f"{kit_code}.{doc_type}", "doc_type": doc_type, "revision": "0",
             "revision_date_source": "stamp", "stamp_date": "2026-09-17"},
        )
        documents_store.save_document_tables(connection, file_id, [{
            "table_no": 1,
            "headers": ["a", "b"],
            "canonical_headers": ["", ""],
            "rows": [{"row_index": 1, "cells": ["1", "2"], "canonical": {}}],
        }])
        return file_id
    finally:
        connection.close()


def _fake_book(path):
    """Минимальная книга Python-сборки: по ней `_plan_reports_ready` считает отчёт готовым."""
    import openpyxl

    book = openpyxl.Workbook()
    book.active.title = "Метаданные"
    book.create_sheet("Данные")
    book.create_sheet("Ошибки")
    book.save(path)
    book.close()


def _fake_kit_books(tmp_path, calls):
    def fake_build(groups, **kwargs):
        books = []
        for group in groups:
            calls.append(group["code"])
            folder = tmp_path / "books" / group["code"]
            folder.mkdir(parents=True, exist_ok=True)
            both = {"ВОР", "СО"} <= set(group["by_type"])
            names = ["ВОР", "СО", "ВОР+СО"] if both else list(group["by_type"])
            for name in names:
                path = folder / f"{name}.xlsx"
                _fake_book(path)
                books.append({
                    "doc_type": name, "path": str(path), "rows": 1,
                    "kit": {"code": group["code"], "revision": group["revision"],
                            "date": group["date"]},
                    "kit_id": group["kit_id"], "kit_folder": str(folder),
                })
        return books
    return fake_build


def test_build_reports_two_kits_and_skip_existing(tmp_path, monkeypatch):
    ctl, db = _make(tmp_path)
    first = _add_with_csv(db, tmp_path, "ЕСТ-ПМ-80825-Р-1-СДС", "vor1.docx", "ВОР")
    first_so = _add_with_csv(db, tmp_path, "ЕСТ-ПМ-80825-Р-1-СДС", "so1.docx", "СО")
    second = _add_with_csv(db, tmp_path, "ЕСТ-ПМ-80825-Р-1-СОУЭ", "vor2.docx", "ВОР")
    second_so = _add_with_csv(db, tmp_path, "ЕСТ-ПМ-80825-Р-1-СОУЭ", "so2.docx", "СО")

    calls: list[str] = []
    monkeypatch.setattr(controller.kit_report, "build_kit_reports",
                        _fake_kit_books(tmp_path, calls))

    result = ctl.build_reports([first, first_so, second, second_so])
    assert result["status"] == "ok"
    assert sorted(calls) == ["ЕСТ-ПМ-80825-Р-1-СДС", "ЕСТ-ПМ-80825-Р-1-СОУЭ"]
    assert len(result["report_ids"]) == 6

    connection = database.init_db(db)
    try:
        reports = documents_store.list_reports(connection)
        assert len(reports) == 6
        assert {report["report_type"] for report in reports} == {"ВОР", "СО", "ВОР+СО"}
        assert {row["status"] for row in database.list_files(connection)} == {"PROCESSED"}
    finally:
        connection.close()

    calls.clear()
    again = ctl.build_reports([first, first_so, second, second_so])
    assert again["status"] == "ok" and again.get("reused") is True
    assert again["skipped_existing"] == 2 and calls == []

    third = ctl.build_reports([first, first_so], force=True)
    assert calls and third["status"] == "ok" and not third.get("reused")

def test_build_reports_removes_previous_book(tmp_path, monkeypatch):
    """Пересборка отчёта удаляет прежнюю книгу: «бесхозных» файлов не остаётся.

    Книга каждый раз получает новое имя, а запись `reports` одна — прежний файл
    удаляется при регистрации (`replaced_books`).
    """
    ctl, db = _make(tmp_path)
    vor = _add_with_csv(db, tmp_path, "ЕСТ-ПМ-80825-Р-1-ГГ", "vor.docx", "ВОР")
    counter = {"run": 0}

    def fake_build(groups, **kwargs):
        counter["run"] += 1
        books = []
        for group in groups:
            folder = tmp_path / "books" / group["code"]
            folder.mkdir(parents=True, exist_ok=True)
            for name in sorted(group["by_type"]):
                path = folder / ("%s_%d.xlsx" % (name, counter["run"]))
                _fake_book(path)
                books.append({
                    "doc_type": name, "path": str(path), "rows": 1,
                    "kit": {"code": group["code"], "revision": group["revision"],
                            "date": group["date"]},
                    "kit_id": group["kit_id"], "kit_folder": str(folder),
                })
        return books

    monkeypatch.setattr(controller.kit_report, "build_kit_reports", fake_build)

    first = ctl.build_reports([vor])
    old_path = first["books"][0]["path"]
    assert os.path.isfile(old_path) and first["replaced_books"] == []

    second = ctl.build_reports([vor], force=True)
    new_path = second["books"][0]["path"]
    assert new_path != old_path and os.path.isfile(new_path)
    assert not os.path.exists(old_path)
    assert second["replaced_books"] == [old_path]

    connection = database.init_db(db)
    try:
        reports = documents_store.list_reports(connection)
        assert len(reports) == 1 and reports[0]["file_path"] == new_path
    finally:
        connection.close()



def test_build_reports_does_not_touch_excel(tmp_path, monkeypatch):
    """Excel в сборке не участвует: книги и сводную пишет Python."""
    ctl, db = _make(tmp_path)
    vor = _add_with_csv(db, tmp_path, "ЕСТ-ПМ-80825-Р-1-СДС", "vor.docx", "ВОР")
    so = _add_with_csv(db, tmp_path, "ЕСТ-ПМ-80825-Р-1-СДС", "so.docx", "СО")
    calls: list[str] = []
    monkeypatch.setattr(controller.kit_report, "build_kit_reports", _fake_kit_books(tmp_path, calls))

    def no_excel(*args, **kwargs):
        raise AssertionError("Excel в сборке отчётов не участвует")

    monkeypatch.setattr(controller.excel_refresh, "refresh_pivots", no_excel)
    monkeypatch.setattr(controller.excel_refresh, "refresh_merged_pivots", no_excel)
    monkeypatch.setattr(controller.excel_refresh, "refresh_books", no_excel)

    result = ctl.build_reports([vor, so])
    assert result["status"] == "ok" and len(result["report_ids"]) == 3
    assert "refresh" not in result
    assert calls == ["ЕСТ-ПМ-80825-Р-1-СДС"]


def test_build_reports_skips_types_without_algorithm(tmp_path, monkeypatch):
    """Тип без алгоритма (СВОР) в отчёты не попадает; у КЖ сборщик свой (`core.kzh`)."""
    ctl, db = _make(tmp_path)
    vor = _add_with_csv(db, tmp_path, "ЕСТ-ПМ-80825-Р-1-СДС", "vor.docx", "ВОР")
    svor = _add_with_csv(db, tmp_path, "ЕСТ-ПМ-80825-Р-1-СДС", "svor.docx", "СВОР")
    calls: list[str] = []
    monkeypatch.setattr(controller.kit_report, "build_kit_reports",
                        _fake_kit_books(tmp_path, calls))
    result = ctl.build_reports([vor, svor])
    assert result["status"] == "ok"
    connection = database.init_db(db)
    try:
        assert [r["report_type"] for r in documents_store.list_reports(connection)] == ["ВОР"]
    finally:
        connection.close()


def test_build_reports_records_versions(tmp_path, monkeypatch):
    """Версии алгоритма и шаблона попадают в `reports` (ТЗ п. 10.1–10.2)."""
    ctl, db = _make(tmp_path)
    vor = _add_with_csv(db, tmp_path, "ЕСТ-ПМ-80825-Р-1-СДС", "vor.docx", "ВОР")

    def fake_build(groups, **kwargs):
        books = []
        for group in groups:
            path = tmp_path / "books" / "ВОР.xlsx"
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_bytes(b"book")
            books.append({"doc_type": "ВОР", "path": str(path), "rows": 1,
                          "algorithm_version": "7", "template_version": "3",
                          "kit_id": group["kit_id"],
                          "kit": {"code": group["code"], "revision": group["revision"],
                                  "date": group["date"]}})
        return books

    monkeypatch.setattr(controller.kit_report, "build_kit_reports", fake_build)
    result = ctl.build_reports([vor])
    assert result["status"] == "ok"
    connection = database.init_db(db)
    try:
        report = documents_store.list_reports(connection)[0]
        assert (report["algorithm_version"], report["template_version"]) == ("7", "3")
    finally:
        connection.close()


def test_merge_reports_groups_by_type_and_keeps_source(tmp_path):
    ctl, db = _make(tmp_path)
    connection = database.init_db(db)
    try:
        ids = []
        for index, (kit, doc_type) in enumerate((
            ("ЕСТ-ПМ-80825-Р-1-СДС", "ВОР"), ("ЕСТ-ПМ-80825-Р-1-СОУЭ", "ВОР"),
            ("ЕСТ-ПМ-80825-Р-1-СДС", "СО"),
        )):
            file_id = database.add_file(connection, f"{kit}{doc_type}{index}",
                                        f"/x/{kit}/{doc_type}.docx", f"{doc_type}.docx",
                                        {"doc_type": doc_type})
            documents_store.save_document_tables(connection, file_id, [{
                "table_no": 1, "headers": ["Поз.", "Наименование"],
                "canonical_headers": ["NПП", "НаименованиеРабот"],
                "rows": [{"row_index": 1, "cells": ["1", "Работа"], "canonical": {"NПП": "1"}}],
            }])
            ids.append(documents_store.add_report(connection, doc_type, [file_id], file_path=None))
    finally:
        connection.close()

    opened: list[str] = []
    result = ctl.merge_reports(ids, opener=opened.append)
    assert result["status"] == "ok"
    assert {book["report_type"] for book in result["books"]} == {"ВОР", "СО"}
    assert len(opened) == len(result["books"])

    import openpyxl
    workbook = openpyxl.load_workbook(result["books"][0]["path"])
    assert workbook.sheetnames == ["Метаданные", "Данные", "Сводная", "Ошибки"]
    data = list(workbook["Данные"].iter_rows(values_only=True))
    assert data[0][0] == "Источник"
    assert len(data) == 3  # шапка + строки из двух комплектов
    meta = list(workbook["Метаданные"].iter_rows(values_only=True))
    assert len(meta) == 3  # шапка + два отчёта
    workbook.close()


def test_stop_long_search_keeps_partial_result(tmp_path):
    folder = tmp_path / "big"
    folder.mkdir()
    for i in range(40):
        (folder / f"f{i}.docx").write_bytes(bytes([i]))
    ctl, db = _make(tmp_path, delay=0.1)
    assert ctl.start_search(str(folder))["status"] == "started"
    time.sleep(1)
    assert ctl.stop_search() == {"status": "stopping"}
    assert ctl.search.wait(10)
    status = ctl.get_status()["search"]
    assert status["stopped"] and not status["running"]
    connection = database.init_db(db)
    try:
        saved = len(database.list_files(connection))
    finally:
        connection.close()
    assert 0 < saved < 40


def test_kit_report_plan_links_only_vor_and_so(tmp_path, monkeypatch):
    """План отчётов: ВОР+СО — только ВОР и СО, КЖ+СО — только КЖ и СО.

    `КЖ-ПОМ` появляется только при наличии справочника помещений: запись КЖ в
    источники попадает, а без `data/reference.db` отчёта в плане нет (иначе
    комплект с КЖ навсегда остался бы «не готов»).
    """
    monkeypatch.delenv("WORKAI_REFERENCE_DB", raising=False)
    ctl, db = _make(tmp_path)
    group = {
        "kit_id": 7,
        "by_type": {"ВОР": [], "СО": [], "КЖ": []},
        "ids_by_type": {"ВОР": [10], "СО": [11], "КЖ": [12]},
        "file_ids": [10, 11, 12],
    }
    plan = ctl._kit_report_plan(group)
    linked = next(item for item in plan if item["report_type"] == "ВОР+СО")
    assert linked["source_document_ids"] == [10, 11]
    cable_link = next(item for item in plan if item["report_type"] == "КЖ+СО")
    assert cable_link["source_document_ids"] == [11, 12]
    by_type = {item["report_type"]: item["source_document_ids"] for item in plan}
    assert by_type == {"ВОР": [10], "СО": [11], "КЖ": [12], "ВОР+СО": [10, 11],
                       "КЖ+СО": [11, 12]}

    database.init_ref(db, seed=False).close()
    by_type = {item["report_type"]: item["source_document_ids"]
               for item in ctl._kit_report_plan(group)}
    assert by_type["КЖ-ПОМ"] == [12]

