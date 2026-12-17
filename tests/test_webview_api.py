"""Мост PyWebView (Этап 4): `Api` делегирует в controller; ручное добавление."""

from __future__ import annotations

import os

from api import controller, webview_api
from api.controller import Controller
from api.webview_api import Api
from core.search.manager import SearchManager
from core.search.registrar import FileRegistrar
from core.search.tasks import TaskManager

UI_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "ui")


def _controller(tmp_path):
    db = str(tmp_path / "t.db")
    reader = lambda path: {  # noqa: E731
        "doc_code": "CODE-1", "revision": "0", "revision_date": "2025-08-01", "stamp_status": "OK",
    }
    return Controller(db, SearchManager(), TaskManager(db, saver=lambda *a: "x.csv"), FileRegistrar(db, reader))


def test_ping():
    assert Api().ping() == "pong"


def test_api_delegates_to_controller(monkeypatch):
    calls = []
    monkeypatch.setattr(controller, "get_status", lambda: calls.append("status") or {"ok": 1})
    monkeypatch.setattr(controller, "stop_search", lambda: calls.append("stop") or {"s": 1})
    monkeypatch.setattr(controller, "add_files", lambda paths: calls.append(("add", paths)) or {"added": 2})
    monkeypatch.setattr(controller, "process_selected",
                        lambda ids, force_ids=None, force=False:
                        calls.append(("save", ids, force_ids, force)) or {})
    api = Api()
    assert api.get_status() == {"ok": 1}
    assert api.stop_search() == {"s": 1}
    assert api.process_manual_add(["a", "b"]) == {"added": 2}
    api.process_selected([1, 2])
    api.process_selected([3], [7], True)
    assert calls == ["status", "stop", ("add", ["a", "b"]), ("save", [1, 2], None, False),
                     ("save", [3], [7], True)]


def test_bridge_passes_force_through_module_wrapper(monkeypatch):
    """Api -> модульная обёртка -> Controller.process_selected: `force` доходит."""
    calls = []

    class FakeController:
        def process_selected(self, file_ids, force_ids=None, force=False):
            calls.append((list(file_ids), force_ids, force))
            return {"status": "started", "queued": 1}

    monkeypatch.setattr(controller, "get_controller", lambda: FakeController())
    assert Api().process_selected([1, 2], [], True) == {"status": "started", "queued": 1}
    assert calls == [([1, 2], [], True)]


def test_module_wrapper_signature_matches_bridge_call():
    """Регресс этапа 5: мост зовёт модульную обёртку с тремя аргументами (`force`)."""
    import inspect

    assert list(inspect.signature(controller.process_selected).parameters) == [
        "file_ids", "force_ids", "force"
    ]
    assert list(inspect.signature(Api.process_selected).parameters) == [
        "self", "file_ids", "force_ids", "force"
    ]


def test_bridge_passes_drop_stale_and_reads_config(monkeypatch):
    """Мост передаёт `drop_stale`; без аргумента берёт настройку из конфига."""
    calls = []
    monkeypatch.setattr(controller, "build_reports",
                        lambda ids, force=False, drop_stale=False:
                        calls.append((list(ids), force, drop_stale)) or {"status": "ok"})
    monkeypatch.setattr(webview_api.config, "load_config",
                        lambda path=None: {"drop_stale_reports": True})
    api = Api()
    assert api.build_reports([1, 2], True) == {"status": "ok"}
    api.build_reports([3], False, False)
    assert calls == [([1, 2], True, True), ([3], False, False)]


def test_build_reports_signatures_keep_drop_stale():
    """Регресс: мост, модульная обёртка и Controller принимают `drop_stale`."""
    import inspect

    for func in (controller.build_reports, Api.build_reports):
        params = list(inspect.signature(func).parameters)
        assert params[-2:] == ["force", "drop_stale"]
    owner = list(inspect.signature(Controller.build_reports).parameters)
    assert owner[-2:] == ["force", "drop_stale"]


def test_open_viewer_delegates(monkeypatch):
    """Мост отдаёт путь окну просмотра, не трогая controller."""
    calls = []
    monkeypatch.setattr(webview_api.viewer, "open_viewer",
                        lambda path: calls.append(path) or {"status": "ok"})
    assert Api().open_viewer("C:/tmp/a.docx") == {"status": "ok"}
    assert calls == ["C:/tmp/a.docx"]


def test_open_document_data_viewer_mode_delegates(monkeypatch):
    """Мост передаёт `viewer_mode`, чтобы книга собиралась без запуска Excel."""
    calls = []
    monkeypatch.setattr(controller, "open_document_data",
                        lambda file_id, viewer_mode=False:
                        calls.append((file_id, viewer_mode)) or {"status": "ok"})
    api = Api()
    api.open_document_data(5)
    api.open_document_data(6, True)
    assert calls == [(5, False), (6, True)]




def test_dialogs_without_window(monkeypatch):
    monkeypatch.setattr(webview_api, "_first_window", lambda: None)
    import pytest

    pytest.importorskip("webview")
    assert Api().add_files_dialog() == []
    assert Api().choose_folder() == ""


def test_add_files_and_stat(tmp_path):
    ctl = _controller(tmp_path)
    first = tmp_path / "a.docx"
    first.write_bytes(b"abc")
    result = ctl.add_files([str(first), str(tmp_path / "missing.docx")])
    assert result["added"] == 1
    assert len(result["errors"]) == 1
    data = ctl.get_files()
    row = next(r for r in data["files"] if r["path"].endswith("a.docx"))
    assert row["size"] == 3
    assert row["file_mtime"] is not None
    # Окну из найденного нужны только file_id и ui_status (без путей и os.stat).
    found = data["found"][0]
    assert found["file_id"] == row["id"] and found["ui_status"] == "FOUND"
    assert set(found) == {"file_id", "ui_status"}


def test_hide_and_restore(tmp_path):
    ctl = _controller(tmp_path)
    first = tmp_path / "a.docx"
    first.write_bytes(b"abc")
    ctl.add_files([str(first)])
    file_id = ctl.get_files()["files"][0]["id"]
    assert ctl.hide_files([file_id, 9999]) == {"status": "ok", "changed": 1}
    assert ctl.get_files()["files"][0]["status"] == "HIDDEN"
    assert ctl.hide_files([file_id])["changed"] == 0
    assert ctl.restore_files([file_id])["changed"] == 1
    assert ctl.get_files()["files"][0]["status"] == "SAVED"
    assert ctl.restore_files([file_id])["changed"] == 0


def test_clear_database_removes_records(tmp_path):
    ctl = _controller(tmp_path)
    first = tmp_path / "a.docx"
    first.write_bytes(b"abc")
    ctl.add_files([str(first)])
    result = ctl.clear_database()
    assert result["status"] == "ok"
    assert result["records"] == 1
    assert "csv_deleted" not in result
    data = ctl.get_files()
    assert data["files"] == [] and data["found"] == []
    assert data["kits"] == [] and data["reports"] == []


def test_api_new_methods_delegate(monkeypatch):
    calls = []
    monkeypatch.setattr(controller, "hide_files", lambda ids: calls.append(("hide", ids)) or {})
    monkeypatch.setattr(controller, "restore_files", lambda ids: calls.append(("restore", ids)) or {})
    monkeypatch.setattr(controller, "clear_database", lambda: calls.append("clear") or {})
    api = Api()
    api.hide_files([1])
    api.restore_files([2])
    api.clear_database()
    assert calls == [("hide", [1]), ("restore", [2]), "clear"]


def test_ui_files_exist():
    names = ("index.html", os.path.join("css", "style.css"), os.path.join("js", "app.js"),
             "viewer.html", os.path.join("css", "viewer.css"), os.path.join("js", "viewer.js"))
    for name in names:
        assert os.path.isfile(os.path.join(UI_DIR, name))
