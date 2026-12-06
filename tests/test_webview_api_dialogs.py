"""Мост PyWebView: системные диалоги и выход из окна (этап 5 ТЗ).

Настоящий `webview` в тестах не нужен: модуль подменяется объектом с
`FileDialog` (новый API) или константами `*_DIALOG` (старый), окно — объектом с
`create_file_dialog` и `destroy`. Проверяются отмена диалога, путь строкой и
списком, выход из окна без запуска Excel/Word.
"""

from __future__ import annotations

import sys
from types import SimpleNamespace

from api import controller, viewer, webview_api
from api.webview_api import Api

NEW_API = SimpleNamespace(OPEN="open", SAVE="save", FOLDER="folder")


def _install(monkeypatch, result=None, *, old_api=False, windows=None):
    """Подменяет `webview`; возвращает вызовы диалога и само окно."""
    calls = []

    def create_file_dialog(*args, **kwargs):
        calls.append((args, kwargs))
        return result

    window = SimpleNamespace(create_file_dialog=create_file_dialog)
    fake = SimpleNamespace(windows=windows if windows is not None else [window])
    if old_api:
        fake.__dict__.update(OPEN_DIALOG="open", SAVE_DIALOG="save", FOLDER_DIALOG="folder")
    else:
        fake.__dict__["FileDialog"] = NEW_API
    monkeypatch.setitem(sys.modules, "webview", fake)
    return calls, window


def test_dialog_kind_supports_new_and_old_api():
    new = SimpleNamespace(FileDialog=NEW_API)
    assert webview_api._dialog_kind(new, "OPEN") == "open"
    old = SimpleNamespace(OPEN_DIALOG="open", SAVE_DIALOG="save", FOLDER_DIALOG="folder")
    assert webview_api._dialog_kind(old, "FOLDER") == "folder"


def test_first_window_returns_none_or_the_window(monkeypatch):
    monkeypatch.setitem(sys.modules, "webview", SimpleNamespace(windows=[]))
    assert webview_api._first_window() is None
    window = SimpleNamespace()
    monkeypatch.setitem(sys.modules, "webview", SimpleNamespace(windows=[window]))
    assert webview_api._first_window() is window


def test_add_files_dialog_returns_paths_and_handles_cancel(monkeypatch):
    calls, _ = _install(monkeypatch, ("C:/a.docx", "C:/b.docx"))
    assert Api().add_files_dialog() == ["C:/a.docx", "C:/b.docx"]
    assert calls[0][1] == {"allow_multiple": True, "file_types": webview_api.FILE_TYPES}

    _install(monkeypatch, None)
    assert Api().add_files_dialog() == []


def test_choose_folder_returns_first_path_or_empty(monkeypatch):
    calls, _ = _install(monkeypatch, ("C:/РД",))
    assert Api().choose_folder() == "C:/РД"
    assert calls[0][1] == {}
    _install(monkeypatch, None)
    assert Api().choose_folder() == ""


def test_choose_folder_uses_old_api_dialog_kind(monkeypatch):
    calls, _ = _install(monkeypatch, ("C:/РД",), old_api=True)
    assert Api().choose_folder() == "C:/РД"
    assert calls[0][0] == ("folder",)


def test_export_reference_uses_save_dialog(monkeypatch, tmp_path):
    target = str(tmp_path / "Справочник.xlsx")
    calls, _ = _install(monkeypatch, target)
    passed = []
    monkeypatch.setattr(controller, "export_reference",
                        lambda path: passed.append(path) or {"status": "ok", "path": path})
    assert Api().export_reference() == {"status": "ok", "path": target}
    assert passed == [target]
    assert calls[0][1]["save_filename"] == "Справочник помещений.xlsx"

    _install(monkeypatch, [target])  # диалог вернул список путей
    assert Api().export_reference() == {"status": "ok", "path": target}

    _install(monkeypatch, None)
    assert Api().export_reference() == {"status": "cancelled"}


def test_import_reference_uses_open_dialog(monkeypatch, tmp_path):
    source = str(tmp_path / "Справочник.xlsx")
    calls, _ = _install(monkeypatch, (source,))
    passed = []
    monkeypatch.setattr(controller, "import_reference",
                        lambda path: passed.append(path) or {"status": "ok"})
    assert Api().import_reference() == {"status": "ok"}
    assert passed == [source]
    assert calls[0][1]["file_types"] == ("Excel (*.xlsx)",)

    _install(monkeypatch, ())
    assert Api().import_reference() == {"status": "cancelled"}


def test_reference_dialogs_without_window(monkeypatch):
    monkeypatch.setattr(webview_api, "_first_window", lambda: None)
    assert Api().export_reference() == {"status": "cancelled"}
    assert Api().import_reference() == {"status": "cancelled"}


def test_exit_app_stops_work_and_closes_window(monkeypatch):
    stopped = []
    monkeypatch.setattr(controller, "stop_search", lambda: stopped.append("search"))
    monkeypatch.setattr(controller, "stop_tasks", lambda: stopped.append("tasks"))
    monkeypatch.setattr(viewer, "close_viewer", lambda: stopped.append("viewer"))
    window = SimpleNamespace(destroy=lambda: stopped.append("window"))
    monkeypatch.setitem(sys.modules, "webview", SimpleNamespace(windows=[window]))
    Api().exit_app()
    assert stopped == ["search", "tasks", "viewer", "window"]

    stopped.clear()
    monkeypatch.setitem(sys.modules, "webview", SimpleNamespace(windows=[]))
    Api().exit_app()
    assert stopped == ["search", "tasks", "viewer"]
