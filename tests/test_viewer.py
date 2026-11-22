"""Окно встроенного просмотра: позиция справа от главного и клампинг в экран."""

from __future__ import annotations

import pytest

from api import viewer


class FakeScreen:
    def __init__(self, x: int, y: int, width: int, height: int) -> None:
        self.x, self.y, self.width, self.height = x, y, width, height


class FakeWindow:
    x = 100
    y = 50
    width = 1200
    height = 800


class FakeWebview:
    def __init__(self, screens, windows=()) -> None:
        self.screens = screens
        self.windows = list(windows)


def _config(monkeypatch, geometry):
    monkeypatch.setattr(viewer.config, "load_config", lambda: {"viewer_geometry": geometry})


def test_geometry_defaults_right_of_main(monkeypatch):
    _config(monkeypatch, {})
    webview = FakeWebview([FakeScreen(0, 0, 1920, 1080)], [FakeWindow()])
    # 100 + 1200 + 8 = 1308 вылезает за экран: прижимается к правому краю.
    assert viewer._initial_geometry(webview) == (1292, 50, 620, 800)


def test_saved_geometry_restored(monkeypatch):
    _config(monkeypatch, {"x": 1400, "y": 60, "width": 640, "height": 720})
    webview = FakeWebview([FakeScreen(0, 0, 1920, 1080)], [FakeWindow()])
    assert viewer._initial_geometry(webview) == (1272, 60, 640, 720)


def test_offscreen_geometry_moves_into_screen(monkeypatch):
    _config(monkeypatch, {"x": -3000, "y": -50, "width": 620, "height": 800})
    webview = FakeWebview([FakeScreen(0, 0, 1920, 1080)], [FakeWindow()])
    assert viewer._initial_geometry(webview) == (0, 0, 620, 800)


def test_second_screen_is_used_for_saved_position(monkeypatch):
    _config(monkeypatch, {"x": 2000, "y": 100, "width": 620, "height": 800})
    screens = [FakeScreen(0, 0, 1920, 1080), FakeScreen(1920, 0, 1920, 1080)]
    webview = FakeWebview(screens, [FakeWindow()])
    assert viewer._initial_geometry(webview) == (2000, 100, 620, 800)


def test_without_screens_defaults(monkeypatch):
    _config(monkeypatch, {})
    webview = FakeWebview([], [FakeWindow()])
    assert viewer._initial_geometry(webview) == (1308, 50, 620, 800)


def test_open_viewer_checks_file(tmp_path):
    result = viewer.open_viewer(str(tmp_path / "нет.docx"))
    assert result["status"] == "error"
    assert "не найден" in result["message"]
    assert viewer.open_viewer("")["status"] == "error"


def test_viewer_api_passes_path(monkeypatch):
    calls = []
    monkeypatch.setattr(viewer.preview, "build_preview",
                        lambda path: calls.append(path) or {"status": "ok"})
    assert viewer.ViewerApi("C:/tmp/a.docx").load() == {"status": "ok"}
    assert calls == ["C:/tmp/a.docx"]


def test_viewer_api_returns_prepared_content(monkeypatch):
    def boom(path):
        raise AssertionError("содержимое уже готово, повторный разбор не нужен")

    monkeypatch.setattr(viewer.preview, "build_preview", boom)
    content = {"status": "ok", "kind": "docx", "html": "<p>текст</p>"}
    assert viewer.ViewerApi("C:/tmp/a.docx", content).load() is content


def test_open_viewer_returns_fallback_without_window(tmp_path, monkeypatch):
    legacy = tmp_path / "старый.doc"
    legacy.write_bytes(b"\xd0\xcf\x11\xe0")
    monkeypatch.setattr(viewer.preview, "build_preview",
                        lambda path: {"status": "error", "fallback": True, "message": "нет Word"})
    assert viewer.open_viewer(str(legacy)) == {"status": "error", "fallback": True, "message": "нет Word"}


def test_save_geometry_keeps_config_on_oserror(monkeypatch):
    def boom(_settings):
        raise OSError("диск занят")

    monkeypatch.setattr(viewer.config, "save_config", boom)
    viewer._save_geometry({"x": 1, "y": 2, "width": 320, "height": 240})


@pytest.mark.parametrize("geometry,expected", [
    ({"x": 1, "y": 2}, (620, 800)),
    ({"x": 1, "y": 2, "width": "a", "height": 3}, (620, 240)),
])
def test_broken_saved_geometry_ignored(monkeypatch, geometry, expected):
    _config(monkeypatch, geometry)
    webview = FakeWebview([FakeScreen(0, 0, 1920, 1080)], [FakeWindow()])
    assert viewer._initial_geometry(webview)[2:] == expected
