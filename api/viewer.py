"""Окно встроенного просмотра docx/xlsx (PyWebView).

Окно открывается справа от главного; положение и размеры хранятся в
`data/config.json` (`viewer_geometry`) и восстанавливаются при следующем
открытии. Второй экземпляр не создаётся: новое содержимое загружается в уже
открытое окно.
"""

from __future__ import annotations

import os
import threading
from typing import Any

from core import config, preview

UI_PATH = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "ui", "viewer.html"
)
DEFAULT_SIZE = (620, 800)
MIN_SIZE = (320, 240)
GAP = 8
DEFAULT_OFFSET = (100, 100)

_lock = threading.Lock()
_viewer: dict[str, Any] = {}


class ViewerApi:
    """Мост окна просмотра: JS просит содержимое текущего файла."""

    def __init__(self, path: str, content: dict[str, Any] | None = None) -> None:
        self.path = path
        self.content = content

    def load(self) -> dict[str, Any]:
        if self.content is None:
            self.content = preview.build_preview(self.path)
        return self.content


def open_viewer(path: str) -> dict[str, Any]:
    """Открывает окно просмотра или переиспользует уже открытое."""
    target = str(path or "")
    if not target or not os.path.isfile(target):
        return {"status": "error", "message": "Файл не найден: " + (target or "путь не указан")}
    target = os.path.abspath(target)

    # Содержимое готовим до открытия окна: старый `.doc` без Word сразу уходит
    # в Word (fallback), а окно не открывается зря.
    content = preview.build_preview(target)
    if content.get("fallback"):
        return content

    try:
        import webview
    except ImportError:
        return {"status": "error", "message": "PyWebView недоступен: окно просмотра не открыть"}

    with _lock:
        window = _viewer.get("window")
        api = _viewer.get("api")
        if window is not None and api is not None:
            api.path = target
            api.content = content
            try:
                window.title = _title(target)
                window.evaluate_js("loadContent()")
                return {"status": "ok", "reused": True}
            except Exception:  # noqa: BLE001 — окно могли закрыть до вызова
                _viewer.clear()
                try:
                    window.destroy()  # чтобы не оставить второе окно-сироту
                except Exception:  # noqa: BLE001
                    pass
        return _create(webview, target, content)


def close_viewer() -> None:
    """Закрывает окно просмотра (выход из приложения)."""
    with _lock:
        window = _viewer.pop("window", None)
        _viewer.pop("api", None)
    if window is not None:
        try:
            window.destroy()
        except Exception:  # noqa: BLE001 — окно уже закрыто
            pass


def _title(path: str) -> str:
    return "Просмотр — " + os.path.basename(path)


def _create(webview: Any, target: str, content: dict[str, Any]) -> dict[str, Any]:
    x, y, width, height = _initial_geometry(webview)
    api = ViewerApi(target, content)
    window = webview.create_window(
        title=_title(target),
        url=UI_PATH,
        js_api=api,
        x=x,
        y=y,
        width=width,
        height=height,
        min_size=MIN_SIZE,
        text_select=True,
    )
    if window is None:
        return {"status": "error", "message": "Окно просмотра не создано"}
    geometry = {"x": x, "y": y, "width": width, "height": height}

    def on_moved(left: int, top: int) -> None:
        geometry["x"], geometry["y"] = int(left), int(top)

    def on_resized(new_width: int, new_height: int) -> None:
        geometry["width"], geometry["height"] = int(new_width), int(new_height)

    def on_closing() -> None:
        _viewer.pop("window", None)
        _viewer.pop("api", None)
        _save_geometry(geometry)

    window.events.moved += on_moved
    window.events.resized += on_resized
    window.events.closing += on_closing
    _viewer["window"] = window
    _viewer["api"] = api
    return {"status": "ok", "path": target}


def _save_geometry(geometry: dict[str, int]) -> None:
    """Геометрия окна в конфиг; сбой записи не должен мешать закрытию."""
    try:
        config.save_config({"viewer_geometry": dict(geometry)})
    except OSError:
        pass


def _initial_geometry(webview: Any) -> tuple[int, int, int, int]:
    """Сохранённая геометрия или место справа от главного окна."""
    saved = config.load_config().get("viewer_geometry") or {}
    width = _opt_int(saved.get("width")) or DEFAULT_SIZE[0]
    height = _opt_int(saved.get("height")) or DEFAULT_SIZE[1]
    x = _opt_int(saved.get("x"))
    y = _opt_int(saved.get("y"))
    if x is None or y is None:
        window = _main_window(webview)
        if window is not None:
            try:
                x = int(window.x) + int(window.width) + GAP
                y = int(window.y)
            except Exception:  # noqa: BLE001 — главное окно могло быть не готово
                x, y = None, None
    return _clamp(webview, x, y, width, height)


def _opt_int(value: Any) -> int | None:
    """Число из конфига или None (мусор в файле не должен ломать открытие)."""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    return int(value)


def _main_window(webview: Any) -> Any:
    windows = getattr(webview, "windows", None) or []
    return windows[0] if windows else None


def _screens(webview: Any) -> list[Any]:
    try:
        return list(webview.screens or [])
    except Exception:  # noqa: BLE001 — список экранов не критичен
        return []


def _screen_for(screens: list[Any], x: int | None, y: int | None) -> Any:
    if x is not None and y is not None:
        for screen in screens:
            if (int(screen.x) <= int(x) < int(screen.x) + int(screen.width)
                    and int(screen.y) <= int(y) < int(screen.y) + int(screen.height)):
                return screen
    return screens[0]


def _clamp(webview: Any, x: Any, y: Any, width: int, height: int) -> tuple[int, int, int, int]:
    """Окно не должно вылезать за экран (после смены монитора или разрешения)."""
    screens = _screens(webview)
    if not screens:
        left = int(x) if x is not None else DEFAULT_OFFSET[0]
        top = int(y) if y is not None else DEFAULT_OFFSET[1]
        return left, top, int(width), int(height)
    screen = _screen_for(screens, x, y)
    width = max(MIN_SIZE[0], min(int(width), int(screen.width)))
    height = max(MIN_SIZE[1], min(int(height), int(screen.height)))
    left = int(screen.x) if x is None else int(x)
    top = int(screen.y) if y is None else int(y)
    left = max(int(screen.x), min(left, int(screen.x) + int(screen.width) - width - GAP))
    top = max(int(screen.y), min(top, int(screen.y) + int(screen.height) - height - GAP))
    return left, top, width, height
