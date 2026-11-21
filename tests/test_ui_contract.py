"""Договор UI ↔ бэкенд: все вызовы из `app.js` есть в мосте, все id есть в `index.html`."""

from __future__ import annotations

import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP_JS = ROOT / "ui" / "js" / "app.js"
INDEX = ROOT / "ui" / "index.html"
BRIDGE = ROOT / "api" / "webview_api.py"

# id, которые создаются в JS в момент отрисовки (в index.html их нет).
DYNAMIC_IDS: set[str] = set()


def _bridge_methods() -> set[str]:
    text = BRIDGE.read_text(encoding="utf-8")
    return set(re.findall(r"^    def (\w+)\(", text, flags=re.MULTILINE))


def _used_api_methods() -> set[str]:
    text = APP_JS.read_text(encoding="utf-8")
    return set(re.findall(r"api\(\)\.(\w+)\(", text))


def _index_ids() -> set[str]:
    return set(re.findall(r'id="([\w-]+)"', INDEX.read_text(encoding="utf-8")))


def _used_ids() -> set[str]:
    text = APP_JS.read_text(encoding="utf-8")
    used = set(re.findall(r'\$\("([\w-]+)"\)', text))
    used |= set(re.findall(r'getElementById\("([\w-]+)"\)', text))
    return used


def test_every_api_call_exists_in_bridge():
    missing = _used_api_methods() - _bridge_methods()
    assert not missing, f"в app.js вызываются методы без реализации: {sorted(missing)}"


def test_every_static_id_exists_in_index():
    missing = _used_ids() - _index_ids() - DYNAMIC_IDS
    assert not missing, f"в app.js используются id без элемента в index.html: {sorted(missing)}"


def test_no_removed_buttons_left():
    """Кнопки «Отчет ВОР+СО», «Сформировать запросы» и «Сформировать комплект» удалены."""
    index = INDEX.read_text(encoding="utf-8")
    app = APP_JS.read_text(encoding="utf-8")
    assert 'id="btn-report"' not in index and 'id="btn-queries"' not in index
    assert 'id="btn-kit"' not in index
    assert "queriesModeDialog" not in app and "onBuildQueries" not in app
    assert "onBuildKit" not in app and "waitTasks" not in app
    assert "reconcile_report" not in app


def test_every_badge_status_has_color():
    """Каждому статусу, который рисуется бейджем, нужен фон (регресс «Обработан»)."""
    app = APP_JS.read_text(encoding="utf-8")
    block = re.search(r"const STATUS_LABELS = \{(.*?)\};", app, re.DOTALL)
    assert block, "в app.js нет STATUS_LABELS"
    statuses = re.findall(r"(\w+):", block.group(1))
    css = (ROOT / "ui" / "css" / "style.css").read_text(encoding="utf-8")
    missing = [name for name in statuses if f".badge.{name}" not in css]
    assert not missing, f"нет цвета для бейджей: {missing}"
    assert "PROCESSED" in statuses and ".badge.PROCESSED" in css
    # Статусы READY/NEEDS_MAPPING удалены из БД — правила для них не должны возвращаться.
    assert ".badge.READY" not in css and ".badge.NEEDS_MAPPING" not in css
