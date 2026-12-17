"""Договор UI ↔ бэкенд: все вызовы из `app.js` есть в мосте, все id есть в `index.html`."""

from __future__ import annotations

import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP_JS = ROOT / "ui" / "js" / "app.js"
INDEX = ROOT / "ui" / "index.html"
BRIDGE = ROOT / "api" / "webview_api.py"
VIEWER_JS = ROOT / "ui" / "js" / "viewer.js"
VIEWER_HTML = ROOT / "ui" / "viewer.html"
VIEWER_PY = ROOT / "api" / "viewer.py"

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


def test_viewer_api_calls_exist():
    """Вызовы из `viewer.js` есть в мосте окна просмотра (`api/viewer.py`)."""
    text = VIEWER_PY.read_text(encoding="utf-8")
    methods = set(re.findall(r"^    def (\w+)\(", text, flags=re.MULTILINE))
    used = set(re.findall(r"api\(\)\.(\w+)\(", VIEWER_JS.read_text(encoding="utf-8")))
    assert used == {"load"}
    assert not used - methods, f"в viewer.js вызываются методы без реализации: {sorted(used - methods)}"


def test_viewer_static_ids_exist():
    js = VIEWER_JS.read_text(encoding="utf-8")
    html = VIEWER_HTML.read_text(encoding="utf-8")
    used = set(re.findall(r'\$\("([\w-]+)"\)', js))
    ids = set(re.findall(r'id="([\w-]+)"', html))
    assert used, "viewer.js не обращается к элементам по id"
    assert not used - ids, f"в viewer.js используются id без элемента в viewer.html: {sorted(used - ids)}"


def test_viewer_checkbox_wired():
    """Чек-бокс встроенного просмотра есть в настройках и используется в app.js."""
    assert 'id="chk-use-viewer"' in INDEX.read_text(encoding="utf-8")
    app = APP_JS.read_text(encoding="utf-8")
    assert "use_viewer" in app and "open_viewer" in app


def test_select_scope_actual_wired():
    """Настройка «Только актуальные» есть в окне области «Выделить все» и работает в app.js."""
    assert 'id="chk-scope-actual"' in INDEX.read_text(encoding="utf-8")
    app = APP_JS.read_text(encoding="utf-8")
    assert "actualOnly" in app and 'chk-scope-actual' in app


def test_polling_does_not_overlap():
    """Опрос статуса не накладывается сам на себя (сетевой диск → MemoryError в pywebview)."""
    app = APP_JS.read_text(encoding="utf-8")
    assert "pollBusy" in app
    assert "if (state.pollBusy) return;" in app
    assert "state.pollBusy = true;" in app and "state.pollBusy = false;" in app


def test_ambiguous_versions_note_explains_effect():
    """Предупреждение «одна версия в нескольких файлах» — по типу, с последствиями для книг."""
    app = APP_JS.read_text(encoding="utf-8")
    assert "function ambiguousNotes(" in app and "AMBIGUOUS_TEXT" in app
    assert '"КЖ":' in app
    assert app.count("Файлы не отбрасываются") >= 2

