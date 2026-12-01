"""Настройки приложения: переносимые — в `settings.json`, машинные — в профиле.

`settings.json` лежит в корне проекта и хранится в git: после `git pull` настройки
приложения и интерфейса приезжают вместе с кодом. Секрет AI и координаты окна
переносить между машинами нельзя, поэтому они живут отдельно — в
`%APPDATA%/workai/state.json` (папку меняет переменная `WORKAI_STATE_DIR`).
Пути внутри проекта (`root`, `directories`) в файле записаны относительно корня
клона, чтобы настройки работали в другом локальном репозитории.
"""

from __future__ import annotations

import json
import os
from typing import Any

from core.doc_types import KNOWN_DOC_TYPES

PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
# Переносимые настройки — в git; старый `data/config.json` — источник миграции.
SHARED_FILE = "settings.json"
LEGACY_FILE = os.path.join("data", "config.json")
# Машинные настройки: секрет и координаты окна на конкретном мониторе.
STATE_FILE = "state.json"
STATE_KEYS = ("ai_api_key", "deepseek_api_key", "viewer_geometry")

DEFAULTS: dict[str, Any] = {
    "directories": [],
    "root": "",
    "kits": [],
    "known_types": list(KNOWN_DOC_TYPES),
    "hide_unknown": False,
    "type_aliases": {},
    "search_by_type": False,
    "folder_filters": ["Изм", "Ред. формат"],
    "background_mode": True,
    "interval_minutes": 60,
    # «Форсировать обновление данных» (переработка, этап 5): «Сохранить» перечитывает
    # документы, «Сформировать отчеты» пересобирает готовые отчёты.
    "force_update": False,
    # «Удалять устаревшие отчёты»: при «Сформировать отчеты» удаляются записи и книги
    # отчётов, которые новый план уже не пересоберёт (раньше это делал только force).
    "drop_stale_reports": False,
    # Встроенный просмотр docx/xlsx в отдельном окне вместо Word и Excel.
    "use_viewer": False,
    # Положение и размеры окна просмотра: {x, y, width, height}.
    "viewer_geometry": {},
    "ui": {},
    # AI-модель: провайдер `ask` — Ask API (по умолчанию), `deepseek` — OpenAI-совместимый
    # `/chat/completions` (адрес `ai_base_url`, модель `ai_model`, уровень thinking
    # `ai_reasoning`; конфиг взят из Cline CLI). Ключи — в машинном слое или env.
    "use_ai": False,
    "ai_provider": "ask",
    "ai_base_url": "",
    "ai_model": "",
    "ai_reasoning": "",
    "ai_api_key": "",
    "deepseek_api_key": "",
}

AI_PROVIDERS = ("ask", "deepseek")
AI_PROVIDER_ALIASES = {"openai": "deepseek", "openai-compatible": "deepseek"}


def ai_provider(raw: Any) -> str:
    """Имя провайдера AI: `ask` (Ask API) или `deepseek` (OpenAI-совместимый)."""
    name = raw.strip().lower() if isinstance(raw, str) else ""
    name = AI_PROVIDER_ALIASES.get(name, name)
    return name if name in AI_PROVIDERS else "ask"


def _ai_key_source(data: dict[str, Any]) -> tuple[str, str, str]:
    """(провайдер, переменная окружения с ключом, ключ машинного слоя)."""
    name = ai_provider(data.get("ai_provider"))
    if name == "deepseek":
        return name, "DEEPSEEK_API_KEY", "deepseek_api_key"
    return name, "ASK_API_KEY", "ai_api_key"


def public_view(settings: dict[str, Any]) -> dict[str, Any]:
    """Настройки для окна: ключ AI наружу не отдаётся, только признаки «ключ есть»."""
    data = dict(settings)
    provider_name, env_name, state_key = _ai_key_source(data)
    data["ai_provider"] = provider_name
    data["ai_key_set"] = bool(os.environ.get(env_name) or data.get(state_key))
    data["ai_key_from_env"] = bool(os.environ.get(env_name))
    data.pop("ai_api_key", None)
    data.pop("deepseek_api_key", None)
    # Окну нужны пути файлов настроек: подсказка, где лежит ключ AI.
    data["settings_path"] = settings_path()
    data["state_path"] = state_path()
    return data


def _str_list(raw: Any) -> list[str]:
    """Список непустых уникальных строк (порядок сохраняется)."""
    result: list[str] = []
    if isinstance(raw, list):
        for item in raw:
            if isinstance(item, str) and item.strip() and item.strip() not in result:
                result.append(item.strip())
    return result


def _normalize_aliases(raw: Any, types: list[str]) -> dict[str, list[str]]:
    """Алиасы по известным типам: {тип: [алиас, ...]}; чужие типы отбрасываются."""
    result: dict[str, list[str]] = {}
    if isinstance(raw, dict):
        for name in types:
            aliases = [a for a in _str_list(raw.get(name)) if a.lower() != name.lower()]
            if aliases:
                result[name] = aliases
    return result


def search_words(settings: dict[str, Any]) -> list[str]:
    """Слова для отбора файлов по имени: типы и их алиасы (если включён поиск по типу).

    Пустой список означает «не фильтровать».
    """
    if not settings.get("search_by_type"):
        return []
    aliases = settings.get("type_aliases") or {}
    words: list[str] = []
    for name in settings.get("known_types") or []:
        for word in [name, *aliases.get(name, [])]:
            if word and word.lower() not in (w.lower() for w in words):
                words.append(word)
    return words


VIEWER_MIN_SIZE = (320, 240)
VIEWER_MAX_SIZE = (4000, 4000)
VIEWER_MAX_OFFSET = 10000


def _int_or_none(value: Any) -> int | None:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    return int(value)


def _normalize_viewer(raw: Any) -> dict[str, int]:
    """Геометрия окна просмотра: либо все четыре числа, либо пусто."""
    if not isinstance(raw, dict):
        return {}
    values: dict[str, int] = {}
    for key in ("x", "y", "width", "height"):
        value = _int_or_none(raw.get(key))
        if value is None:
            return {}
        values[key] = value
    values["x"] = max(-VIEWER_MAX_OFFSET, min(values["x"], VIEWER_MAX_OFFSET))
    values["y"] = max(-VIEWER_MAX_OFFSET, min(values["y"], VIEWER_MAX_OFFSET))
    values["width"] = max(VIEWER_MIN_SIZE[0], min(values["width"], VIEWER_MAX_SIZE[0]))
    values["height"] = max(VIEWER_MIN_SIZE[1], min(values["height"], VIEWER_MAX_SIZE[1]))
    return values


def _normalize_ui(raw: Any) -> dict[str, Any]:
    """Состояние основного окна: дерево, сортировка, фильтр, раскрытые группы."""
    ui: dict[str, Any] = {}
    if not isinstance(raw, dict):
        return ui
    sort = raw.get("sort")
    if isinstance(sort, dict) and isinstance(sort.get("key"), str) and sort.get("dir") in (1, -1):
        ui["sort"] = {"key": sort["key"], "dir": sort["dir"]}
    if isinstance(raw.get("filter"), str):
        ui["filter"] = raw["filter"]
    if isinstance(raw.get("expanded"), list):
        ui["expanded"] = [k for k in raw["expanded"] if isinstance(k, str)]
    return ui

def _normalize(raw: Any) -> dict[str, Any]:
    data = dict(DEFAULTS)
    data["known_types"] = list(KNOWN_DOC_TYPES)
    data["folder_filters"] = list(DEFAULTS["folder_filters"])
    if not isinstance(raw, dict):
        return data
    dirs = raw.get("directories")
    if isinstance(dirs, list):
        seen: list[str] = []
        for item in dirs:
            if isinstance(item, str) and item and item not in seen:
                seen.append(item)
        data["directories"] = seen
    if isinstance(raw.get("root"), str):
        data["root"] = raw["root"].strip()
    data["kits"] = _str_list(raw.get("kits"))
    if isinstance(raw.get("known_types"), list):
        data["known_types"] = _str_list(raw["known_types"])
    if isinstance(raw.get("hide_unknown"), bool):
        data["hide_unknown"] = raw["hide_unknown"]
    data["type_aliases"] = _normalize_aliases(raw.get("type_aliases"), data["known_types"])
    if isinstance(raw.get("search_by_type"), bool):
        data["search_by_type"] = raw["search_by_type"]
    if isinstance(raw.get("folder_filters"), list):
        data["folder_filters"] = _str_list(raw["folder_filters"])
    if isinstance(raw.get("background_mode"), bool):
        data["background_mode"] = raw["background_mode"]
    if isinstance(raw.get("force_update"), bool):
        data["force_update"] = raw["force_update"]
    if isinstance(raw.get("drop_stale_reports"), bool):
        data["drop_stale_reports"] = raw["drop_stale_reports"]
    if isinstance(raw.get("use_viewer"), bool):
        data["use_viewer"] = raw["use_viewer"]
    data["viewer_geometry"] = _normalize_viewer(raw.get("viewer_geometry"))
    try:
        minutes = int(raw.get("interval_minutes", DEFAULTS["interval_minutes"]))
    except (TypeError, ValueError):
        minutes = DEFAULTS["interval_minutes"]
    data["interval_minutes"] = max(1, min(minutes, 24 * 60))
    data["ui"] = _normalize_ui(raw.get("ui"))
    if isinstance(raw.get("use_ai"), bool):
        data["use_ai"] = raw["use_ai"]
    if isinstance(raw.get("ai_api_key"), str):
        data["ai_api_key"] = raw["ai_api_key"].strip()
    if isinstance(raw.get("deepseek_api_key"), str):
        data["deepseek_api_key"] = raw["deepseek_api_key"].strip()
    if isinstance(raw.get("ai_model"), str):
        data["ai_model"] = raw["ai_model"].strip()
    data["ai_provider"] = ai_provider(raw.get("ai_provider"))
    if isinstance(raw.get("ai_base_url"), str):
        data["ai_base_url"] = raw["ai_base_url"].strip()
    if isinstance(raw.get("ai_reasoning"), str):
        data["ai_reasoning"] = raw["ai_reasoning"].strip()
    return data


def settings_path() -> str:
    """Переносимые настройки: `settings.json` в корне проекта (отслеживается git)."""
    return os.path.join(PROJECT_ROOT, SHARED_FILE)


def legacy_path() -> str:
    """Прежнее место настроек — `data/config.json` (`data/` в `.gitignore`)."""
    return os.path.join(PROJECT_ROOT, LEGACY_FILE)


def state_dir() -> str:
    """Папка машинных настроек: `WORKAI_STATE_DIR` или `%APPDATA%/workai`."""
    override = os.environ.get("WORKAI_STATE_DIR")
    if override:
        return override
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    return os.path.join(base, "workai")


def state_path() -> str:
    """Машинные настройки (ключ AI, геометрия окна) — вне репозитория."""
    return os.path.join(state_dir(), STATE_FILE)


def _is_absolute(path: str) -> bool:
    return bool(path) and (os.path.isabs(path) or (len(path) > 1 and path[1] == ":"))


def _absolute(path: str) -> str:
    """Путь из файла: относительный считается от корня проекта (другой клон)."""
    if not path or _is_absolute(path):
        return path
    return os.path.normpath(os.path.join(PROJECT_ROOT, path))


def _relative(path: str) -> str:
    """Путь внутри проекта — относительно корня клона; чужой остаётся абсолютным."""
    if not path or not _is_absolute(path):
        return path
    try:
        rel = os.path.relpath(path, PROJECT_ROOT)
    except ValueError:  # другой диск
        return path
    if rel == os.curdir or rel == os.pardir or rel.startswith(os.pardir + os.sep):
        return path
    return rel


def _absolutize(data: dict[str, Any]) -> dict[str, Any]:
    """Пути наружу — абсолютные: окно и скрипты работают с файловой системой."""
    data = dict(data)
    data["root"] = _absolute(data.get("root") or "")
    data["directories"] = [_absolute(p) for p in data.get("directories") or []]
    return data


def _read(path: str) -> dict[str, Any]:
    """Содержимое файла настроек; битый или отсутствующий файл — пустой словарь."""
    try:
        with open(path, encoding="utf-8") as handle:
            raw = json.load(handle)
    except (OSError, ValueError):
        return {}
    return raw if isinstance(raw, dict) else {}


def _write(path: str, data: dict[str, Any]) -> None:
    """Атомарная запись с переводом строки в конце: дифф в git не «дёргается». """
    folder = os.path.dirname(path)
    if folder:
        os.makedirs(folder, exist_ok=True)
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2)
        handle.write("\n")
    os.replace(tmp, path)


def _shared(data: dict[str, Any]) -> dict[str, Any]:
    """Переносимая часть в порядке `DEFAULTS`; пути — относительно корня клона."""
    shared: dict[str, Any] = {}
    for key in DEFAULTS:
        if key in STATE_KEYS:
            continue
        shared[key] = data.get(key, DEFAULTS[key])
    shared["root"] = _relative(shared.get("root") or "")
    directories = shared.get("directories")
    if isinstance(directories, list):
        shared["directories"] = [_relative(p) for p in directories if isinstance(p, str)]
    return shared


def _store(data: dict[str, Any]) -> None:
    """Пишет оба слоя: `settings.json` (git) и `state.json` (профиль машины)."""
    _write(settings_path(), _shared(data))
    _write(state_path(), {key: data.get(key, DEFAULTS[key]) for key in STATE_KEYS})


def migrate_legacy() -> bool:
    """Разовый перенос `data/config.json` в `settings.json` + `state.json`."""
    if os.path.exists(settings_path()):
        return False
    legacy = legacy_path()
    if not os.path.exists(legacy):
        return False
    _store(_normalize(_read(legacy)))
    return True


def load_config(path: str | None = None) -> dict[str, Any]:
    """Читает настройки; при отсутствии или порче файла — значения по умолчанию.

    Явный `path` — один файл (тесты и утилиты). Без пути: миграция старого конфига,
    затем переносимые настройки проекта и поверх них машинный слой.
    """
    if path is not None:
        return _normalize(_read(path))
    migrate_legacy()
    data = _read(settings_path())
    state = _read(state_path())
    for key in STATE_KEYS:
        if key in state:
            data[key] = state[key]
    return _absolutize(_normalize(data))


def save_config(settings: dict[str, Any], path: str | None = None) -> dict[str, Any]:
    """Сохраняет настройки (только известные ключи) и возвращает записанное.

    Без явного `path` настройки делятся на два слоя: `settings.json` в git и
    `state.json` в профиле машины; пути наружу возвращаются абсолютными.
    """
    if path is not None:
        merged = _normalize(_read(path))
        if isinstance(settings, dict):
            merged.update({k: v for k, v in settings.items() if k in DEFAULTS})
        data = _normalize(merged)
        _write(path, data)
        return data
    migrate_legacy()
    # Частичное обновление: ключи, которых нет в `settings`, сохраняют прежнее значение.
    merged = _normalize(_read(settings_path()))
    state = _read(state_path())
    for key in STATE_KEYS:
        if key in state:
            merged[key] = state[key]
    if isinstance(settings, dict):
        merged.update({k: v for k, v in settings.items() if k in DEFAULTS})
    data = _normalize(merged)
    _store(data)
    return _absolutize(data)
