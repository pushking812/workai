"""Справочник заголовков: канонические имена, синонимы и игнорируемые заголовки.

Источник истины — `dictionary.json` в корне проекта (в git, рядом с
`settings.json`): данные документа живут в `data/app.db` и пересобираются с нуля,
а ручные правки словаря — нет, поэтому в БД они не хранятся.

Базовый набор (`database.SEED_SYNONYMS`, `KZH_SYNONYMS`, `SO_SYNONYMS`) остаётся
в коде и при загрузке дополняет файл: ключ, которого нет в файле и нет в
`removed`, добавляется к своему имени. Удалённый пользователем базовый ключ
попадает в `removed` и при следующей загрузке не возвращается (прежние миграции
словаря `migrate_synonyms_v*` больше не нужны — их роль играет это слияние).

Формат файла::

    {
      "version": 1,
      "canonical": {"NПП": {"synonyms": {"nпп": "nпп"}, "user_created": true}},
      "ignored": {"замечания": "Замечания"},
      "removed": []
    }

Ключ синонима — `database.synonym_key` (нормализация и casefold), значение —
исходное написание для показа в окне. Своё имя всегда входит в свои синонимы:
по нему работает точный поиск заголовка.
"""

from __future__ import annotations

import json
import os
from typing import Any

from rapidfuzz import fuzz, process

from core import config, database

FILE_NAME = "dictionary.json"
# Переопределение пути — для тестов и нестандартных установок.
PATH_ENV = "WORKAI_DICTIONARY"
FILE_VERSION = 1

# Кэш по пути и времени изменения файла: правку из окна видно без перезапуска.
_CACHE: dict[str, tuple[int, dict[str, Any]]] = {}


class DictionaryError(Exception):
    pass


# --- файл --------------------------------------------------------------------


def dictionary_path(path: str | None = None) -> str:
    """Путь к словарю: аргумент, переменная окружения или корень проекта."""
    if path:
        return os.path.abspath(path)
    override = os.environ.get(PATH_ENV)
    if override:
        return os.path.abspath(override)
    return os.path.join(config.PROJECT_ROOT, FILE_NAME)


def _empty() -> dict[str, Any]:
    return {"version": FILE_VERSION, "canonical": {}, "ignored": {}, "removed": []}


def _clean(name: object) -> str:
    return " ".join(str(name or "").split())


def _read(path: str) -> dict[str, Any] | None:
    if not os.path.exists(path):
        return None
    try:
        with open(path, encoding="utf-8") as handle:
            raw = json.load(handle)
    except (OSError, ValueError):
        return None
    data = _empty()
    if not isinstance(raw, dict):
        return data
    canonical = raw.get("canonical")
    if isinstance(canonical, dict):
        for name, entry in canonical.items():
            synonyms = entry.get("synonyms") if isinstance(entry, dict) else None
            if not name or not isinstance(synonyms, dict) or not synonyms:
                continue
            data["canonical"][str(name)] = {
                "synonyms": {str(key): str(text) for key, text in synonyms.items()},
                "user_created": bool(entry.get("user_created")),
            }
    ignored = raw.get("ignored")
    if isinstance(ignored, dict):
        data["ignored"] = {str(key): str(text) for key, text in ignored.items()}
    removed = raw.get("removed")
    if isinstance(removed, list):
        data["removed"] = [str(key) for key in removed]
    return data


def _write(path: str, data: dict[str, Any]) -> None:
    data["version"] = FILE_VERSION
    data["removed"] = sorted({key for key in data["removed"] if key})
    parent = os.path.dirname(os.path.abspath(path))
    if parent:
        os.makedirs(parent, exist_ok=True)
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(data, handle, ensure_ascii=False, indent=2, sort_keys=True)
        handle.write("\n")
    reset_cache()


def reset_cache() -> None:
    _CACHE.clear()


def _seed_entries() -> list[tuple[str, str]]:
    """Пары «каноническое имя — написание» из базового набора в коде."""
    pairs: list[tuple[str, str]] = []
    for source in (database.SEED_SYNONYMS, database.KZH_SYNONYMS, database.SO_SYNONYMS):
        for canonical, synonyms in source.items():
            for text in (canonical, *synonyms):
                pairs.append((canonical, text))
    return pairs


def _seed_keys() -> set[str]:
    return {database.synonym_key(text) for _canonical, text in _seed_entries()}


def _owner(data: dict[str, Any], key: str) -> str | None:
    """Каноническое имя, которому принадлежит ключ синонима."""
    for name, entry in data["canonical"].items():
        if key in entry["synonyms"]:
            return name
    return None


def _merge_seed(data: dict[str, Any]) -> bool:
    """Дополняет словарь базовым набором: новые ключи, кроме удалённых вручную."""
    removed = set(data["removed"])
    changed = False
    for canonical, text in _seed_entries():
        key = database.synonym_key(text)
        if not key or key in removed or _owner(data, key):
            continue
        entry = data["canonical"].setdefault(canonical,
                                             {"synonyms": {}, "user_created": False})
        entry["synonyms"][key] = _clean(text) or text
        changed = True
    return changed


def load(path: str | None = None) -> dict[str, Any]:
    """Словарь из файла; при первом запуске файл создаётся из базового набора."""
    target = dictionary_path(path)
    missing = not os.path.exists(target)
    data = _read(target) or _empty()
    changed = _merge_seed(data)
    if missing or changed:
        _write(target, data)
    return data


def current(path: str | None = None) -> dict[str, Any]:
    """Словарь с кэшем по времени изменения файла."""
    target = dictionary_path(path)
    try:
        stamp = os.stat(target).st_mtime_ns
    except OSError:
        return load(target)
    cached = _CACHE.get(target)
    if cached is not None and cached[0] == stamp:
        return cached[1]
    data = load(target)
    try:
        stamp = os.stat(target).st_mtime_ns
    except OSError:
        stamp = 0
    _CACHE[target] = (stamp, data)
    return data


def save(data: dict[str, Any], path: str | None = None) -> None:
    _write(dictionary_path(path), data)


def _with_key(data: dict[str, Any], key: str) -> None:
    """Ключ перестаёт быть удалённым: пользователь снова им пользуется."""
    data["removed"] = [item for item in data["removed"] if item != key]


# --- чтение ------------------------------------------------------------------


def list_dictionary(data: dict[str, Any] | None = None,
                    path: str | None = None) -> dict[str, Any]:
    """{"canonical": [{name, user_created, synonyms: [ключ], labels}], "ignored": [...]}."""
    data = data if data is not None else current(path)
    canonical: list[dict[str, Any]] = []
    for name, entry in data["canonical"].items():
        name_key = database.synonym_key(name)
        shown = {key: text for key, text in entry["synonyms"].items() if key != name_key}
        canonical.append({
            "name": name,
            "user_created": entry["user_created"],
            "synonyms": list(shown),
            "labels": shown,
        })
    canonical.sort(key=lambda item: item["name"].casefold())
    ignored = [{"key": key, "raw": text}
               for key, text in sorted(data["ignored"].items(),
                                       key=lambda pair: str(pair[1]).casefold())]
    return {"canonical": canonical, "ignored": ignored}


def user_roles(data: dict[str, Any] | None = None, path: str | None = None) -> list[str]:
    """Канонические имена, заведённые пользователем (их нет в шаблоне книги)."""
    data = data if data is not None else current(path)
    return [name for name, entry in data["canonical"].items() if entry["user_created"]]


def ignored_keys(data: dict[str, Any] | None = None, path: str | None = None) -> set[str]:
    data = data if data is not None else current(path)
    return set(data["ignored"])


def canonical_for(text: object, data: dict[str, Any] | None = None,
                  path: str | None = None) -> str | None:
    """Каноническое имя для заголовка (сырой или нормализованный текст)."""
    key = database.synonym_key(text)
    if not key:
        return None
    data = data if data is not None else current(path)
    return _owner(data, key)


def suggest(header: str, allowed: list[str] | None = None, limit: int = 3,
            data: dict[str, Any] | None = None, path: str | None = None) -> list[dict[str, Any]]:
    """Лучшие кандидаты (разные канонические имена) с оценкой схожести."""
    key = database.synonym_key(header)
    if not key:
        return []
    data = data if data is not None else current(path)
    rows = [(synonym, name) for name, entry in data["canonical"].items()
            for synonym in entry["synonyms"]
            if allowed is None or name in allowed]
    if not rows:
        return []
    found = process.extract(key, [synonym for synonym, _name in rows],
                            scorer=fuzz.token_sort_ratio, limit=len(rows))
    result: dict[str, float] = {}
    for _text, score, index in found:
        result.setdefault(rows[index][1], round(float(score), 1))
        if len(result) >= limit:
            break
    return [{"canonical": name, "score": score} for name, score in result.items()]


# --- правка ------------------------------------------------------------------


def add_canonical(name: str, path: str | None = None) -> str:
    """Новое каноническое имя (само имя становится синонимом)."""
    name = _clean(name)
    if not name:
        raise DictionaryError("Пустое имя")
    data = load(path)
    if name in data["canonical"]:
        raise DictionaryError(f"Каноническое имя «{name}» уже есть")
    key = database.synonym_key(name)
    owner = _owner(data, key) if key else None
    if owner:
        raise DictionaryError(f"«{name}» уже синоним имени «{owner}»")
    data["canonical"][name] = {"synonyms": {key: name}, "user_created": True}
    _with_key(data, key)
    save(data, path)
    return name


def set_alias(canonical: str, text: str, path: str | None = None) -> None:
    """Назначает синоним имени; если он был у другого имени — переносит."""
    key = database.synonym_key(text)
    if not key:
        raise DictionaryError("Пустой синоним")
    data = load(path)
    entry = data["canonical"].get(canonical)
    if entry is None:
        raise DictionaryError(f"Нет канонического имени «{canonical}»")
    owner = _owner(data, key)
    if owner and owner != canonical:
        data["canonical"][owner]["synonyms"].pop(key, None)
    entry["synonyms"][key] = _clean(text) or text
    # Назначенный заголовок больше не игнорируется.
    data["ignored"].pop(key, None)
    _with_key(data, key)
    save(data, path)


def remove_alias(key: str, path: str | None = None) -> None:
    """Удаляет синоним. Последний синоним имени не удаляется (имя пропало бы)."""
    data = load(path)
    owner = _owner(data, key)
    if owner is None:
        return
    entry = data["canonical"][owner]
    if len(entry["synonyms"]) <= 1:
        raise DictionaryError("Это последний синоним имени: удалите имя целиком")
    entry["synonyms"].pop(key, None)
    # Ключ из базового набора запоминаем: слияние не должно вернуть его обратно.
    if key in _seed_keys() and key not in data["removed"]:
        data["removed"].append(key)
    save(data, path)


def rename_alias(key: str, canonical: str, text: str, path: str | None = None) -> None:
    """Меняет написание синонима: новый добавляется раньше, чем удаляется старый."""
    new_key = database.synonym_key(text)
    set_alias(canonical, text, path)
    if new_key and new_key != key:
        remove_alias(key, path)


def ignore_header(text: str, path: str | None = None) -> None:
    key = database.synonym_key(text)
    if not key:
        return
    data = load(path)
    data["ignored"][key] = _clean(text) or text
    save(data, path)


def unignore_header(key: str, path: str | None = None) -> None:
    data = load(path)
    if data["ignored"].pop(key, None) is not None:
        save(data, path)


def rename_ignored(key: str, text: str, path: str | None = None) -> None:
    """Меняет написание игнорируемого заголовка."""
    new_key = database.synonym_key(text)
    if not new_key:
        raise DictionaryError("Пустой заголовок")
    data = load(path)
    if new_key != key:
        data["ignored"].pop(key, None)
    data["ignored"][new_key] = _clean(text) or text
    save(data, path)


def rename_canonical(old: str, new: str, path: str | None = None) -> str:
    """Переименовывает каноническое имя; новый заголовок встаёт на место старого."""
    new = _clean(new)
    if not new:
        raise DictionaryError("Пустое имя")
    if new == old:
        return new
    data = load(path)
    entry = data["canonical"].get(old)
    if entry is None:
        raise DictionaryError(f"Нет канонического имени «{old}»")
    if new in data["canonical"]:
        raise DictionaryError(f"Каноническое имя «{new}» уже есть")
    new_key = database.synonym_key(new)
    owner = _owner(data, new_key) if new_key else None
    if owner and owner != old:
        raise DictionaryError(f"«{new}» уже синоним имени «{owner}»")
    synonyms = dict(entry["synonyms"])
    if new_key:
        # Старое написание остаётся синонимом нового имени (как в прежнем справочнике
        # в БД): иначе слияние с базовым набором вернуло бы старое имя отдельно.
        synonyms[new_key] = new
    renamed = {"synonyms": synonyms, "user_created": entry["user_created"]}
    data["canonical"] = {(new if name == old else name): (renamed if name == old else value)
                         for name, value in data["canonical"].items()}
    if new_key:
        _with_key(data, new_key)
    save(data, path)
    return new


def delete_canonical(name: str, path: str | None = None) -> int:
    """Удаляет имя и все его синонимы. Возвращает число удалённых синонимов."""
    data = load(path)
    entry = data["canonical"].pop(name, None)
    if entry is None:
        return 0
    for key in entry["synonyms"]:
        if key not in data["removed"]:
            data["removed"].append(key)
    save(data, path)
    return len(entry["synonyms"])
