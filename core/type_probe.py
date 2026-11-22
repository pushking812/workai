"""Типы документов по всем файлам папок комплектов (окно «Типы документов…»).

Список «Типы в базе» должен показывать все типы, которые есть на диске, в том
числе у файлов, отсеянных фильтром «Искать, используя тип и алиасы»: иначе новый
тип (например `КЖ`) неоткуда добавить в известные. Штамп читается у каждого
документа (`.doc` — через Word), результат кэшируется в `data/type_probe.json`
по пути, размеру и mtime, поэтому повторный подсчёт не поднимает Word.
"""

from __future__ import annotations

import json
import os
from collections import Counter
from collections.abc import Callable, Iterable
from typing import Any

from core.doc_converter import read_doc_stamp_source
from core.parsers.stamp_parser import parse_stamp
from core.search.scanner import DEFAULT_EXTENSIONS, scan_files

CACHE_PATH = os.path.join("data", "type_probe.json")
CONVERTED_DIR = os.path.join("data", "converted")

StampReader = Callable[[str], str]


def read_doc_type(file_path: str, converted_dir: str = CONVERTED_DIR) -> str:
    """Тип документа по штампу; пустая строка — штампа нет (обложка, титул, пояснение).

    Ошибку чтения (занятый Word, битый файл) не глотает: вызывающий код решает,
    кэшировать ли результат.
    """
    source = read_doc_stamp_source(file_path, converted_dir)
    return str(parse_stamp(source).get("doc_type") or "")


def _cache_key(path: str) -> str:
    return os.path.normcase(os.path.abspath(path))


def _signature(path: str) -> list[int]:
    """Размер и время изменения: по ним кэш понимает, что файл переписали."""
    info = os.stat(path)
    return [int(info.st_size), int(info.st_mtime)]


def load_cache(cache_path: str | None = None) -> dict[str, Any]:
    """Кэш `{путь: {'signature': [...], 'doc_type': '...'}}`; битый файл — пустой кэш."""
    path = cache_path or CACHE_PATH
    try:
        with open(path, encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return {}
    if not isinstance(data, dict):
        return {}
    return {str(key): value for key, value in data.items() if isinstance(value, dict)}


def save_cache(cache: dict[str, Any], cache_path: str | None = None) -> None:
    """Пишет кэш через временный файл, чтобы обрыв не оставил половину."""
    path = cache_path or CACHE_PATH
    directory = os.path.dirname(path)
    if directory:
        os.makedirs(directory, exist_ok=True)
    temporary = path + ".tmp"
    try:
        with open(temporary, "w", encoding="utf-8") as handle:
            json.dump(cache, handle, ensure_ascii=False, sort_keys=True, indent=0)
        os.replace(temporary, path)
    except OSError:
        if os.path.exists(temporary):
            try:
                os.remove(temporary)
            except OSError:
                pass


def collect_types(
    directories: Iterable[str],
    folder_filters: Iterable[str] | None = None,
    cache_path: str | None = None,
    converted_dir: str = CONVERTED_DIR,
    stamp_reader: StampReader | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> dict[str, Any]:
    """Типы всех документов в папках: `{'types': {тип: файлов}, 'files': N, 'without_stamp': M}`.

    Фильтр по типу (слова из имён файлов) здесь не применяется — именно поэтому в
    списке появляются типы, которых в базе нет. Фильтр папок учитывается: смотрим
    те же документы, что и поиск, только без отбраковки по имени.
    """
    read_type = stamp_reader or (lambda path: read_doc_type(path, converted_dir))
    cache = load_cache(cache_path)
    next_cache: dict[str, Any] = {}
    counts: Counter[str] = Counter()
    files = 0
    without_stamp = 0
    for path in scan_files(
        directories,
        extensions=DEFAULT_EXTENSIONS,
        should_stop=should_stop,
        folder_filters=folder_filters,
    ):
        files += 1
        key = _cache_key(path)
        try:
            signature = _signature(path)
        except OSError:
            continue
        entry = cache.get(key)
        if isinstance(entry, dict) and entry.get("signature") == signature:
            doc_type = str(entry.get("doc_type") or "")
        else:
            try:
                doc_type = str(read_type(path) or "")
            except Exception:  # noqa: BLE001 — файл занят или битый: не кэшируем, попробуем позже
                doc_type = None
        if doc_type is None:
            # Пустой тип от ошибки чтения не запоминаем: иначе занятый Word навсегда
            # оставил бы документ без типа, пока файл не изменится.
            without_stamp += 1
            continue
        next_cache[key] = {"signature": signature, "doc_type": doc_type}
        if doc_type:
            counts[doc_type] += 1
        else:
            without_stamp += 1
    if next_cache != cache:
        save_cache(next_cache, cache_path)
    return {"types": dict(counts), "files": files, "without_stamp": without_stamp}
