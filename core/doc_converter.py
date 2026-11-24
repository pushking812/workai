"""Конвертация старых `.doc` в `.docx` через установленный Microsoft Word.

Штамп читается только из OOXML, поэтому бинарный формат Word 97-2003
сначала нужно привести к `.docx`. Используется COM-автоматизация Word
(`pywin32`); если Word недоступен, вызывающий код получает `None` и
обрабатывает файл как неподдерживаемый.

Кэш (`data/converted`) ведёт реестр `_index.json`: файл кэша -> исходник, его
размер и mtime. По реестру `prune_cache` убирает версии, чей исходник изменился
или пропал, иначе папка росла бы после каждой правки документа. Файлы кэша без
записи в реестре (старый формат имён) не трогаются: их мог создать прежний
выпуск или скрипты стенда.
"""

from __future__ import annotations

import hashlib
import json
import os

WD_FORMAT_DOCX = 16
# Каталог кэша продукта; стенд и скрипты передают свой (`CONVERTED_DIR`).
CACHE_DIR = os.path.join("data", "converted")
INDEX_NAME = "_index.json"


def is_doc_file(file_path: str) -> bool:
    """Файл в старом бинарном формате Word (`.doc`)."""
    return os.path.splitext(file_path)[1].lower() == ".doc"


def convert_doc_to_docx(source_path: str, target_path: str) -> str | None:
    """Сохраняет копию `.doc` как `.docx`. Возвращает путь или None при сбое."""
    try:
        import win32com.client  # noqa: PLC0415
    except ImportError:
        return None

    source = os.path.abspath(source_path)
    target = os.path.abspath(target_path)
    os.makedirs(os.path.dirname(target), exist_ok=True)

    try:
        import pythoncom  # noqa: PLC0415
    except ImportError:
        pythoncom = None

    # COM в фоновом потоке нужно инициализировать явно (иначе DispatchEx падает).
    if pythoncom is not None:
        pythoncom.CoInitialize()
    try:
        return _convert_with_word(win32com.client, source, target)
    finally:
        if pythoncom is not None:
            pythoncom.CoUninitialize()


def _convert_with_word(client, source: str, target: str) -> str | None:
    word = None
    try:
        word = client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        document = word.Documents.Open(source, ReadOnly=True, AddToRecentFiles=False)
        document.SaveAs2(target, FileFormat=WD_FORMAT_DOCX)
        document.Close(False)
    except Exception:  # noqa: BLE001
        return None
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:  # noqa: BLE001
                pass
    return target if os.path.exists(target) else None


def read_doc_stamp_source(file_path: str, cache_dir: str) -> str:
    """Путь к `.docx` для разбора штампа: сам файл или его конвертация.

    Конвертация кэшируется по имени файла, чтобы повторный прогон папки
    не открывал Word для каждого документа.
    """
    if not is_doc_file(file_path):
        return file_path
    target = cache_target(file_path, cache_dir)
    if os.path.exists(target):
        # Готовый файл мог остаться от прежнего выпуска: регистрируем его в
        # реестре, иначе `prune_cache` о нём не узнает.
        remember(cache_dir, target, file_path)
        return target
    converted = convert_doc_to_docx(file_path, target)
    if not converted:
        return file_path
    remember(cache_dir, target, file_path)
    prune_cache(cache_dir)
    return converted


def cache_target(file_path: str, cache_dir: str) -> str:
    """Путь файла кэша для `.doc`: имя + хэш от пути, размера и mtime.

    Ключ кэша включает путь, размер и mtime: в папках ИЗМ0/ИЗМ1 файлы
    называются одинаково, а содержимое (штамп) разное.
    """
    stat = os.stat(file_path)
    key = "|".join((os.path.abspath(file_path).lower(), str(stat.st_size), str(int(stat.st_mtime))))
    digest = hashlib.sha1(key.encode("utf-8")).hexdigest()[:10]
    name = os.path.splitext(os.path.basename(file_path))[0] + "_" + digest + ".docx"
    return os.path.join(cache_dir, name)


def _index_path(cache_dir: str) -> str:
    return os.path.join(cache_dir, INDEX_NAME)


def load_index(cache_dir: str) -> dict[str, dict[str, object]]:
    """Реестр кэша: имя файла -> `source`, `size`, `mtime`. Битый файл — пустой реестр."""
    try:
        with open(_index_path(cache_dir), encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


def save_index(cache_dir: str, index: dict[str, dict[str, object]]) -> None:
    """Пишет реестр кэша; без записей файл реестра удаляется."""
    path = _index_path(cache_dir)
    if not index:
        try:
            os.remove(path)
        except OSError:
            pass
        return
    os.makedirs(cache_dir, exist_ok=True)
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(index, handle, ensure_ascii=False, indent=0, sort_keys=True)


def remember(cache_dir: str, target: str, source_path: str) -> None:
    """Записывает в реестр конвертацию (источник, размер и mtime).

    Если запись уже такая же, файл реестра не переписывается: обращений к кэшу
    много, а меняется он только при новой конвертации.
    """
    stat = os.stat(source_path)
    entry = {
        "source": os.path.abspath(source_path).lower(),
        "size": int(stat.st_size),
        "mtime": int(stat.st_mtime),
    }
    index = load_index(cache_dir)
    name = os.path.basename(target)
    if index.get(name) == entry:
        return
    index[name] = entry
    save_index(cache_dir, index)


def prune_cache(cache_dir: str) -> dict[str, int]:
    """Убирает из кэша записи, чей исходник изменился или пропал.

    Проверка по реестру `_index.json`: если размер или mtime исходника другие,
    версия устарела (её заменит новая конвертация), если файла нет — запись
    больше не нужна. Файлы кэша без записи в реестре не удаляются. Возвращает
    число удалённых файлов и записей.
    """
    index = load_index(cache_dir)
    if not index:
        return {"files": 0, "entries": 0}
    removed_files = 0
    kept: dict[str, dict[str, object]] = {}
    for name, entry in index.items():
        path = os.path.join(cache_dir, name)
        source = str((entry or {}).get("source") or "")
        valid = False
        if source:
            try:
                stat = os.stat(source)
            except OSError:
                stat = None
            if stat is not None:
                valid = (int((entry or {}).get("size") or -1) == int(stat.st_size)
                         and int((entry or {}).get("mtime") or -1) == int(stat.st_mtime))
        if valid and os.path.exists(path):
            kept[name] = entry
            continue
        try:
            os.remove(path)
            removed_files += 1
        except OSError:
            pass
    save_index(cache_dir, kept)
    return {"files": removed_files, "entries": len(index) - len(kept)}
