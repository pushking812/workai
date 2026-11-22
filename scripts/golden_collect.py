"""Сбор эталонных книг для golden-сверки (этапы 0 и 8 переработки).

Берёт готовые книги из `data/queries` или из стенда (`--folder`): из папок
комплектов (`<шифр>_Изм<N>_<дата>/`) или прямо из самой папки (старые прогоны).
Книги копируются в `РД/_golden/<метка>/`; если под одной меткой собрано несколько
комплектов, каждая папка комплекта получает свой подкаталог
`РД/_golden/<метка>/<папка комплекта>/`. Папка `РД/` в `.gitignore`, поэтому
эталоны не попадают в репозиторий.

Рядом с книгами, если в БД нашёлся комплект, кладутся ещё два файла:

- `данные.db` — снимок БД (`VACUUM INTO`); по нему `tests/test_golden.py`
  пересобирает книги и сверяет их с эталоном;
- `эталон.json` — происхождение эталона: метка, источник, комплект, документы
  с хэшами, версии шаблона и алгоритмов, книги с хэшами и числом строк по листам.

    python scripts/golden_collect.py                    # последний полный комплект
    python scripts/golden_collect.py 20261115_040034
    python scripts/golden_collect.py 20261115_040034 --kit АПС
    python scripts/golden_collect.py 20261122_045816 --folder data/_pq_work/d5_stand/books --kit АПС
    python scripts/golden_collect.py --list
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import re
import shutil
import sqlite3
import sys
from typing import Any

QUERIES_DIR = os.path.join("data", "queries")
GOLDEN_ROOT = os.path.join("РД", "_golden")
# Метка эталона: происхождение книг и версии; снимок БД — данные для пересборки.
MANIFEST_NAME = "эталон.json"
DATA_DB_NAME = "данные.db"
# Общая книга проверяется первой: имя «ВОР+СО_...» тоже начинается на «ВОР».
_BOOK_RE = re.compile(r"^(ВОР\+СО|ВОР|СО)_(\d{8}_\d{6})\.xlsx$", re.IGNORECASE)
REQUIRED = ("ВОР", "СО", "ВОР+СО")


def _core():
    """Модули проекта (ленивый импорт: скрипт запускают и как `python scripts/...`)."""
    root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
    if root not in sys.path:
        sys.path.insert(0, root)
    from core import database, query_builder, versions

    return database, query_builder, versions


def sha256(path: str) -> str:
    """Контрольная сумма файла (книги эталона в манифесте)."""
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


def sheet_counts(path: str) -> dict[str, int]:
    """Число строк по листам книги: пустые строки в конце не считаются (как в сверке).

    Считается именно «до последней непустой строки»: пустые строки внутри листа
    (например, между разделами) входят в число, как и в `golden_compare._trim`.
    """
    import openpyxl

    workbook = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        counts: dict[str, int] = {}
        for name in workbook.sheetnames:
            last, index = 0, 0
            for row in workbook[name].iter_rows(values_only=True):
                index += 1
                if any(value not in (None, "") for value in row):
                    last = index
            counts[name] = last
        return counts
    finally:
        workbook.close()


def find_kit(connection: Any, folder_name: str) -> dict[str, Any] | None:
    """Комплект БД по имени папки книг (`<шифр>_Изм<N>_<дата>`, см. `kit_folder_name`)."""
    _, query_builder, _ = _core()
    names = ("id", "code", "revision", "kit_date", "folder")
    for row in connection.execute("SELECT id, code, revision, kit_date, folder FROM kits ORDER BY id"):
        kit = dict(zip(names, row))
        if query_builder.kit_folder_name(kit["code"], kit["revision"], kit["kit_date"]) == folder_name:
            return kit
    return None


def kit_documents(connection: Any, kit_id: int, doc_types: tuple[str, ...]) -> list[dict[str, Any]]:
    """Документы комплекта с сохранёнными данными — из них собраны книги эталона."""
    types = list(doc_types)
    marks = ", ".join("?" for _ in types)
    rows = connection.execute(
        "SELECT id, filename, hash FROM files WHERE kit_id = ? AND doc_type IN (%s)" % marks
        + " AND EXISTS (SELECT 1 FROM document_tables t WHERE t.file_id = files.id) ORDER BY id",
        (int(kit_id), *types),
    )
    return [{"file_id": int(file_id), "filename": filename, "hash": digest}
            for file_id, filename, digest in rows]


def snapshot_database(db_path: str, target: str) -> str:
    """Снимок БД рядом с эталоном: `VACUUM INTO` даёт согласованную копию без блокировок."""
    if os.path.exists(target):
        os.remove(target)
    connection = sqlite3.connect(db_path)
    try:
        connection.execute("VACUUM INTO ?", (target,))
    finally:
        connection.close()
    return target


def write_manifest(target: str, label: str, source: str, books: dict[str, str],
                   db_path: str | None) -> dict[str, Any]:
    """`эталон.json` и снимок БД в каталоге эталона.

    Возвращает `{'manifest', 'data', 'documents', 'warning'}`. Если комплект в БД
    не определён, эталон остаётся только книгами: список `documents` пуст, снимка
    нет, `warning` объясняет, почему golden-тест такой эталон пропустит.
    """
    database, _, versions = _core()
    from core.doc_types import SPEC, VOR

    folder_name = os.path.basename(os.path.normpath(source))
    kit: dict[str, Any] | None = None
    documents: list[dict[str, Any]] = []
    data_file: str | None = None
    warning = ""
    if not db_path or not os.path.isfile(db_path):
        warning = f"нет БД {db_path or '(путь не задан)'} — эталон без снимка данных"
    else:
        connection = sqlite3.connect(db_path)
        try:
            kit = find_kit(connection, folder_name)
            if kit is not None:
                types = (VOR, SPEC) if "ВОР+СО" in books else tuple(sorted(books))
                documents = kit_documents(connection, int(kit["id"]), types)
        finally:
            connection.close()
        if kit is None:
            warning = (f"комплект с папкой {folder_name} не найден в БД — "
                       f"эталон без снимка данных (golden-тест будет пропущен)")
        else:
            snapshot_database(db_path, os.path.join(target, DATA_DB_NAME))
            data_file = DATA_DB_NAME
    manifest = {
        "label": label,
        "collected_at": dt.datetime.now().isoformat(timespec="seconds"),
        "source": os.path.normpath(source),
        "kit": ({key: kit[key] for key in ("id", "code", "revision", "kit_date", "folder")}
                if kit else None),
        "documents": documents,
        "versions": {
            "template": versions.TEMPLATE_VERSION,
            "algorithms": dict(versions.ALGORITHM_VERSIONS),
            "schema": database.SCHEMA_VERSION,
        },
        "books": [
            {"doc_type": kind, "file": os.path.basename(path),
             "sha256": sha256(path), "sheets": sheet_counts(path)}
            for kind, path in sorted(books.items())
        ],
        "data": data_file,
    }
    path = os.path.join(target, MANIFEST_NAME)
    with open(path, "w", encoding="utf-8") as handle:
        json.dump(manifest, handle, ensure_ascii=False, indent=2)
        handle.write("\n")
    return {"manifest": path, "data": data_file, "documents": documents, "warning": warning}


def find_sets(folder: str = QUERIES_DIR) -> dict[tuple[str, str], dict[str, str]]:
    """Комплекты книг: (папка комплекта, метка времени) -> {тип книги: путь}.

    Папка комплекта — пустая строка, если книги лежат прямо в `folder`.
    """
    sets: dict[tuple[str, str], dict[str, str]] = {}
    if not os.path.isdir(folder):
        return sets
    dirs = [("", folder)]
    dirs += [(name, os.path.join(folder, name)) for name in sorted(os.listdir(folder))
             if os.path.isdir(os.path.join(folder, name))]
    for kit, directory in dirs:
        for name in sorted(os.listdir(directory)):
            path = os.path.join(directory, name)
            match = _BOOK_RE.match(name)
            if not match or not os.path.isfile(path):
                continue
            kind, label = match.group(1).upper(), match.group(2)
            sets.setdefault((kit, label), {}).setdefault(kind, path)
    return sets


def latest_key(sets: dict[tuple[str, str], dict[str, str]],
               complete: bool = True) -> tuple[str, str] | None:
    """Ключ последнего комплекта (по метке в имени); `complete` — где есть все три книги."""
    keys = [key for key, books in sets.items()
            if not complete or all(kind in books for kind in REQUIRED)]
    return max(keys, key=lambda key: (key[1], key[0])) if keys else None


def _target_dir(target_root: str, key: tuple[str, str],
                sets: dict[tuple[str, str], dict[str, str]]) -> str:
    """Каталог эталона: подкаталог комплекта нужен, только если метка не одна."""
    kit, label = key
    kits = {other for other, other_label in sets if other_label == label}
    return os.path.join(target_root, label, kit) if kit and len(kits) > 1 else os.path.join(target_root, label)


def collect(
    label: str | None = None,
    folder: str = QUERIES_DIR,
    target_root: str = GOLDEN_ROOT,
    copy=shutil.copy2,
    kit: str | None = None,
    db_path: str | None = None,
) -> dict[str, Any]:
    """Копирует комплект в `target_root` и пишет манифест, если задана БД.

    Возвращает `{'status', 'label', 'kit', 'target', 'books', 'missing'}` плюс
    `manifest`/`data`/`documents`/`warning` от `write_manifest` (когда `db_path` задан).
    """
    sets = find_sets(folder)
    if not sets:
        return {"status": "error", "message": f"в {folder} нет книг ВОР/СО/ВОР+СО"}
    candidates = [key for key in sets if (label is None or key[1] == label)
                  and (kit is None or kit in key[0])]
    if not candidates:
        return {"status": "error", "message": f"комплект {label or 'с книгами'} не найден в {folder}"}
    complete = [key for key in candidates if all(kind in sets[key] for kind in REQUIRED)]
    chosen = max(complete or candidates, key=lambda key: (key[1], key[0]))
    books = sets[chosen]
    target = _target_dir(target_root, chosen, sets)
    os.makedirs(target, exist_ok=True)
    copied: dict[str, str] = {}
    for kind, path in books.items():
        destination = os.path.join(target, os.path.basename(path))
        copy(path, destination)
        copied[kind] = destination
    result = {
        "status": "ok",
        "label": chosen[1],
        "kit": chosen[0],
        "target": target,
        "books": copied,
        "missing": [kind for kind in REQUIRED if kind not in books],
    }
    if db_path:
        source_dir = os.path.dirname(next(iter(books.values()))) if books else folder
        result.update(write_manifest(target, chosen[1], source_dir, copied, db_path))
    return result


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    options: dict[str, str | None] = {"--kit": None, "--folder": QUERIES_DIR, "--db": None}
    for flag in list(options):
        if flag not in args:
            continue
        index = args.index(flag)
        if index + 1 >= len(args):
            print(f"после {flag} нужна подстрока имени комплекта или путь", file=sys.stderr)
            return 1
        options[flag] = args[index + 1]
        del args[index:index + 2]
    folder = str(options["--folder"])
    if args and args[0] in ("-l", "--list"):
        sets = find_sets(folder)
        if not sets:
            print(f"в {folder} нет книг")
            return 1
        for key in sorted(sets, key=lambda key: (key[1], key[0])):
            kinds = ", ".join(sorted(sets[key]))
            print(f"{key[1]}{f' [{key[0]}]' if key[0] else ''}: {kinds}")
        return 0
    db_path = options["--db"] or _core()[0].DB_PATH
    result = collect(args[0] if args else None, folder=folder,
                     kit=options["--kit"], db_path=str(db_path))
    if result["status"] != "ok":
        print(result["message"])
        return 1
    where = f" ({result['kit']})" if result["kit"] else ""
    print(f"эталон {result['label']}{where} -> {result['target']}")
    print("книги: " + ", ".join(sorted(result["books"])))
    if result["missing"]:
        print("нет книг: " + ", ".join(result["missing"]))
    if result.get("warning"):
        print("внимание: " + result["warning"])
    if result.get("manifest"):
        print("снимок данных: " + (result["data"] or "нет")
              + f", документов: {len(result['documents'])}")
        print("манифест: " + result["manifest"])
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
