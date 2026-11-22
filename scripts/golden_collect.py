"""Сбор эталонных книг для golden-сверки (Этап 0 переработки).

Берёт готовые книги из `data/queries`: из папок комплектов
(`data/queries/<шифр>_Изм<N>_<дата>/`) или прямо из самой папки (старые прогоны).
Книги копируются в `РД/_golden/<метка>/`; если под одной меткой собрано несколько
комплектов, каждая папка комплекта получает свой подкаталог
`РД/_golden/<метка>/<папка комплекта>/`. Папка `РД/` в `.gitignore`, поэтому
эталоны не попадают в репозиторий.

    python scripts/golden_collect.py                    # последний полный комплект
    python scripts/golden_collect.py 20261115_040034
    python scripts/golden_collect.py 20261115_040034 --kit АПС
    python scripts/golden_collect.py --list
"""

from __future__ import annotations

import os
import re
import shutil
import sys
from typing import Any

QUERIES_DIR = os.path.join("data", "queries")
GOLDEN_ROOT = os.path.join("РД", "_golden")
# Общая книга проверяется первой: имя «ВОР+СО_...» тоже начинается на «ВОР».
_BOOK_RE = re.compile(r"^(ВОР\+СО|ВОР|СО)_(\d{8}_\d{6})\.xlsx$", re.IGNORECASE)
REQUIRED = ("ВОР", "СО", "ВОР+СО")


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
) -> dict[str, Any]:
    """Копирует комплект в `target_root`; возвращает {'status', 'label', 'kit', 'target', 'books', 'missing'}."""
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
    return {
        "status": "ok",
        "label": chosen[1],
        "kit": chosen[0],
        "target": target,
        "books": copied,
        "missing": [kind for kind in REQUIRED if kind not in books],
    }


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    kit = None
    if "--kit" in args:
        index = args.index("--kit")
        if index + 1 >= len(args):
            print("после --kit нужна подстрока имени папки комплекта", file=sys.stderr)
            return 1
        kit = args[index + 1]
        del args[index:index + 2]
    if args and args[0] in ("-l", "--list"):
        sets = find_sets()
        if not sets:
            print(f"в {QUERIES_DIR} нет книг")
            return 1
        for key in sorted(sets, key=lambda key: (key[1], key[0])):
            kinds = ", ".join(sorted(sets[key]))
            print(f"{key[1]}{f' [{key[0]}]' if key[0] else ''}: {kinds}")
        return 0
    result = collect(args[0] if args else None, kit=kit)
    if result["status"] != "ok":
        print(result["message"])
        return 1
    where = f" ({result['kit']})" if result["kit"] else ""
    print(f"эталон {result['label']}{where} -> {result['target']}")
    print("книги: " + ", ".join(sorted(result["books"])))
    if result["missing"]:
        print("нет книг: " + ", ".join(result["missing"]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
