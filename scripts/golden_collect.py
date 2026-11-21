"""Сбор эталонных книг для golden-сверки (Этап 0 переработки).

Берёт готовые книги из `data/queries` (по одному времени сборки: `ВОР_`,
`СО_`, `ВОР+СО_`) и копирует их в `РД/_golden/<метка>/`. Папка `РД/` в
`.gitignore`, поэтому эталоны не попадают в репозиторий.

    python scripts/golden_collect.py                # последний полный комплект
    python scripts/golden_collect.py 20261115_040034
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


def find_sets(folder: str = QUERIES_DIR) -> dict[str, dict[str, str]]:
    """Комплекты книг: метка времени -> {тип книги: путь}. Только существующие файлы."""
    sets: dict[str, dict[str, str]] = {}
    if not os.path.isdir(folder):
        return sets
    for name in sorted(os.listdir(folder)):
        match = _BOOK_RE.match(name)
        if not match:
            continue
        kind, label = match.group(1).upper(), match.group(2)
        path = os.path.join(folder, name)
        if os.path.isfile(path):
            sets.setdefault(label, {}).setdefault(kind, path)
    return sets


def latest_label(sets: dict[str, dict[str, str]], complete: bool = True) -> str | None:
    """Метка последнего комплекта (по времени в имени); `complete` — где есть все три книги."""
    labels = [
        label
        for label, books in sets.items()
        if not complete or all(kind in books for kind in REQUIRED)
    ]
    return max(labels) if labels else None


def collect(
    label: str | None = None,
    folder: str = QUERIES_DIR,
    target_root: str = GOLDEN_ROOT,
    copy=shutil.copy2,
) -> dict[str, Any]:
    """Копирует комплект в `target_root/<метка>`; возвращает {'status', 'label', 'target', 'books', 'missing'}."""
    sets = find_sets(folder)
    if not sets:
        return {"status": "error", "message": f"в {folder} нет книг ВОР/СО/ВОР+СО"}
    label = label or latest_label(sets) or latest_label(sets, complete=False)
    if label is None or label not in sets:
        return {"status": "error", "message": f"комплект {label} не найден в {folder}"}
    books = sets[label]
    target = os.path.join(target_root, label)
    os.makedirs(target, exist_ok=True)
    copied: dict[str, str] = {}
    for kind, path in books.items():
        destination = os.path.join(target, os.path.basename(path))
        copy(path, destination)
        copied[kind] = destination
    missing = [kind for kind in REQUIRED if kind not in books]
    return {
        "status": "ok",
        "label": label,
        "target": target,
        "books": copied,
        "missing": missing,
    }


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if args and args[0] in ("-l", "--list"):
        sets = find_sets()
        if not sets:
            print(f"в {QUERIES_DIR} нет книг")
            return 1
        for label in sorted(sets):
            kinds = ", ".join(sorted(sets[label]))
            print(f"{label}: {kinds}")
        return 0
    result = collect(args[0] if args else None)
    if result["status"] != "ok":
        print(result["message"])
        return 1
    print(f"эталон {result['label']} -> {result['target']}")
    print("книги: " + ", ".join(sorted(result["books"])))
    if result["missing"]:
        print("нет книг: " + ", ".join(result["missing"]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
