"""Папка результатов консольного разбора папки: `data/exports/<имя_бд>/`.

CSV из пайплайна убраны (данные документа живут в БД), здесь остаются только
путь подпапки и отчёты по штампам, которые пишет `scripts/process_folder.py`.
"""

from __future__ import annotations

import os

EXPORTS_ROOT = os.path.join("data", "exports")


def db_stem(db_path: str) -> str:
    return os.path.splitext(os.path.basename(db_path))[0]


def exports_dir_for(db_path: str, root: str = EXPORTS_ROOT) -> str:
    """Подпапка результатов, принадлежащая только этой БД."""
    return os.path.join(root, db_stem(db_path))
