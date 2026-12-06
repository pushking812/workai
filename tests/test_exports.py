"""Папка результатов консольного разбора: у каждой БД своя подпапка.

`core/exports.py` — путь отчётов по штампам для `scripts/process_folder.py`
(пользовательский вывод CLI). Раньше файл тестами не проверялся.
"""

from __future__ import annotations

import os

from core import exports


def test_exports_dir_is_per_database_file():
    assert exports.db_stem(os.path.join("data", "app.db")) == "app"
    assert exports.exports_dir_for(os.path.join("data", "app.db")) == os.path.join(
        "data", "exports", "app")


def test_exports_dir_accepts_another_root_and_keeps_stem(tmp_path):
    db = str(tmp_path / "СЕМЬ.db")
    result = exports.exports_dir_for(db, str(tmp_path / "out"))
    assert result == os.path.join(str(tmp_path / "out"), "СЕМЬ")
