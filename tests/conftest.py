"""Общие фикстуры тестов: рабочие папки отчётов подменяются временными.

Книги отчётов по умолчанию пишутся в `data/reports` (`core.kit_report`,
`core.report_merge`, `core.document_report`). Прогон тестов не должен оставлять
там файлы: на них не ссылается ни одна запись `reports`, и такие книги видны в
дереве как бесхозные. Явный аргумент (`out_dir`, `root`) главнее фикстуры.
"""

from __future__ import annotations

import pytest

from core import config, document_report, kit_report, report_merge


@pytest.fixture(autouse=True)
def reports_in_tmp(tmp_path_factory, monkeypatch):
    """Корни отчётов на время теста — во временной папке, а не в `data/reports`."""
    root = tmp_path_factory.mktemp("reports")
    monkeypatch.setattr(kit_report, "REPORTS_KITS_ROOT", str(root / "kits"))
    monkeypatch.setattr(report_merge, "MERGED_ROOT", str(root / "merged"))
    monkeypatch.setattr(document_report, "REPORTS_ROOT", str(root / "documents"))
    return root


@pytest.fixture(autouse=True)
def isolated_settings(tmp_path_factory, monkeypatch):
    """Настройки проекта и машинный слой — во временной папке: реальные файлы не трогаем."""
    root = tmp_path_factory.mktemp("settings")
    monkeypatch.setattr(config, "PROJECT_ROOT", str(root))
    monkeypatch.setenv("WORKAI_STATE_DIR", str(root / "state"))
    return root