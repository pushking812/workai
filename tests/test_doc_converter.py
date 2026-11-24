"""Кэш конвертаций `.doc` -> `.docx` (`core/doc_converter.py`).

Проверяется то, ради чего заведён реестр `_index.json`: повторный разбор не
конвертирует файл заново, изменённый или пропавший документ убирает свою
прежнюю версию, файлы старого формата имён не удаляются.
"""

from __future__ import annotations

import json
import os

from core import doc_converter


def _source(path, payload=b"doc"):
    path.write_bytes(payload)
    return str(path)


def _fake_convert(calls):
    def convert(source_path, target_path):
        calls.append((source_path, target_path))
        os.makedirs(os.path.dirname(target_path), exist_ok=True)
        with open(target_path, "w", encoding="utf-8") as handle:
            handle.write("docx")
        return target_path
    return convert


def test_cache_reused_without_conversion(tmp_path, monkeypatch):
    """Первый разбор конвертирует, второй берёт готовый файл кэша."""
    calls: list[tuple[str, str]] = []
    monkeypatch.setattr(doc_converter, "convert_doc_to_docx", _fake_convert(calls))
    source = _source(tmp_path / "журнал.doc")
    cache = str(tmp_path / "converted")

    first = doc_converter.read_doc_stamp_source(source, cache)
    second = doc_converter.read_doc_stamp_source(source, cache)

    assert first == second and os.path.isfile(first)
    assert len(calls) == 1
    index = doc_converter.load_index(cache)
    assert list(index) == [os.path.basename(first)]
    assert index[os.path.basename(first)]["source"] == os.path.abspath(source).lower()


def test_changed_source_replaces_cached_version(tmp_path, monkeypatch):
    """Изменённый документ: новая версия в кэше, прежняя удалена."""
    calls: list[tuple[str, str]] = []
    monkeypatch.setattr(doc_converter, "convert_doc_to_docx", _fake_convert(calls))
    path = tmp_path / "журнал.doc"
    source = _source(path)
    cache = str(tmp_path / "converted")
    old = doc_converter.read_doc_stamp_source(source, cache)

    path.write_bytes(b"doc-changed")
    os.utime(source, (1, 1))
    new = doc_converter.read_doc_stamp_source(source, cache)

    assert new != old and os.path.isfile(new) and not os.path.exists(old)
    assert list(doc_converter.load_index(cache)) == [os.path.basename(new)]
    assert len(calls) == 2


def test_prune_removes_missing_source(tmp_path, monkeypatch):
    """Исходник пропал — его версия из кэша удаляется вместе с записью реестра."""
    monkeypatch.setattr(doc_converter, "convert_doc_to_docx", _fake_convert([]))
    path = tmp_path / "журнал.doc"
    source = _source(path)
    cache = str(tmp_path / "converted")
    converted = doc_converter.read_doc_stamp_source(source, cache)

    os.remove(source)
    result = doc_converter.prune_cache(cache)

    assert result == {"files": 1, "entries": 1}
    assert not os.path.exists(converted)
    assert doc_converter.load_index(cache) == {}


def test_cache_hit_registers_old_file(tmp_path, monkeypatch):
    """Готовый файл кэша от прежнего выпуска попадает в реестр без конвертации."""
    calls: list[tuple[str, str]] = []
    monkeypatch.setattr(doc_converter, "convert_doc_to_docx", _fake_convert(calls))
    source = _source(tmp_path / "журнал.doc")
    cache = tmp_path / "converted"
    target = doc_converter.cache_target(source, str(cache))
    os.makedirs(cache, exist_ok=True)
    with open(target, "w", encoding="utf-8") as handle:
        handle.write("docx")

    assert doc_converter.read_doc_stamp_source(source, str(cache)) == target
    assert calls == []
    assert list(doc_converter.load_index(str(cache))) == [os.path.basename(target)]



def test_prune_keeps_current_version(tmp_path, monkeypatch):
    """Действующий документ не тронут: prune ничего не удаляет."""
    monkeypatch.setattr(doc_converter, "convert_doc_to_docx", _fake_convert([]))
    source = _source(tmp_path / "журнал.doc")
    cache = str(tmp_path / "converted")
    converted = doc_converter.read_doc_stamp_source(source, cache)

    assert doc_converter.prune_cache(cache) == {"files": 0, "entries": 0}
    assert os.path.isfile(converted)


def test_prune_ignores_legacy_files(tmp_path):
    """Файл кэша без записи в реестре (старый формат имён) остаётся на месте."""
    cache = tmp_path / "converted"
    cache.mkdir()
    legacy = cache / "45. КЖ - 2 этап - СДС.docx"
    legacy.write_bytes(b"docx")

    assert doc_converter.prune_cache(str(cache)) == {"files": 0, "entries": 0}
    assert legacy.exists()


def test_broken_index_does_not_break_cache(tmp_path, monkeypatch):
    """Битый реестр читается как пустой: конвертация работает, prune не падает."""
    calls: list[tuple[str, str]] = []
    monkeypatch.setattr(doc_converter, "convert_doc_to_docx", _fake_convert(calls))
    source = _source(tmp_path / "журнал.doc")
    cache = tmp_path / "converted"
    cache.mkdir()
    (cache / doc_converter.INDEX_NAME).write_text("{не json", encoding="utf-8")

    converted = doc_converter.read_doc_stamp_source(source, str(cache))

    assert os.path.isfile(converted) and len(calls) == 1
    data = json.loads((cache / doc_converter.INDEX_NAME).read_text(encoding="utf-8"))
    assert list(data) == [os.path.basename(converted)]
