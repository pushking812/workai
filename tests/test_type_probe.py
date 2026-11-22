"""Список «Типы в базе»: типы по всем документам папок комплектов (окно «Типы документов…»)."""

from __future__ import annotations

import json

from core import type_probe


def _make_files(folder, names):
    folder.mkdir(parents=True, exist_ok=True)
    for name in names:
        (folder / name).write_bytes(b"")
    return [str(folder / name) for name in names]


def test_collect_types_counts_stamp_types(tmp_path):
    _make_files(tmp_path / "kit", ["a.docx", "b.docx", "c.doc"])
    result = type_probe.collect_types(
        [str(tmp_path / "kit")],
        cache_path=str(tmp_path / "cache.json"),
        stamp_reader=lambda path: "КЖ" if path.endswith("a.docx") else "СО",
    )
    assert result["types"] == {"КЖ": 1, "СО": 2}
    assert result["files"] == 3
    assert result["without_stamp"] == 0


def test_files_without_stamp_are_skipped(tmp_path):
    _make_files(tmp_path / "kit", ["oblozhka.docx"])
    result = type_probe.collect_types(
        [str(tmp_path / "kit")],
        cache_path=str(tmp_path / "cache.json"),
        stamp_reader=lambda path: "",
    )
    assert result["types"] == {}
    assert result["without_stamp"] == 1


def test_cache_skips_unchanged_files(tmp_path):
    _make_files(tmp_path / "kit", ["a.docx"])
    cache = tmp_path / "cache.json"
    first = type_probe.collect_types(
        [str(tmp_path / "kit")], cache_path=str(cache), stamp_reader=lambda path: "ВОР"
    )
    assert first["types"] == {"ВОР": 1}
    assert json.loads(cache.read_text(encoding="utf-8"))

    def boom(path):  # noqa: ARG001 — обращение к неизменённому файлу означает промах кэша
        raise AssertionError("неизменённый файл не должен читаться повторно")

    second = type_probe.collect_types(
        [str(tmp_path / "kit")], cache_path=str(cache), stamp_reader=boom
    )
    assert second["types"] == {"ВОР": 1}


def test_read_error_is_not_cached(tmp_path):
    _make_files(tmp_path / "kit", ["a.docx"])
    cache = str(tmp_path / "cache.json")

    def broken(path):  # noqa: ARG001 — имитация занятого Word
        raise RuntimeError("Word занят")

    first = type_probe.collect_types(
        [str(tmp_path / "kit")], cache_path=cache, stamp_reader=broken
    )
    assert first["types"] == {}
    assert first["without_stamp"] == 1
    assert not (tmp_path / "cache.json").exists()

    second = type_probe.collect_types(
        [str(tmp_path / "kit")], cache_path=cache, stamp_reader=lambda path: "КЖ"
    )
    assert second["types"] == {"КЖ": 1}


def test_changed_file_is_read_again(tmp_path):
    _make_files(tmp_path / "kit", ["a.docx"])
    cache = str(tmp_path / "cache.json")
    type_probe.collect_types(
        [str(tmp_path / "kit")], cache_path=cache, stamp_reader=lambda path: "СО"
    )
    (tmp_path / "kit" / "a.docx").write_bytes(b"new content")  # размер изменился
    result = type_probe.collect_types(
        [str(tmp_path / "kit")], cache_path=cache, stamp_reader=lambda path: "КЖ"
    )
    assert result["types"] == {"КЖ": 1}
