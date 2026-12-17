"""Разбор документа в БД: роли заголовков, строки, метаданные (переработка, этап 2)."""

from __future__ import annotations

import contextlib

from core import database, documents_import, documents_store
from core.parsers.header_profiles import ParsedTable

KIT_PATH = r"C:\РД\ЕСТ-ПМ-80825-Р-1-СДС\ВОР.docx"


def _con(tmp_path):
    return database.init_db(str(tmp_path / "t.db"))


def _file(con):
    return database.add_file(con, "a" * 64, KIT_PATH, "ВОР.docx", {
        "doc_code": "ЕСТ-ПМ-80825-Р-1-СДС.ВОР", "revision": "0",
        "revision_date_source": "stamp", "stamp_date": "2026-09-17",
    })


def test_canonical_columns_from_dictionary():
    canonical, unresolved = documents_import.canonical_columns(
        ["№ п/п", "Наименование работ", "Ед. изм.", "Количество", "Хвост"]
    )
    assert canonical[:4] == ["NПП", "НаименованиеРабот", "ЕдИзм", "КолВо"]
    assert unresolved == ["Хвост"]


def test_table_payload_keeps_empty_rows_and_number_issues():
    parsed = ParsedTable(
        headers=["№ п/п", "Наименование работ"],
        rows=[["1", "Работа"], ["", ""], ["2)", "Другое"]],
        profile="generic",
        hierarchical=False,
        number_issues=["2)"],
    )
    payload, unresolved = documents_import.table_payload(parsed, 1)
    assert unresolved == []
    assert payload["canonical_headers"] == ["NПП", "НаименованиеРабот"]
    assert payload["rows"][0]["canonical"] == {"NПП": "1", "НаименованиеРабот": "Работа"}
    assert payload["rows"][1]["is_empty"] is True
    assert payload["rows"][2]["number_issue"] == "2)"


def _patch_parser(monkeypatch, tables):
    """Подмена чтения docx: таблицы и их ячейки по абзацам (позиции не делятся)."""
    lines = [[[[cell] if cell else [] for cell in row] for row in table] for table in tables]
    monkeypatch.setattr(documents_import, "extract_tables_with_lines",
                        lambda path: (tables, lines))
    monkeypatch.setattr(
        documents_import, "numbering_fixed", lambda path: contextlib.nullcontext(path)
    )


def test_store_document_writes_tables_and_schema(tmp_path, monkeypatch):
    con = _con(tmp_path)
    file_id = _file(con)
    document = database.get_file_by_id(con, file_id)
    _patch_parser(monkeypatch, [[
        ["№ п/п", "Наименование работ", "Кол-во"],
        ["1", "Работа", "5"],
        ["2", "Другое", "7"],
    ]])
    summary = documents_import.store_document(document, con)
    assert summary["tables"] == 1 and summary["rows"] == 2 and summary["message"] is None

    data = documents_store.load_document(con, file_id)
    assert data["canonical_headers"][:3] == ["NПП", "НаименованиеРабот", "КолВо"]
    assert [row["row_no_original"] for row in data["rows"]] == ["1", "2"]
    assert data["rows"][0]["canonical"]["КолВо"] == "5"
    schema_hash = database.get_file_by_id(con, file_id)["schema_hash"]
    mapping = database.get_schema(con, schema_hash)["mapping"]
    assert mapping == {"NПП": "NПП", "НаименованиеРабот": "НаименованиеРабот", "КолВо": "КолВо"}
    assert con.execute("SELECT COUNT(*) FROM schemas").fetchone()[0] == 1


def test_store_document_without_tables_is_empty(tmp_path, monkeypatch):
    con = _con(tmp_path)
    file_id = _file(con)
    document = database.get_file_by_id(con, file_id)
    _patch_parser(monkeypatch, [])
    summary = documents_import.store_document(document, con)
    assert summary["rows"] == 0 and summary["message"] == "таблицы не извлечены"
    assert documents_store.load_tables(con, file_id) == []


def test_store_document_reports_unresolved_headers(tmp_path, monkeypatch):
    con = _con(tmp_path)
    file_id = _file(con)
    document = database.get_file_by_id(con, file_id)
    _patch_parser(monkeypatch, [[
        ["№ п/п", "Совершенно новый столбец"],
        ["1", "Работа"],
    ]])
    summary = documents_import.store_document(document, con)
    assert summary["rows"] == 1
    assert "Совершенно новый столбец" in summary["message"]

    row = database.get_file_by_id(con, file_id)
    meta = __import__("json").loads(row["meta_json"] or "{}")
    assert meta["mapping_unresolved"] == ["Совершенно новый столбец"]
    assert documents_store.load_document(con, file_id)["rows"][0]["cells"] == ["1", "Работа"]


def _network_error(winerror=53):
    error = OSError("Не найден сетевой путь")
    error.winerror = winerror
    return error


def _flaky_reader(monkeypatch, failures, error_factory=_network_error):
    """Чтение docx, которое первые `failures` раз падает с ошибкой сети."""
    calls = {"read": 0, "sleep": []}
    table = [["№ п/п", "Наименование работ"], ["1", "Работа"]]
    lines = [[[[cell] for cell in row] for row in table]]

    def read(path):
        calls["read"] += 1
        if calls["read"] <= failures:
            raise error_factory()
        return [table], lines

    monkeypatch.setattr(documents_import, "extract_tables_with_lines", read)
    monkeypatch.setattr(
        documents_import, "numbering_fixed", lambda path: contextlib.nullcontext(path)
    )
    monkeypatch.setattr(documents_import, "_sleep", calls["sleep"].append)
    return calls


def test_store_document_retries_short_network_outage(tmp_path, monkeypatch):
    """Сетевой диск кратко не ответил (WinError 53): чтение повторяется и проходит."""
    con = _con(tmp_path)
    document = database.get_file_by_id(con, _file(con))
    calls = _flaky_reader(monkeypatch, failures=2)
    summary = documents_import.store_document(document, con)
    assert summary["rows"] == 1
    assert calls["read"] == 3
    assert calls["sleep"] == list(documents_import.NETWORK_RETRY_DELAYS)


def test_store_document_network_outage_message_after_all_attempts(tmp_path, monkeypatch):
    con = _con(tmp_path)
    document = database.get_file_by_id(con, _file(con))
    calls = _flaky_reader(monkeypatch, failures=10)
    summary = documents_import.store_document(document, con)
    assert summary["rows"] == 0
    assert calls["read"] == len(documents_import.NETWORK_RETRY_DELAYS) + 1
    assert summary["message"].startswith("сетевой диск не ответил за 3 попытки")
    assert "сохраните документ ещё раз" in summary["message"]


def test_store_document_does_not_retry_other_errors(tmp_path, monkeypatch):
    """Файл не найден или занят — не сеть: повторов нет, прежнее сообщение."""
    con = _con(tmp_path)
    document = database.get_file_by_id(con, _file(con))
    calls = _flaky_reader(monkeypatch, failures=10,
                          error_factory=lambda: FileNotFoundError("нет файла"))
    summary = documents_import.store_document(document, con)
    assert calls["read"] == 1 and calls["sleep"] == []
    assert summary["message"] == "не удалось прочитать документ: нет файла"
