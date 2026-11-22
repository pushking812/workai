"""Правила столбцов по типам документов: «в книгу» или «только в БД».

Книга КЖ собирается по правилам, а не по скрытой константе: по умолчанию роли
`KZH_ORDER` идут в книгу, `KZH_DROPPED` — только в данные документа. Смена
правила удаляет готовые отчёты типа, чтобы книги пересобрались заново.
"""

from __future__ import annotations

import pytest

from api.controller import Controller
from core import column_rules, database, documents_store, kzh


def _open(tmp_path):
    return database.init_db(str(tmp_path / "t.db"))


def test_default_book_is_the_standard_kzh_order(tmp_path):
    con = _open(tmp_path)
    try:
        assert column_rules.book_columns(con) == list(kzh.KZH_ORDER)
        states = column_rules.states(con, "КЖ")
        assert states["ПроходЧерез|КабЛотокМ"] == column_rules.DB_ONLY
        assert states["КабельПровод|ПоПроекту|Марка"] == column_rules.BOOK
        assert not column_rules.book_supported("ВОР")
    finally:
        con.close()


def test_rule_moves_column_out_of_book(tmp_path):
    con = _open(tmp_path)
    try:
        previous = column_rules.set_rule(con, "КЖ", "УчастокТрассыКаб", column_rules.DB_ONLY)
        assert previous == column_rules.BOOK
        columns = column_rules.book_columns(con)
        assert "УчастокТрассыКаб" not in columns
        assert len(columns) == len(kzh.KZH_ORDER) - 1
    finally:
        con.close()


def test_rule_puts_dropped_role_into_book(tmp_path):
    con = _open(tmp_path)
    try:
        column_rules.set_rule(con, "КЖ", "ПроходЧерез|КабЛотокМ", column_rules.BOOK)
        assert column_rules.book_columns(con)[-1] == "ПроходЧерез|КабЛотокМ"
        column_rules.reset_rules(con, "КЖ")
        assert column_rules.book_columns(con) == list(kzh.KZH_ORDER)
    finally:
        con.close()


def test_invalid_rule_is_rejected(tmp_path):
    con = _open(tmp_path)
    try:
        with pytest.raises(ValueError):
            column_rules.set_rule(con, "КЖ", "УчастокТрассыКаб", "skip")
        with pytest.raises(ValueError):
            column_rules.set_rule(con, "КЖ", "   ", column_rules.BOOK)
    finally:
        con.close()


def _add_cable(con):
    file_id = database.add_file(
        con, "h_kzh", "/x/k.doc", "k.doc",
        {"doc_code": "ЕСТ.КЖ", "doc_type": "КЖ", "revision": "0",
         "revision_date": "2026-05-20", "stamp_status": "OK"},
    )
    documents_store.save_document_tables(con, file_id, [{
        "table_no": 1,
        "headers": ["ОбозначениеКабеляПро", "УчастокТрассыКаб", "ПроходЧерез|КабЛотокМ"],
        "canonical_headers": ["ОбозначениеКабеляПро", "УчастокТрассыКаб", "ПроходЧерез|КабЛотокМ"],
        "rows": [{
            "row_index": 1, "cells": ["К-1", "уч. 1", "лоток"], "is_empty": False,
            "canonical": {"ОбозначениеКабеляПро": "К-1", "УчастокТрассыКаб": "уч. 1",
                          "ПроходЧерез|КабЛотокМ": "лоток"},
        }],
    }])
    return file_id


def test_book_is_built_by_rules(tmp_path):
    con = _open(tmp_path)
    try:
        file_id = _add_cable(con)
        columns, rows = kzh.build(con, [file_id])
        assert columns == list(kzh.COLUMNS)
        assert rows[0][columns.index("УчастокТрассыКаб")] == "уч. 1"

        column_rules.set_rule(con, "КЖ", "УчастокТрассыКаб", column_rules.DB_ONLY)
        column_rules.set_rule(con, "КЖ", "ПроходЧерез|КабЛотокМ", column_rules.BOOK)
        columns, rows = kzh.build(con, [file_id])
        assert "УчастокТрассыКаб" not in columns
        assert columns[-1] == "ПроходЧерез|КабЛотокМ"
        assert rows[0][-1] == "лоток"
    finally:
        con.close()


def test_rule_change_drops_reports_of_the_type(tmp_path):
    con = _open(tmp_path)
    try:
        cable = documents_store.add_report(con, "КЖ", [1], file_path="k.xlsx")
        vor = documents_store.add_report(con, "ВОР", [2], file_path="v.xlsx")
        assert documents_store.delete_reports_of_type(con, "КЖ") == 1
        assert documents_store.get_report(con, cable) is None
        assert documents_store.get_report(con, vor) is not None
    finally:
        con.close()


def test_controller_sets_rule_and_removes_reports(tmp_path):
    db = str(tmp_path / "t.db")
    con = database.init_db(db)
    documents_store.add_report(con, "КЖ", [1], file_path="k.xlsx")
    con.close()

    controller = Controller(db_path=db)
    result = controller.edit_column_rule("КЖ", "УчастокТрассыКаб", column_rules.DB_ONLY)
    assert result["status"] == "ok"
    assert result["removed_reports"] == 1
    group = next(item for item in result["types"] if item["doc_type"] == "КЖ")
    assert "УчастокТрассыКаб" not in group["book"]

    # Состав книги ВОР задаёт модель отчёта — правило недоступно.
    assert controller.edit_column_rule("ВОР", "КолВо", column_rules.DB_ONLY)["status"] == "error"
