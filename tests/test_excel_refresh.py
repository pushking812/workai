"""Автообновление книг по кнопке «Сформировать» в режиме ВОР+СО (Excel подменяется)."""

import os

from api.controller import Controller
from core import query_builder


def _fake_build(monkeypatch):
    books = [{"path": p, "rows": 1} for p in ("ВОР_1.xlsx", "СО_1.xlsx", "ВОР+СО_1.xlsx")]
    monkeypatch.setattr(query_builder, "build_queries", lambda *a, **k: {"books": books, "skipped": []})


def test_refreshed_books_open_only_vor_so(tmp_path, monkeypatch):
    _fake_build(monkeypatch)
    opened, calls = [], []

    def refresher(paths):
        calls.append(paths)
        return {"status": "ok", "log": ""}

    result = Controller(str(tmp_path / "db.sqlite")).build_queries(
        [1], opener=opened.append, mode=query_builder.MODE_VOR_SO, refresher=refresher)
    assert calls == [["ВОР_1.xlsx", "СО_1.xlsx", "ВОР+СО_1.xlsx"]]
    assert opened == ["ВОР+СО_1.xlsx"]
    assert result["refresh"]["status"] == "ok"


def test_parse_issues_sums_counts_per_type():
    from core import excel_refresh

    log = ("OK ВОР_1.xlsx refreshed and saved in 3 s\n"
           "ISSUES ВОР+СО_1.xlsx: без пары=2;дубль номера в СО=5\n"
           "OK ВОР+СО_1.xlsx refreshed and saved in 9 s")
    assert excel_refresh.parse_issues(log) == {"без пары": 2, "дубль номера в СО": 5}
    assert excel_refresh.parse_issues("ISSUES x: ") == {}
    assert excel_refresh.parse_issues("") == {}


def test_busy_excel_opens_all_books(tmp_path, monkeypatch):
    _fake_build(monkeypatch)
    opened = []
    result = Controller(str(tmp_path / "db.sqlite")).build_queries(
        [1], opener=opened.append, mode=query_builder.MODE_VOR_SO,
        refresher=lambda paths: {"status": "busy", "log": ""})
    assert len(opened) == 3
    assert result["refresh"]["status"] == "busy"


def test_by_type_mode_does_not_refresh(tmp_path, monkeypatch):
    _fake_build(monkeypatch)

    def refresher(paths):
        raise AssertionError("не должно вызываться")

    opened = []
    Controller(str(tmp_path / "db.sqlite")).build_queries([1], opener=opened.append, refresher=refresher)
    assert len(opened) == 3


def test_refresh_pivots_maps_exit_codes(tmp_path, monkeypatch):
    """`refresh_pivots` переводит код выхода скрипта в статус: 0 — ok, 2 — Excel занят, иначе error."""
    from core import excel_refresh

    script = tmp_path / "refresh_pivots.ps1"
    script.write_text("# stub", encoding="utf-8")
    monkeypatch.setattr(excel_refresh, "PIVOT_SCRIPT", str(script))
    answer = {"code": 0}

    class Done:
        def __init__(self, code):
            self.returncode = code
            self.stdout = "OK ВОР+СО_1.xlsx model and pivots refreshed in 6.2 s\n"
            self.stderr = ""

    monkeypatch.setattr(excel_refresh.subprocess, "run", lambda args, **kwargs: Done(answer["code"]))
    for code, status in ((0, "ok"), (2, "busy"), (1, "error")):
        answer["code"] = code
        assert excel_refresh.refresh_pivots(["a.xlsx"])["status"] == status


def test_refresh_pivots_unavailable_without_script(tmp_path, monkeypatch):
    from core import excel_refresh

    monkeypatch.setattr(excel_refresh, "PIVOT_SCRIPT", str(tmp_path / "нет.ps1"))
    assert excel_refresh.refresh_pivots(["a.xlsx"])["status"] == "unavailable"


def test_pivot_script_is_in_scripts():
    """Скрипт сеанса сводной лежит рядом с `refresh_books.ps1`."""
    from core import excel_refresh

    assert os.path.isfile(excel_refresh.PIVOT_SCRIPT)
    assert os.path.basename(excel_refresh.PIVOT_SCRIPT) == "refresh_pivots.ps1"


def test_refresh_merged_pivots_maps_exit_codes(tmp_path, monkeypatch):
    """Сводная объединённой книги: 0 — ok, 2 — Excel занят, иначе error."""
    from core import excel_refresh

    script = tmp_path / "merged_pivot.ps1"
    script.write_text("# stub", encoding="utf-8")
    monkeypatch.setattr(excel_refresh, "MERGED_PIVOT_SCRIPT", str(script))
    answer = {"code": 0}

    class Done:
        def __init__(self, code):
            self.returncode = code
            self.stdout = "OK ВОР+СО_1.xlsx merged pivot built in 4.1 s\n"
            self.stderr = ""

    monkeypatch.setattr(excel_refresh.subprocess, "run", lambda args, **kwargs: Done(answer["code"]))
    for code, status in ((0, "ok"), (2, "busy"), (1, "error")):
        answer["code"] = code
        assert excel_refresh.refresh_merged_pivots(["a.xlsx"])["status"] == status


def test_refresh_merged_pivots_unavailable_without_script(tmp_path, monkeypatch):
    from core import excel_refresh

    monkeypatch.setattr(excel_refresh, "MERGED_PIVOT_SCRIPT", str(tmp_path / "нет.ps1"))
    assert excel_refresh.refresh_merged_pivots(["a.xlsx"])["status"] == "unavailable"


def test_merged_pivot_script_is_in_scripts():
    """Скрипт сводной объединённой книги лежит рядом с `refresh_pivots.ps1`."""
    from core import excel_refresh

    assert os.path.isfile(excel_refresh.MERGED_PIVOT_SCRIPT)
    assert os.path.basename(excel_refresh.MERGED_PIVOT_SCRIPT) == "merged_pivot.ps1"


def test_make_reconcile_report_requires_books(tmp_path):
    """Скрипт сверки остаётся dev-утилитой: кнопки в окне больше нет."""
    from core import excel_refresh

    result = excel_refresh.make_reconcile_report(str(tmp_path))
    assert result["status"] == "error" and "комплекта" in result["message"]
