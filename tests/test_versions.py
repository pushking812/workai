"""Версии алгоритмов и шаблонов (этап 8 переработки, ТЗ п. 10).

Маркер версии шаблона — имя книги `TemplateVersion` в `xl/workbook.xml`:
он переходит в каждую собранную книгу, поэтому сборка сверяет его с
`core.versions.TEMPLATE_VERSION` и при расхождении останавливается.
"""

from __future__ import annotations

import os
import shutil
import zipfile

import pytest

from core import query_builder, versions, workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
VOR_TEMPLATE = os.path.join(ROOT, query_builder.TEMPLATES["ВОР"]["path"])


def _template_copy(tmp_path) -> str:
    if not os.path.isfile(VOR_TEMPLATE):
        pytest.skip("нет шаблона (xlsx в .gitignore): " + VOR_TEMPLATE)
    target = str(tmp_path / "шаблон ВОР.xlsx")
    shutil.copyfile(VOR_TEMPLATE, target)
    return target


def _group(doc_type: str = "ВОР") -> dict:
    """Один комплект с одной строкой документа (для сборки без БД)."""
    row = {"file_id": 1, "kit_key": ("ЕСТ-1", 1, "2026-01-01")}
    return {"kit_id": 1, "code": "ЕСТ-1", "revision": 1, "date": "2026-01-01",
            "by_type": {doc_type: [row]}, "ids_by_type": {doc_type: [1]}, "file_ids": [1]}


def test_defined_name_read_write_repeat(tmp_path):
    path = _template_copy(tmp_path)
    assert workbook.set_defined_name(path, "Проверка", "7") is True
    assert workbook.get_defined_name(path, "Проверка") == "7"
    assert workbook.set_defined_name(path, "Проверка", "7") is False  # повтор ничего не меняет
    assert workbook.set_defined_name(path, "Проверка", "8") is True
    assert workbook.get_defined_name(path, "Проверка") == "8"
    with zipfile.ZipFile(path) as archive:  # блок Power Query на месте
        assert [n for n in archive.namelist() if n.startswith("xl/queryTables/")]


def test_defined_name_added_before_calcpr():
    """В книге без блока `<definedNames>` имя добавляется перед `<calcPr>` (порядок схемы)."""
    xml = ('<workbook><sheets><sheet name="Л" sheetId="1"/></sheets>'
           '<calcPr calcId="162913"/></workbook>')
    updated = workbook.with_defined_name(xml, "V", "1")
    assert '<definedNames><definedName name="V">1</definedName></definedNames>' in updated
    assert updated.index("<definedNames>") < updated.index("<calcPr")


def test_defined_name_replaces_value_and_keeps_attributes():
    xml = ('<workbook><definedNames>'
           '<definedName name="V" hidden="1">1</definedName>'
           '<definedName name="Другое">x</definedName>'
           '</definedNames></workbook>')
    updated = workbook.with_defined_name(xml, "V", "2")
    assert updated.count("<definedName ") == 2
    assert 'hidden="1">2</definedName>' in updated
    assert '<definedName name="Другое">x</definedName>' in updated


def test_defined_name_missing_returns_none():
    assert workbook.defined_name("<workbook><definedNames/></workbook>", "V") is None


def test_check_template_states(tmp_path):
    path = str(tmp_path / "книга.xlsx")
    import openpyxl

    openpyxl.Workbook().save(path)  # книга без маркера
    assert versions.check_template(path, "ВОР")["status"] == "missing"
    assert "set_template_version" in versions.check_template(path, "ВОР")["message"]

    assert versions.stamp_template(path) is True
    state = versions.check_template(path, "ВОР")
    assert state["status"] == "ok" and state["actual"] == versions.TEMPLATE_VERSION

    stale = versions.check_template(path, "ВОР", expected="2")
    assert stale["status"] == "mismatch"
    assert "версия 1, ожидается 2" in stale["message"]


def test_require_templates_blocks_with_text(tmp_path):
    path = _template_copy(tmp_path)
    versions.stamp_template(path)
    assert versions.require_templates({"ВОР": path}) == {"ВОР": versions.TEMPLATE_VERSION}
    with pytest.raises(versions.VersionError) as error:
        versions.require_templates({"ВОР": path}, expected="99")
    assert "шаблон ВОР" in str(error.value) and "99" in str(error.value)


def test_algorithm_versions_cover_report_types():
    for kind in ("ВОР", "СО", "ВОР+СО", "КЖ", "КЖ+СО", "КЖ-ПОМ", "СВОР"):
        assert versions.algorithm_version(kind)
    assert versions.algorithm_version("КЖ-ПОМ") == "4"
    assert versions.algorithm_version("ВОР+СО") == "14"
    assert versions.algorithm_version("Нет такого") is None


def test_build_kit_books_blocks_on_stale_template(tmp_path, monkeypatch):
    """Шаблон без нужной версии — сборка книг не начинается (ТЗ п. 10.2)."""
    path = _template_copy(tmp_path)
    versions.stamp_template(path)
    templates = {"ВОР": {**query_builder.TEMPLATES["ВОР"], "path": path}}
    monkeypatch.setattr(versions, "TEMPLATE_VERSION", "2")

    with pytest.raises(query_builder.QueryBuildError) as error:
        query_builder.build_kit_books([_group()], out_dir=str(tmp_path / "out"),
                                      templates=templates, db_path=None)
    assert "шаблон ВОР" in str(error.value) and "ожидается 2" in str(error.value)


def test_build_kit_books_stamps_versions(tmp_path, monkeypatch):
    """Версии алгоритма и шаблона пишутся в словарь книги, дальше их сохраняет `reports`."""
    path = _template_copy(tmp_path)
    versions.stamp_template(path)
    templates = {"ВОР": {**query_builder.TEMPLATES["ВОР"], "path": path}}
    monkeypatch.setattr(query_builder, "_build_type_book",
                        lambda doc_type, rows, templates, output, db_path: {
                            "doc_type": doc_type, "path": output, "rows": len(rows)})

    books = query_builder.build_kit_books([_group()], out_dir=str(tmp_path / "out"),
                                          templates=templates, db_path=None)

    assert books[0]["algorithm_version"] == versions.algorithm_version("ВОР")
    assert books[0]["template_version"] == versions.TEMPLATE_VERSION
