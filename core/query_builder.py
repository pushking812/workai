"""«Сформировать запросы»: копия шаблона Power Query с готовыми данными отчёта.

Для типа документа есть книга-шаблон (ВОР и СО). Из неё делается копия,
в таблицу-список (`СписокВОР` / `СписокСО` на одноимённом листе) записывается по строке
на каждую таблицу выбранных файлов: ключ файла, метаданные штампа и сведения об
исходном документе, а на лист `ДанныеДокументов` — строки таблиц из БД.
Листы-результаты (`ФайлBinary`, `Связь_ВОР_СО`, `Пересечение`, `Только_в_СО`,
`Только_в_ВОР`, `Ошибки`) заполняет модель Python — она сверена с запросами книги
(`docs/pq_parity.md`), поэтому книга открывается с данными: `refreshOnLoad`
снимается, а запросы, соединения и M-код остаются для ручного «Обновить все».
Книга правится как архив, а не через openpyxl, который теряет блок Power Query.
"""

from __future__ import annotations

import os
import re
import zipfile
from datetime import datetime
from typing import Any
from xml.sax.saxutils import escape, unescape

from core import database, documents_store, header_dictionary, kits, pivot, versions, workbook
from core.doc_types import SPEC, VOR
from core.pq_model import build as pq_build
from core.pq_model import sheets as pq_sheets
from core.pq_model.common import table_key
from core.transformer.fuzzy_matcher import find_best_match

QUERIES_DIR = os.path.join("data", "queries")

# Тип документа -> шаблон. Новые типы добавляются здесь же.
TEMPLATES: dict[str, dict[str, str]] = {
    VOR: {
        "path": os.path.join("PQ", "ВОР", "шаблон ВОР.xlsx"),
        "sheet": "СписокВОР",
        "table": "СписокВОР",
        # Справочник колонок: роли (столбцы таблицы) и варианты шапки (строки).
        "ref_sheet": "Справочники",
        "ref_table": "СправочникКолонок",
    },
    # Шаблон СО собирает scripts/make_so_template.py из шаблона ВОР: без разбора ссылок и номеров.
    SPEC: {
        "path": os.path.join("PQ", "СО", "шаблон СО.xlsx"),
        "sheet": "СписокСО",
        "table": "СписокСО",
        "ref_sheet": "Справочники",
        "ref_table": "СправочникКолонок",
    },
}

# Режимы «Сформировать запросы»: отдельная книга на каждый тип документа или одна общая ВОР+СО.
MODE_BY_TYPE = "by_type"
MODE_VOR_SO = "vor_so"

# Книга ВОР+СО ВОР+СО (собирает scripts/make_vor_so_template.py) списков не содержит: она читает готовые
# книги ВОР и СО из своей папки. Режим создаёт три файла с общим временем в имени (ВОР_, СО_, ВОР+СО_), а в таблицу
# `Параметры` книги ВОР+СО записываются имена двух других файлов (папка считается формулой в самой книге).
VOR_SO_TEMPLATE: dict[str, Any] = {
    "path": os.path.join("PQ", "ВОР+СО", "шаблон ВОР+СО.xlsx"),
    "label": "ВОР+СО",
    "params_sheet": "Параметры",
    # ячейки таблицы «Параметры» (строка 2): имя файла ВОР, имя файла СО
    "params_cells": {VOR: "B2", SPEC: "C2"},
}

# Имя роли в книге, если оно отличается от канонического имени в БД: запросы
# шаблона (`ФайлBinary`) ждут именно эти имена колонок.
ROLE_ALIASES: dict[str, dict[str, str]] = {
    VOR: {
        "NЛСР": "NВЛСР",
        "ФормулаРасчета": "ФормулаРасРасОбъРабИРасМат",
    },
}

# Столбцы таблицы: имя, поле строки, вид значения. Первые пять — как в шаблоне
# (их читают запросы), остальные добавлены для сведений об исходном файле.
COLUMNS: tuple[tuple[str, str, str], ...] = (
    ("ШифрПроекта", "project_doc_code", "text"),
    ("НомИзмПроекта", "revision", "int"),
    ("ДатаИзм", "revision_date", "date"),
    ("КлючФайла", "key", "text"),
    ("Загружать", "load", "int"),
    ("ИмяФайла", "filename", "text"),
    ("ПутьИсходногоФайла", "path", "text"),
    ("Таблица", "table_no", "int"),
    ("ТипДокумента", "doc_type", "text"),
    ("КодПроекта", "project_code", "text"),
    ("КодРаздела", "section_code", "text"),
    ("Лист", "sheet", "int"),
    ("Листов", "sheets_total", "int"),
    ("ГруппаВариантов", "variant_group", "text"),
    ("Актуален", "is_current", "int"),
    ("Хэш", "hash", "text"),
    ("СхемаШапки", "schema_hash", "text"),
    ("ИдФайла", "file_id", "int"),
)

_DATE_STYLE = workbook.DATE_STYLE  # индекс стиля «дата» (им оформлен столбец ДатаИзм)
_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
# Лист отчёта ВОР+СО, который заполняет Python, а не запрос книги.
ERRORS_SHEET = "Ошибки"
# Лист-результат книги типа документа: таблица `ФайлBinary` — вывод запроса,
# поэтому её заполняет модель Python (эталон PQ сверен на восьми комплектах).
RESULT_SHEET = "ФайлBinary"
# Вид модели для листа-результата книги типа.
RESULT_MODELS: dict[str, str] = {VOR: "vor", SPEC: "so"}
# Листы книги ВОР+СО, которые заполняет Python: лист (он же таблица) -> вид модели.
VOR_SO_RESULTS: tuple[tuple[str, str], ...] = (
    ("Связь_ВОР_СО", "link"),
    ("Пересечение", "crossing"),
    ("Только_в_СО", "only_so"),
    ("Только_в_ВОР", "only_vor"),
)
# Вид значения столбца «ДатаИзм»: серийный номер Excel со стилем даты, как в шаблонах.
DATE_KINDS = {"ДатаИзм": "date"}


# Лист книги с данными документов: Power Query читает его вместо CSV (этап 4).
DATA_SHEET = "ДанныеДокументов"
# Служебные столбцы листа и вид значения: ключ строки эталона, файл, таблица и метаданные комплекта.
DATA_COLUMNS: tuple[tuple[str, str], ...] = (
    ("КлючФайла", "text"),
    ("ИмяФайла", "text"),
    ("Таблица", "int"),
    ("ШифрПроекта", "text"),
    ("НомИзмПроекта", "int"),
    ("ДатаИзм", "date"),
)


class QueryBuildError(Exception):
    pass


def _col_letter(index: int) -> str:
    return workbook.col_letter(index)


def _project_doc_code(row: dict[str, Any]) -> str:
    """Шифр без типа документа: `…-СС.ВОР` -> `…-СС` (как в шаблоне)."""
    code = row.get("doc_code") or ""
    doc_type = row.get("doc_type") or ""
    suffix = "." + doc_type
    if doc_type and code.upper().endswith(suffix.upper()):
        code = code[: -len(suffix)]
    return code


def data_table(connection: Any, file_ids: list[int]) -> tuple[list[str], list[dict[str, Any]]]:
    """Столбцы и строки листа `ДанныеДокументов`: по строке на строку таблиц документов.

    Столбцы — служебные (`DATA_COLUMNS`) и шапки документов в порядке первого появления.
    Значения не преобразуются, их разбирает запрос (`fnReadTable`), поэтому вывод PQ
    совпадает с прежним чтением CSV. `КлючФайла` — `<ИдФайла>_table_<N>`: из него
    запрос строит `ИдСтроки`.
    """
    columns = [name for name, _ in DATA_COLUMNS]
    service = set(columns)
    rows: list[dict[str, Any]] = []
    for file_id in dict.fromkeys(int(i) for i in file_ids or []):
        document = database.get_file_by_id(connection, int(file_id))
        if document is None:
            continue
        kit = kits.kit_info(document)
        head = {
            "ИмяФайла": document.get("filename") or "",
            "ШифрПроекта": kit["kit_code"] or _project_doc_code(document),
            # Как в списке файлов: шифр, номер и дата изменения — комплекта, если документ в папке комплекта.
            "НомИзмПроекта": kit["kit_revision"] if kits.folder_kit(document.get("path") or "") else document.get("revision"),
            "ДатаИзм": kit["kit_date"] or document.get("revision_date"),
        }
        for table in documents_store.load_tables(connection, int(file_id)):
            headers = [str(name or "").strip() for name in (table.get("headers") or [])]
            for name in headers:
                if name in service:
                    raise QueryBuildError("шапка «%s» совпадает со служебным столбцом листа «%s»"
                                          % (name, DATA_SHEET))
                if name and name not in columns:
                    columns.append(name)
            for item in documents_store.load_rows(connection, int(table["id"])):
                record = dict(head, Таблица=int(table["table_no"]),
                              КлючФайла=table_key(int(file_id), table["table_no"]))
                for name, value in zip(headers, item.get("cells") or []):
                    if name:
                        record.setdefault(name, value)
                rows.append(record)
    return columns, rows


def list_rows(connection: Any, file_row: dict[str, Any]) -> list[dict[str, Any]]:
    """Строки списка для одного файла: по одной на каждую таблицу документа в БД."""
    rows = []
    # Шифр, номер и дата изменения — комплекта (путь + дата изменения из штампа),
    # а не сырые значения штампа: так ВОР и СО одного комплекта дают один ключ связи.
    kit = kits.kit_info(file_row)
    for table in documents_store.load_tables(connection, int(file_row["id"])):
        table_no = int(table["table_no"])
        rows.append({
            **file_row,
            "file_id": file_row.get("id"),
            "project_doc_code": kit["kit_code"] or _project_doc_code(file_row),
            # Без папки шифра номер изменения остаётся как в штампе (может быть не числом).
            "revision": kit["kit_revision"] if kits.folder_kit(file_row.get("path") or "") else file_row.get("revision"),
            "revision_date": kit["kit_date"] or file_row.get("revision_date"),
            "kit_key": (kit["kit_code"], kit["kit_revision"], str(kit["kit_date"] or "")[:10]),
            "key": table_key(int(file_row["id"]), table_no),
            "table_no": table_no,
            "load": 1,
        })
    return rows


def _cell(ref: str, kind: str, value: Any, date_style: int = _DATE_STYLE) -> str:
    return workbook.cell(ref, kind, value, date_style)


def _sheet_path(zf: zipfile.ZipFile, sheet_name: str) -> str:
    try:
        return workbook.sheet_path(zf, sheet_name)
    except workbook.WorkbookError as exc:
        raise QueryBuildError(f"В шаблоне нет листа «{sheet_name}»: {exc}") from exc


def _table_path(zf: zipfile.ZipFile, sheet_file: str, table_name: str) -> str:
    try:
        return workbook.table_path(zf, sheet_file, table_name)
    except workbook.WorkbookError as exc:
        raise QueryBuildError(str(exc)) from exc


_LIST_COLUMNS = tuple(name for name, _field, _kind in COLUMNS)
_LIST_KINDS = {name: kind for name, _field, kind in COLUMNS}
_LIST_KEYS = {name: field for name, field, _kind in COLUMNS}
# Ширина новых столбцов списка; существующие (A–E) остаются как в шаблоне.
_LIST_WIDTHS = {5: 30, 6: 60, 7: 10, 8: 14, 9: 14, 10: 14, 11: 8, 12: 9, 13: 16, 14: 10, 15: 66, 16: 66, 17: 10}


def _rewrite_table(xml: str, header_row: int, count: int, last_row: int) -> str:
    return workbook.rewrite_table(xml, _LIST_COLUMNS, header_row, last_row)


def _rewrite_sheet(xml: str, header_row: int, rows: list[dict[str, Any]], date_style: int = _DATE_STYLE) -> str:
    return workbook.rewrite_sheet(xml, _LIST_COLUMNS, header_row, rows, _LIST_KINDS, _LIST_KEYS,
                                  date_style, _LIST_WIDTHS)


def collect_variants(
    connection: Any,
    file_ids: list[int],
    roles: list[str],
    aliases: dict[str, str] | None = None,
) -> tuple[dict[str, list[str]], list[str]]:
    """Варианты шапки по ролям: заголовки таблиц документов, сопоставленные с каноническими именами.

    Сопоставление делает Python (`find_best_match`: справочник синонимов, затем
    нечёткий поиск), Excel потом ищет в справочнике точное совпадение с шапкой
    документа. Возвращает {роль: [вариант, ...]} и список заголовков без роли.
    """
    aliases = aliases or {}
    ignored = header_dictionary.ignored_keys(connection)
    found: dict[str, list[str]] = {}
    unresolved: list[str] = []
    seen: dict[str, str | None] = {}
    for file_id in dict.fromkeys(int(i) for i in file_ids or []):
        row = database.get_file_by_id(connection, int(file_id))
        if row is None:
            continue
        for headers in _document_headers(connection, row):
            for header in (str(cell or "").strip() for cell in headers):
                if not header or database.synonym_key(header) in ignored:
                    continue  # решено игнорировать всегда: остаётся под сырым именем
                if header not in seen:
                    seen[header] = _resolve_role(connection, header, roles, aliases)
                role = seen[header]
                if role is None:
                    if header not in unresolved:
                        unresolved.append(header)
                elif header not in found.setdefault(role, []):
                    found[role].append(header)
    return found, unresolved


def _resolve_role(connection: Any, header: str, roles: list[str], aliases: dict[str, str]) -> str | None:
    match = find_best_match(connection, header)
    if match["requires_manual_review"] or not match["suggested_canonical"]:
        return None
    role = aliases.get(match["suggested_canonical"], match["suggested_canonical"])
    return role if role in roles else None


def _looks_like_data_row(cells: list[str]) -> bool:
    """Первая ячейка «шапки» — число: скорее всего, это строка данных."""
    return bool(cells) and bool(re.fullmatch(r"\d+([.,]\d+)?", cells[0]))


def _document_headers(connection: Any, row: dict[str, Any]) -> list[list[str]]:
    """Шапки таблиц документа из БД (`document_tables`)."""
    tables = documents_store.load_tables(connection, int(row["id"]))
    return [list(table["headers"]) for table in tables
            if any(str(name or "").strip() for name in table["headers"])]


def analyze_headers(
    file_ids: list[int],
    db_path: str | None = None,
    templates: dict[str, dict[str, str]] | None = None,
) -> dict[str, Any]:
    """Заголовки выбранных файлов, для которых нет роли (до сборки книги).

    Возвращает {"roles": [...], "unresolved": [{header, count, suspicious, files:
    [{id, filename, column}], candidates: [{canonical, score}]}]}. Роли — столбцы
    справочника шаблона и роли, заведённые пользователем.
    """
    templates = templates or TEMPLATES
    connection = database.init_db(db_path)
    try:
        ignored = header_dictionary.ignored_keys(connection)
        extra = header_dictionary.user_roles(connection)
        items: dict[str, dict[str, Any]] = {}
        all_roles: list[str] = []
        for file_id in dict.fromkeys(int(i) for i in file_ids or []):
            row = database.get_file_by_id(connection, file_id)
            if row is None or row.get("doc_type") not in templates:
                continue
            spec = templates[row["doc_type"]]
            if not spec.get("ref_sheet"):
                continue
            roles = _template_roles(spec) + [r for r in extra if r not in _template_roles(spec)]
            all_roles.extend(r for r in roles if r not in all_roles)
            aliases = ROLE_ALIASES.get(row["doc_type"]) or {}
            for first in _document_headers(connection, row):
                suspicious = _looks_like_data_row([c for c in first if c])
                for column, header in enumerate(first, 1):
                    if not header or database.synonym_key(header) in ignored:
                        continue
                    if _resolve_role(connection, header, roles, aliases) is not None:
                        continue
                    item = items.setdefault(header, {"header": header, "count": 0, "suspicious": False,
                                                    "files": []})
                    item["count"] += 1
                    item["suspicious"] = item["suspicious"] or suspicious
                    entry = {"id": file_id, "filename": row.get("filename"),
                             "path": row.get("path") or "", "column": column}
                    if entry not in item["files"]:
                        item["files"].append(entry)
        unresolved = list(items.values())
        for item in unresolved:
            item["candidates"] = header_dictionary.suggest(connection, item["header"], all_roles)
        return {"roles": all_roles, "unresolved": unresolved}
    finally:
        connection.close()


def _template_roles(spec: dict[str, str]) -> list[str]:
    """Роли шаблона: столбцы таблицы справочника колонок (первая строка листа)."""
    import openpyxl

    wb = openpyxl.load_workbook(spec["path"], read_only=True)
    try:
        ws = wb[spec["ref_sheet"]]
        return [c for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True)) if c]
    finally:
        wb.close()


def _table_columns(table_xml: str) -> list[str]:
    return workbook.table_columns(table_xml)


def _existing_variants(template: str, sheet: str, roles: list[str], header_row: int) -> dict[str, list[str]]:
    """Варианты, уже записанные в шаблоне (читаем значения, книгу не меняем)."""
    import openpyxl

    wb = openpyxl.load_workbook(template, read_only=True, data_only=True)
    try:
        ws = wb[sheet]
        result: dict[str, list[str]] = {role: [] for role in roles}
        for row in ws.iter_rows(min_row=header_row + 1, max_col=len(roles), values_only=True):
            for role, value in zip(roles, row):
                text = str(value).strip() if value is not None else ""
                if text and text not in result[role]:
                    result[role].append(text)
        return result
    finally:
        wb.close()


def _rewrite_reference(sheet_xml: str, table_xml: str, header_row: int, roles: list[str],
                       variants: dict[str, list[str]]) -> tuple[str, str]:
    """Таблица справочника: строка заголовка (роли) и по строке на номер варианта."""
    depth = max([len(v) for v in variants.values()] + [1])
    span = f'spans="1:{len(roles)}"'
    kept = [
        m.group(0) for m in re.finditer(r'<row\b[^>]*\br="(\d+)"[^>]*?(?:/>|>.*?</row>)', sheet_xml, re.DOTALL)
        if int(re.search(r'\br="(\d+)"', m.group(0)).group(1)) < header_row
    ]
    header = "".join(_cell(f"{_col_letter(i)}{header_row}", "text", r) for i, r in enumerate(roles))
    body = [f'<row r="{header_row}" {span}>{header}</row>']
    for offset in range(depth):
        number = header_row + 1 + offset
        cells = "".join(
            _cell(f"{_col_letter(i)}{number}", "text", variants.get(r, [])[offset] if offset < len(variants.get(r, [])) else None)
            for i, r in enumerate(roles)
        )
        body.append(f'<row r="{number}" {span}>{cells}</row>')
    data = "<sheetData>" + "".join(kept) + "".join(body) + "</sheetData>"
    last = f"{_col_letter(len(roles) - 1)}{header_row + depth}"
    sheet_xml = re.sub(r"<sheetData\b.*?</sheetData>|<sheetData\s*/>", lambda _m: data, sheet_xml, count=1, flags=re.DOTALL)
    sheet_xml = re.sub(r"<dimension\b[^>]*/>", f'<dimension ref="A1:{last}"/>', sheet_xml, count=1)
    ref = f"A{header_row}:{last}"
    table_xml = re.sub(r'(<table\b[^>]*?\bref=")[^"]*(")', lambda m: m.group(1) + ref + m.group(2), table_xml, count=1)
    table_xml = re.sub(r"<autoFilter\b[^>]*/>", f'<autoFilter ref="{ref}"/>', table_xml, count=1)
    old_roles = _table_columns(table_xml)
    new_roles = [r for r in roles if r not in old_roles]
    if new_roles:
        top = max([int(i) for i in re.findall(r'<tableColumn\b[^>]*?\bid="(\d+)"', table_xml)] + [0])
        added = "".join(
            f'<tableColumn id="{top + n}" name="{escape(r, {chr(34): "&quot;"})}"/>'
            for n, r in enumerate(new_roles, 1)
        )
        table_xml = table_xml.replace("</tableColumns>", added + "</tableColumns>", 1)
        table_xml = re.sub(r'(<tableColumns\b[^>]*\bcount=")\d+', lambda m: m.group(1) + str(len(roles)),
                           table_xml, count=1)
    return sheet_xml, table_xml


def fill_template(
    template: str,
    output: str,
    rows: list[dict[str, Any]],
    sheet: str,
    table: str,
    reference: dict[str, Any] | None = None,
) -> None:
    """Копирует шаблон в `output` и заменяет строки таблицы `table` на листе `sheet`.

    `reference` (необязательно): {"sheet", "table", "variants": {роль: [вариант]}}.
    Варианты добавляются к уже записанным в справочнике шаблона.
    """
    if not rows:
        raise QueryBuildError("Нет строк для списка")
    if not os.path.isfile(template):
        raise QueryBuildError(f"Шаблон не найден: {template}")
    os.makedirs(os.path.dirname(os.path.abspath(output)), exist_ok=True)
    tmp = output + ".tmp"
    try:
        with zipfile.ZipFile(template) as src:
            sheet_file = _sheet_path(src, sheet)
            table_file = _table_path(src, sheet_file, table)
            table_xml = src.read(table_file).decode("utf-8")
            ref = re.search(r'<table\b[^>]*?\bref="[A-Z]+(\d+):', table_xml)
            if not ref:
                raise QueryBuildError("Не удалось прочитать диапазон таблицы")
            header_row = int(ref.group(1))
            styles_xml, date_style = None, _DATE_STYLE
            if "xl/styles.xml" in src.namelist():
                styles_xml, date_style = _add_date_style(src.read("xl/styles.xml").decode("utf-8"))
            new_sheet = _rewrite_sheet(src.read(sheet_file).decode("utf-8"), header_row, rows, date_style)
            new_table = _rewrite_table(table_xml, header_row, len(rows), header_row + len(rows))
            replaced = {sheet_file: new_sheet, table_file: new_table}
            if reference:
                ref_sheet_file = _sheet_path(src, reference["sheet"])
                ref_table_file = _table_path(src, ref_sheet_file, reference["table"])
                ref_table_xml = src.read(ref_table_file).decode("utf-8")
                ref_head = re.search(r'<table\b[^>]*?\bref="[A-Z]+(\d+):', ref_table_xml)
                if not ref_head:
                    raise QueryBuildError("Не удалось прочитать диапазон справочника колонок")
                ref_row = int(ref_head.group(1))
                table_roles = _table_columns(ref_table_xml)
                variants = _existing_variants(template, reference["sheet"], table_roles, ref_row)
                # Роли, заведённые пользователем, добавляются столбцами справочника.
                roles = table_roles + [r for r in reference.get("extra_roles", []) if r not in table_roles]
                for role in roles:
                    variants.setdefault(role, [])
                for role, names in reference["variants"].items():
                    for name in names:
                        if role in variants and name not in variants[role]:
                            variants[role].append(name)
                replaced[ref_sheet_file], replaced[ref_table_file] = _rewrite_reference(
                    src.read(ref_sheet_file).decode("utf-8"), ref_table_xml, ref_row, roles, variants)
            if styles_xml is not None:
                replaced["xl/styles.xml"] = styles_xml
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    if info.filename in replaced:
                        data = replaced[info.filename].encode("utf-8")
                    dst.writestr(info, data)
        os.replace(tmp, output)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def _add_date_style(styles_xml: str) -> tuple[str, int]:
    return workbook.add_date_style(styles_xml)


def _safe_folder(name: Any) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", str(name or "")).strip(" .")
    return cleaned or "без-шифра"


def kit_folder_name(code: Any, revision: Any = 0, kit_date: Any = "") -> str:
    """Папка книг комплекта: `<шифр>_Изм<N>_<дата>` (ТЗ на переработку, этап 4)."""
    try:
        number = int(str(revision).strip() or 0)
    except ValueError:
        number = 0
    parts = [_safe_folder(code or "без-шифра"), f"Изм{number}"]
    date = str(kit_date or "")[:10]
    if date:
        parts.append(_safe_folder(date))
    return "_".join(parts)


def collect_kit_rows(
    connection: Any, file_ids: list[int], templates: dict[str, dict[str, str]] | None = None
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Выделенные документы по комплектам.

    Возвращает список `{'kit_id', 'code', 'revision', 'date', 'by_type', 'ids_by_type',
    'file_ids'}` и пропуски (нет данных в БД). Типы без шаблона пропускаются молча.
    """
    templates = templates or TEMPLATES
    groups: dict[tuple, dict[str, Any]] = {}
    skipped: list[dict[str, Any]] = []
    for file_id in dict.fromkeys(int(i) for i in file_ids or []):
        row = database.get_file_by_id(connection, file_id)
        if row is None:
            continue
        if row.get("doc_type") not in templates:
            continue
        if not documents_store.load_tables(connection, file_id):
            skipped.append({"id": file_id, "filename": row.get("filename"),
                            "reason": "нет сохранённых данных"})
            continue
        info = kits.kit_info(row)
        key = (info.get("kit_code") or "", int(info.get("kit_revision") or 0),
               str(info.get("kit_date") or ""))
        group = groups.setdefault(key, {
            "kit_id": row.get("kit_id"),
            "code": key[0], "revision": key[1], "date": key[2],
            "by_type": {}, "ids_by_type": {}, "file_ids": [],
        })
        if group["kit_id"] is None:
            group["kit_id"] = row.get("kit_id")
        group["file_ids"].append(int(file_id))
        group["ids_by_type"].setdefault(row["doc_type"], []).append(int(file_id))
        for item in list_rows(connection, row):
            group["by_type"].setdefault(row["doc_type"], []).append(item)
    return list(groups.values()), skipped


def _template_paths(types: set[str], templates: dict[str, dict[str, str]],
                    vor_so: dict[str, Any] | None = None) -> dict[str, str]:
    """Шаблоны, нужные для книг этих типов (вид книги -> путь).

    `vor_so` передаётся, только когда собирается общая книга: она нужна, если
    среди типов есть и ВОР, и СО.
    """
    paths = {kind: templates[kind]["path"] for kind in types if kind in templates}
    if vor_so is not None and {VOR, SPEC} <= types:
        paths[vor_so.get("label") or versions.VOR_SO] = vor_so["path"]
    return paths


def _check_template_versions(paths: dict[str, str]) -> dict[str, str]:
    """Сверка версий шаблонов до сборки (ТЗ п. 10.2): рассинхрон — `QueryBuildError`."""
    try:
        return versions.require_templates(paths)
    except versions.VersionError as exc:
        raise QueryBuildError(str(exc)) from exc


def _stamp_versions(book: dict[str, Any], templates_by_kind: dict[str, str]) -> dict[str, Any]:
    """Версии алгоритма и шаблона в словарь книги — их сохраняет `reports`."""
    kind = book.get("doc_type")
    book["algorithm_version"] = versions.algorithm_version(kind)
    book["template_version"] = templates_by_kind.get(kind)
    return book


def build_kit_books(
    groups: list[dict[str, Any]],
    out_dir: str = QUERIES_DIR,
    templates: dict[str, dict[str, str]] | None = None,
    db_path: str | None = None,
    now: datetime | None = None,
    vor_so: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Книги по комплектам: папка на комплект, книги на тип и общая `ВОР+СО`."""
    templates = templates or TEMPLATES
    vor_so = vor_so or VOR_SO_TEMPLATE
    required: dict[str, str] = {}
    for group in groups:
        types = set(group["by_type"])
        paths = _template_paths(types, templates, vor_so if {VOR, SPEC} <= types else None)
        for kind, path in paths.items():
            required.setdefault(kind, path)
    templates_by_kind = _check_template_versions(required)
    stamp = (now or datetime.now()).strftime("%Y%m%d_%H%M%S")
    books: list[dict[str, Any]] = []
    for group in groups:
        folder = os.path.join(out_dir, kit_folder_name(group["code"], group["revision"], group["date"]))
        os.makedirs(folder, exist_ok=True)
        by_type = group["by_type"]
        if VOR in by_type and SPEC in by_type:
            built = _build_vor_so(by_type, templates, vor_so, folder, stamp, db_path, group.get("file_ids"))
        else:
            built = [
                _build_type_book(doc_type, rows, templates,
                                 os.path.join(folder, f"{doc_type}_{stamp}.xlsx"), db_path)
                for doc_type, rows in by_type.items()
            ]
        for book in built:
            _stamp_versions(book, templates_by_kind)
            book["kit_id"] = group.get("kit_id")
            book["kit_folder"] = folder
            book["kit"] = {"code": group["code"], "revision": group["revision"],
                           "date": group["date"]}
            books.append(book)
    return books


def build_queries(
    file_ids: list[int],
    db_path: str | None = None,
    templates: dict[str, dict[str, str]] | None = None,
    out_dir: str | None = None,
    now: datetime | None = None,
    mode: str = MODE_BY_TYPE,
    vor_so: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Формирует по одной книге на каждый тип документа, для которого есть шаблон.

    В книгу типа попадают документы всех выбранных комплектов. В режиме
    `MODE_VOR_SO` из ВОР и СО выбранных файлов собирается одна общая книга.

    Файлы других типов и файлы без сохранённых данных пропускаются и попадают в
    `skipped` с причиной.
    """
    templates = templates or TEMPLATES
    out_dir = out_dir or QUERIES_DIR
    stamp = (now or datetime.now()).strftime("%Y%m%d_%H%M%S")
    by_type: dict[str, list[dict[str, Any]]] = {}
    skipped: list[dict[str, Any]] = []
    connection = database.init_db(db_path)
    try:
        for file_id in dict.fromkeys(int(i) for i in file_ids or []):
            row = database.get_file_by_id(connection, file_id)
            if row is None:
                continue
            reason = None
            if row.get("doc_type") not in templates:
                reason = "нет шаблона для типа «%s»" % (row.get("doc_type") or "не определён")
            elif not documents_store.load_tables(connection, file_id):
                reason = "у файла нет сохранённых данных (сначала «Сохранить»)"
            if reason:
                skipped.append({"id": file_id, "filename": row.get("filename"), "reason": reason})
                continue
            for item in list_rows(connection, row):
                # Все документы типа — в одну книгу; комплект (шифр, изм., дата)
                # остаётся в столбцах ШифрПроекта/НомИзмПроекта/ДатаИзм.
                by_type.setdefault(row["doc_type"], []).append(item)
    finally:
        connection.close()

    if mode == MODE_VOR_SO:
        spec = vor_so or VOR_SO_TEMPLATE
        templates_by_kind = _check_template_versions(_template_paths(set(by_type), templates, spec))
        books = _build_vor_so(by_type, templates, spec, out_dir, stamp, db_path,
                              [int(i) for i in file_ids or []])
        return {"books": [_stamp_versions(book, templates_by_kind) for book in books],
                "skipped": skipped}
    if mode != MODE_BY_TYPE:
        raise QueryBuildError(f"Неизвестный режим: {mode}")

    templates_by_kind = _check_template_versions(_template_paths(set(by_type), templates))
    books = []
    for doc_type, rows in by_type.items():
        output = os.path.join(out_dir, f"{doc_type}_{stamp}.xlsx")
        books.append(_stamp_versions(_build_type_book(doc_type, rows, templates, output, db_path),
                                     templates_by_kind))
    return {"books": books, "skipped": skipped}


def _build_type_book(doc_type: str, rows: list[dict[str, Any]], templates: dict[str, dict[str, str]],
                     output: str, db_path: str | None) -> dict[str, Any]:
    """Книга одного типа документа из его шаблона: список файлов, справочник колонок и лист-результат.

    Лист `ФайлBinary` заполняет модель Python, автообновление запросов при открытии снимается.
    """
    spec = templates[doc_type]
    kit_keys = list(dict.fromkeys(r["kit_key"] for r in rows))
    reference, unresolved = None, []
    if spec.get("ref_sheet"):
        reference, unresolved = _reference_for(spec, doc_type, rows, db_path)
    fill_template(spec["path"], output, rows, spec["sheet"], spec["table"], reference)
    data_rows = _fill_data_sheet(output, rows, db_path)
    _fill_result_sheet(output, RESULT_SHEET, RESULT_SHEET, RESULT_MODELS[doc_type],
                       [int(r["file_id"]) for r in rows], db_path)
    workbook.disable_refresh_on_load(output)
    return {"doc_type": doc_type, "path": os.path.abspath(output),
            "kits": [{"code": k[0], "revision": k[1], "date": k[2]} for k in kit_keys],
            "files": len({r["file_id"] for r in rows}), "rows": len(rows),
            "data_rows": data_rows,
            "unresolved_headers": unresolved,
            "ambiguous_versions": find_ambiguous_versions(rows)}


def _build_vor_so(by_type: dict[str, list[dict[str, Any]]], templates: dict[str, dict[str, str]],
                    vor_so: dict[str, Any], out_dir: str, stamp: str, db_path: str | None,
                    file_ids: list[int] | None = None) -> list[dict[str, Any]]:
    """Три файла с общим временем в имени: ВОР_, СО_ (по своим шаблонам) и общая книга, которая их читает.

    Книга ВОР+СО - копия шаблона ВОР+СО; в таблицу «Параметры» записываются имена книг ВОР и СО (они лежат в той же
    папке), листы `Ошибки`, `Связь_ВОР_СО`, `Пересечение`, `Только_в_СО` и `Только_в_ВОР` заполняются моделью Python,
    автообновление запросов при открытии снимается. Книги возвращаются в порядке ВОР, СО, ВОР+СО.
    """
    vor_rows, so_rows = by_type.get(VOR, []), by_type.get(SPEC, [])
    missing = [name for name, rows in (("ВОР", vor_rows), ("СО", so_rows)) if not rows]
    if missing:
        raise QueryBuildError("Для книги ВОР+СО нужны выбранные файлы с данными обоих типов; нет: " + ", ".join(missing))
    paths = {doc_type: os.path.join(out_dir, f"{doc_type}_{stamp}.xlsx") for doc_type in (VOR, SPEC)}
    vor_book = _build_type_book(VOR, vor_rows, templates, paths[VOR], db_path)
    so_book = _build_type_book(SPEC, so_rows, templates, paths[SPEC], db_path)
    output = os.path.join(out_dir, f"{vor_so.get('label', 'ВОР+СО')}_{stamp}.xlsx")
    set_parameters(vor_so["path"], output, vor_so["params_sheet"],
                   {vor_so["params_cells"][t]: os.path.basename(p) for t, p in paths.items()})
    rows = vor_rows + so_rows
    kit_keys = list(dict.fromkeys(r["kit_key"] for r in rows))
    documents = file_ids if file_ids is not None else [r["file_id"] for r in rows]
    errors = _fill_errors_sheet(output, documents, db_path)
    link = _model_rows("link", documents, db_path)
    for sheet, kind in VOR_SO_RESULTS:
        preset = link if kind == "link" else None
        _fill_result_sheet(output, sheet, sheet, kind, documents, db_path, preset=preset)
    # сводную считает Python (`core.pivot`) по тем же строкам связи: модель данных
    # и части сводной таблицы из копии шаблона снимаются, Excel при сборке не нужен
    pivot_rows = (pivot.write_book(output, link[1], link[0])
                  if workbook.has_sheet(output, pivot.SHEET) else 0)
    workbook.drop_data_model(output)
    workbook.disable_refresh_on_load(output)
    vor_so_book = {"doc_type": vor_so.get("label", "ВОР+СО"), "path": os.path.abspath(output),
                     "kits": [{"code": k[0], "revision": k[1], "date": k[2]} for k in kit_keys],
                     "files": len({r["file_id"] for r in rows}), "rows": len(rows),
                     "rows_by_type": {VOR: len(vor_rows), SPEC: len(so_rows)},
                     "errors": errors, "pivot_rows": pivot_rows,
                     "unresolved_headers": [], "ambiguous_versions": []}
    return [vor_book, so_book, vor_so_book]


def _book_table_columns(book: str, sheet: str, table: str) -> list[str]:
    """Столбцы таблицы `table` на листе `sheet` — набор, который уже есть в книге."""
    with zipfile.ZipFile(book) as archive:
        sheet_file = workbook.sheet_path(archive, sheet)
        table_file = workbook.table_path(archive, sheet_file, table)
        return workbook.table_columns(archive.read(table_file).decode("utf-8"))


def _model_rows(kind: str, file_ids: list[int],
                db_path: str | None) -> tuple[list[str], list[list[Any]]]:
    """Строки модели Python для листа книги: столбцы и значения (без записи в книгу)."""
    connection = database.init_db(db_path)
    try:
        columns, rows = pq_build(kind, connection, list(file_ids))
    finally:
        connection.close()
    return list(columns), list(rows)


def _fill_result_sheet(book: str, sheet: str, table: str, kind: str,
                       file_ids: list[int], db_path: str | None,
                       preset: tuple[list[str], list[list[Any]]] | None = None) -> int:
    """Лист-результат (таблица запроса) заполняется моделью Python — эталоном PQ.

    Модель сверена с запросами книги на восьми комплектах (`docs/pq_parity.md`),
    поэтому книга открывается с готовыми данными: автообновление запросов при
    открытии выключает `workbook.disable_refresh_on_load`. Запрос в шаблоне
    остаётся, и «Обновить все» в Excel перезапишет лист тем же набором строк.

    Столбцы берутся из таблицы книги: у таблиц-запросов в них лежат
    `queryTableFieldId`, и добавлять столбцы из кода нельзя — Excel такую книгу
    не открывает (0x800A03EC). Столбцы модели, которых в шаблоне ещё нет,
    попадут на лист после обновления шаблона запросами. `preset` — строки,
    посчитанные заранее (их же берёт сводная, `core.pivot`), чтобы не считать
    модель дважды. Возвращает число строк.
    """
    if preset is None:
        columns, rows = _model_rows(kind, file_ids, db_path)
    else:
        columns, rows = preset
        columns, rows = list(columns), list(rows)
    existing = _book_table_columns(book, sheet, table)
    if existing and existing != columns:
        rows = [row if isinstance(row, dict) else dict(zip(columns, row)) for row in rows]
        columns = existing
    try:
        workbook.fill_table(book, sheet, table, columns, rows, kinds=DATE_KINDS)
    except workbook.WorkbookError as exc:
        raise QueryBuildError(f"лист «{sheet}»: {exc}") from exc
    return len(rows)


def _fill_data_sheet(book: str, rows: list[dict[str, Any]], db_path: str | None) -> int:
    """Лист `ДанныеДокументов` книги: строки документов, которые читают запросы PQ.

    Заменяет переходные CSV: запросы берут шапку и значения из таблицы книги. Лист
    добавляется, если его в шаблоне нет (`workbook.ensure_table`). Возвращает число строк.
    """
    connection = database.init_db(db_path)
    try:
        columns, data = data_table(connection, [int(r["file_id"]) for r in rows])
    finally:
        connection.close()
    kinds = {name: kind for name, kind in DATA_COLUMNS}
    try:
        workbook.ensure_table(book, DATA_SHEET, DATA_SHEET, columns)
        workbook.fill_table(book, DATA_SHEET, DATA_SHEET, columns, data, kinds=kinds)
    except workbook.WorkbookError as exc:
        raise QueryBuildError(f"лист «{DATA_SHEET}»: {exc}") from exc
    return len(data)


def _fill_errors_sheet(book: str, file_ids: list[int], db_path: str | None) -> int:
    """Лист `Ошибки` книги ВОР+СО: замечания модели Python (`pq_model.sheets`).

    Модель сверена с запросом `Ошибки` на восьми комплектах (`docs/pq_parity.md`).
    Запрос в шаблоне остаётся: «Обновить все» в Excel перезапишет лист тем же
    набором строк, автообновление при открытии выключено. Возвращает число замечаний.
    """
    connection = database.init_db(db_path)
    try:
        columns, rows = pq_sheets.build("errors", connection, list(file_ids))
    finally:
        connection.close()
    try:
        workbook.fill_table(book, ERRORS_SHEET, ERRORS_SHEET, list(columns), rows,
                            kinds=DATE_KINDS)
    except workbook.WorkbookError as exc:
        raise QueryBuildError(f"лист «{ERRORS_SHEET}»: {exc}") from exc
    return len(rows)


def set_parameters(template: str, output: str, sheet: str, values: dict[str, str]) -> None:
    """Копия книги, в которой на листе `sheet` текстовые ячейки `values` (адрес -> текст) получают новые значения."""
    tmp = output + ".tmp"
    os.makedirs(os.path.dirname(os.path.abspath(output)), exist_ok=True)
    try:
        with zipfile.ZipFile(template) as src:
            sheet_file = _sheet_path(src, sheet)
            xml = src.read(sheet_file).decode("utf-8")
            for address, value in values.items():
                # ячейка может быть inlineStr (сборка скриптом) или shared string (книгу пересохранил Excel)
                pattern = re.compile(rf'<c r="{address}"((?:\s[^>]*?)?)(?:/>|>.*?</c>)', re.S)
                if not pattern.search(xml):
                    raise QueryBuildError(f"В шаблоне книги ВОР+СО нет ячейки {address} на листе «{sheet}»")

                def _replace(m: re.Match, value: str = value, address: str = address) -> str:
                    style = re.search(r'\ss="\d+"', m.group(1) or "")
                    return (f'<c r="{address}"{style.group(0) if style else ""} t="inlineStr">'
                            f'<is><t xml:space="preserve">{escape(value)}</t></is></c>')

                xml = pattern.sub(_replace, xml, count=1)
            with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    if info.filename == sheet_file:
                        data = xml.encode("utf-8")
                    dst.writestr(info, data)
        os.replace(tmp, output)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def _kit_label(kit_key: tuple) -> str:
    """Часть имени книги: шифр_Изм<N>_<дата> без символов, запрещённых в именах файлов."""
    code, revision, date_text = kit_key
    label = f"{code}_Изм{revision}" + (f"_{str(date_text)[:10]}" if date_text else "")
    return re.sub(r'[\\/:*?"<>|\s]+', "_", label).strip("_") or "комплект"


def find_ambiguous_versions(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Файлы с одинаковой версией (шифр, номер изменения, дата изменения).

    По такой тройке ВОР связывается с СО; если у неё больше одного файла, связь
    неоднозначна: пользователь должен выбрать нужный файл или убрать лишний.
    """
    groups: dict[tuple, dict[int, str]] = {}
    for r in rows:
        key = (r.get("project_doc_code") or "", str(r.get("revision") or ""), str(r.get("revision_date") or "")[:10])
        groups.setdefault(key, {})[r["file_id"]] = r.get("filename") or ""
    return [
        {"doc_code": k[0], "revision": k[1], "revision_date": k[2],
         "files": [{"id": i, "filename": n} for i, n in files.items()]}
        for k, files in groups.items() if len(files) > 1
    ]


def _reference_for(spec: dict[str, str], doc_type: str, rows: list[dict[str, Any]],
                   db_path: str | None) -> tuple[dict[str, Any], list[str]]:
    """Варианты шапки для справочника колонок по таблицам документов из списка."""
    template_roles = _template_roles(spec)
    file_ids = list(dict.fromkeys(r["file_id"] for r in rows))
    connection = database.init_db(db_path)
    try:
        extra = [r for r in header_dictionary.user_roles(connection) if r not in template_roles]
        variants, unresolved = collect_variants(
            connection, file_ids, template_roles + extra, ROLE_ALIASES.get(doc_type))
    finally:
        connection.close()
    return {"sheet": spec["ref_sheet"], "table": spec["ref_table"], "variants": variants,
            "extra_roles": extra}, unresolved
