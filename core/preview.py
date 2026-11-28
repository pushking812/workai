"""Лёгкий просмотр docx и xlsx: содержимое файла превращается в HTML.

Окно просмотра (`api/viewer.py`) показывает результат, не запуская Word и
Excel. В разметку попадает только HTML, собранный здесь, поэтому весь текст
документа экранируется.

Ограничения «лёгкого» режима: картинки и вертикальные объединения ячеек в
docx не рендерятся, у формул xlsx берётся кэшированное значение, объём
вывода ограничен (`MAX_ROWS`, `MAX_COLS`, `MAX_CHARS`). Старый `.doc`
читается только после конвертации Word в `.docx` (кэш `data/converted`).
"""

from __future__ import annotations

import datetime as dt
import html
import os
import re
from typing import Any, Iterator

MAX_ROWS = 1000
MAX_COLS = 60
MAX_CHARS = 400_000
MAX_CELL_CHARS = 200

DOC_EXTENSIONS = (".doc",)
DOCX_EXTENSIONS = (".docx",)
XLSX_EXTENSIONS = (".xlsx",)
# Тот же кэш, что у разбора документов (`core/documents_import`).
CONVERTED_DIR = os.path.join("data", "converted")

# Заголовки Word: «Heading 1» в английском шаблоне, «Заголовок 1» в русском.
HEADING_RE = re.compile(r"^(?:heading|заголовок)\s*(\d)$")
TITLE_STYLES = {"title", "название"}


def build_preview(path: str) -> dict[str, Any]:
    """Содержимое файла для окна просмотра.

    Успех: `{"status": "ok", "title", "kind", "html" | "sheets", "notices"}`.
    Ошибка: `{"status": "error", "title", "message"}` — окно показывает текст.
    """
    target = str(path or "").strip()
    title = os.path.basename(target) if target else ""
    if not target:
        return _error("", "Путь к файлу не указан")
    if not os.path.isfile(target):
        return _error(title, "Файл не найден: " + target)
    ext = os.path.splitext(target)[1].lower()
    try:
        if ext in DOC_EXTENSIONS:
            return _doc(target, title)
        if ext in DOCX_EXTENSIONS:
            return _docx(target, title)
        if ext in XLSX_EXTENSIONS:
            return _xlsx(target, title)
    except Exception as exc:  # noqa: BLE001 — битый файл не должен ронять окно
        return _error(title, "Не удалось прочитать файл: " + str(exc))
    return _error(title, "Просмотр поддерживает только .doc, .docx и .xlsx")


def _error(title: str, message: str) -> dict[str, Any]:
    return {"status": "error", "title": title, "message": message}


def _fallback(title: str, message: str) -> dict[str, Any]:
    """Ошибка с просьбой открыть файл программой по умолчанию (старый `.doc`)."""
    return {**_error(title, message), "fallback": True}


def _ok(title: str, kind: str, **payload: Any) -> dict[str, Any]:
    data: dict[str, Any] = {"status": "ok", "title": title, "kind": kind}
    data.update(payload)
    return data


def _esc(text: str) -> str:
    return html.escape(str(text), quote=False)


# ---------- docx ----------


def _doc(path: str, title: str) -> dict[str, Any]:
    """Старый `.doc`: Word конвертирует его в `.docx` (кэш `data/converted`)."""
    from core.doc_converter import read_doc_stamp_source  # noqa: PLC0415

    try:
        source = read_doc_stamp_source(path, CONVERTED_DIR)
    except OSError as exc:
        return _fallback(title, f"Старый формат .doc: не удалось прочитать файл ({exc})")
    if (not source or not os.path.isfile(source)
            or os.path.splitext(source)[1].lower() not in DOCX_EXTENSIONS):
        return _fallback(title, "Старый формат .doc: Word недоступен — откройте файл в Word")
    return _docx(source, title)


def _docx(path: str, title: str) -> dict[str, Any]:
    from docx import Document  # noqa: PLC0415 — импорт только при просмотре
    from docx.table import Table  # noqa: PLC0415
    from docx.text.paragraph import Paragraph  # noqa: PLC0415

    document = Document(path)
    parts: list[str] = []
    size = 0
    truncated = False
    list_items: list[str] = []

    def flush_list() -> None:
        if list_items:
            parts.append("<ul>" + "".join(list_items) + "</ul>")
            list_items.clear()

    for block in _docx_blocks(document, Paragraph, Table):
        if isinstance(block, Paragraph):
            is_list = _paragraph_is_list(block)
            chunk = _paragraph_html(block, is_list)
            if not chunk:
                continue
            if is_list:
                list_items.append(chunk)
            else:
                flush_list()
                parts.append(chunk)
        else:
            flush_list()
            chunk = _table_html(block)
            if not chunk:
                continue
            parts.append(chunk)
        size += len(chunk)
        if size > MAX_CHARS:
            truncated = True
            break
    flush_list()

    notices: list[str] = []
    if truncated:
        notices.append("Документ большой: показано частично.")
    content = "".join(parts)
    if not content:
        return _ok(title, "docx", html="", notices=["В документе нет текста для просмотра."])
    return _ok(title, "docx", html=content, notices=notices)


def _docx_blocks(document: Any, paragraph_cls: Any, table_cls: Any) -> Iterator[Any]:
    """Абзацы и таблицы в порядке документа (картинки и разрывы пропускаются)."""
    from docx.oxml.ns import qn  # noqa: PLC0415

    body = document.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield paragraph_cls(child, document)
        elif child.tag == qn("w:tbl"):
            yield table_cls(child, document)


def _paragraph_is_list(paragraph: Any) -> bool:
    props = paragraph._p.pPr
    if props is not None and props.numPr is not None:
        return True
    name = _style_name(paragraph)
    return "list" in name or "список" in name


def _style_name(paragraph: Any) -> str:
    style = paragraph.style
    name = getattr(style, "name", "") if style is not None else ""
    return str(name or "").strip().lower()


def _heading_level(paragraph: Any) -> int:
    name = _style_name(paragraph)
    match = HEADING_RE.match(name)
    if match:
        return max(1, min(int(match.group(1)), 6))
    return 1 if name in TITLE_STYLES else 0


def _runs_html(paragraph: Any) -> str:
    chunks: list[str] = []
    for run in paragraph.runs:
        text = _esc(run.text)
        if not text:
            continue
        if run.bold:
            text = f"<strong>{text}</strong>"
        if run.italic:
            text = f"<em>{text}</em>"
        if run.underline:
            text = f"<u>{text}</u>"
        chunks.append(text)
    return "".join(chunks)


def _paragraph_text_html(paragraph: Any) -> str:
    text = paragraph.text or ""
    if not text.strip():
        return ""
    # Гиперссылки и поля не попадают в `paragraph.runs` — берём текст абзаца.
    return _runs_html(paragraph) or _esc(text)


def _paragraph_html(paragraph: Any, is_list: bool) -> str:
    inner = _paragraph_text_html(paragraph)
    if not inner:
        return ""
    if is_list:
        return f"<li>{inner}</li>"
    level = _heading_level(paragraph)
    if level:
        return f"<h{level}>{inner}</h{level}>"
    return f"<p>{inner}</p>"


def _table_html(table: Any) -> str:
    rows: list[str] = []
    for index, row in enumerate(table.rows):
        cells: list[str] = []
        previous = None
        for cell in row.cells:
            element = cell._tc
            if element is previous:
                # Горизонтальное объединение: python-docx отдаёт одну ячейку на слот.
                continue
            previous = element
            span = max(1, int(getattr(cell, "grid_span", 1) or 1))
            tag = "th" if index == 0 else "td"
            span_attr = f' colspan="{span}"' if span > 1 else ""
            cells.append(f"<{tag}{span_attr}>{_cell_html(cell)}</{tag}>")
        if cells:
            rows.append("<tr>" + "".join(cells) + "</tr>")
    if not rows:
        return ""
    return '<table class="docx-table">' + "".join(rows) + "</table>"


def _cell_html(cell: Any) -> str:
    """Содержимое ячейки: текст абзацев и таблицы внутри ячейки по порядку.

    `cell.text` отдаёт только абзацы, поэтому состав комплекта, набранный
    таблицей внутри ячейки («Спецификация … в составе:»), раньше не показывался.
    """
    if not getattr(cell, "tables", None):
        return _esc(_cell_text(cell.text))
    parts: list[str] = []
    texts: list[str] = []
    for block in cell.iter_inner_content():
        if hasattr(block, "rows"):
            if texts:
                parts.append("<br>".join(texts))
                texts = []
            chunk = _table_html(block)
            if chunk:
                parts.append(chunk)
            continue
        text = _cell_text(block.text)
        if text:
            texts.append(_esc(text))
    if texts:
        parts.append("<br>".join(texts))
    return "".join(parts)


# ---------- xlsx ----------


def _xlsx(path: str, title: str) -> dict[str, Any]:
    from openpyxl import load_workbook  # noqa: PLC0415 — импорт только при просмотре

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheets: list[dict[str, Any]] = []
        notices: list[str] = []
        size = 0
        filled = False
        for sheet in workbook.worksheets:
            rows, cut_rows, cut_cols = _sheet_rows(sheet)
            if cut_rows:
                notices.append(f"Лист «{sheet.title}»: показано первых строк — {MAX_ROWS}.")
            if cut_cols:
                notices.append(f"Лист «{sheet.title}»: показано первых колонок — {MAX_COLS}.")
            table = _sheet_html(rows) if rows else ""
            sheets.append({"name": sheet.title, "html": table, "empty": not rows})
            if table:
                filled = True
                size += len(table)
                if size > MAX_CHARS:
                    notices.append(f"Книга большая: листы после «{sheet.title}» не показаны.")
                    break
        if not filled:
            return _ok(title, "xlsx", sheets=sheets, notices=["Все листы пусты."])
        return _ok(title, "xlsx", sheets=sheets, notices=notices)
    finally:
        workbook.close()


def _sheet_rows(sheet: Any) -> tuple[list[list[str]], bool, bool]:
    """Непустые строки листа: (строки, строки обрезаны, колонки обрезаны)."""
    rows: list[list[str]] = []
    cut_rows = False
    cut_cols = False
    for index, values in enumerate(sheet.iter_rows(values_only=True)):
        if index >= MAX_ROWS:
            cut_rows = True
            break
        values = values or ()
        if len(values) > MAX_COLS:
            cut_cols = True
        cells = [_cell_text(value) for value in values[:MAX_COLS]]
        while cells and not cells[-1]:
            cells.pop()
        if cells:
            rows.append(cells)
    return rows, cut_rows, cut_cols


def _sheet_html(rows: list[list[str]]) -> str:
    parts: list[str] = []
    for index, cells in enumerate(rows):
        tag = "th" if index == 0 else "td"
        parts.append("<tr>" + "".join(f"<{tag}>{_esc(value)}</{tag}>" for value in cells) + "</tr>")
    return '<table class="sheet-table">' + "".join(parts) + "</table>"


def _cell_text(value: Any) -> str:
    """Значение ячейки как текст: даты в формате DD.MM.YYYY, числа без хвостов."""
    if value is None:
        return ""
    if isinstance(value, dt.datetime):
        if (value.hour, value.minute, value.second) == (0, 0, 0):
            text = value.strftime("%d.%m.%Y")
        else:
            text = value.strftime("%d.%m.%Y %H:%M")
    elif isinstance(value, dt.date):
        text = value.strftime("%d.%m.%Y")
    elif isinstance(value, dt.time):
        text = value.strftime("%H:%M")
    elif isinstance(value, bool):
        text = "Да" if value else "Нет"
    elif isinstance(value, int):
        text = str(value)
    elif isinstance(value, float):
        text = str(int(value)) if value.is_integer() else f"{value:.10f}".rstrip("0").rstrip(".")
        if not text or text in ("-0", "0"):
            text = f"{value:g}"
    else:
        text = str(value)
    # Переносы строк и лишние пробелы в ячейке «лёгкому» просмотру не нужны.
    text = " ".join(text.split())
    if len(text) > MAX_CELL_CHARS:
        text = text[: MAX_CELL_CHARS - 1] + "…"
    return text
