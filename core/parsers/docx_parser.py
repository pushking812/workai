"""Парсер DOCX: извлечение таблиц и сборка шапки (Этап 1.3).

Особенности реальных ВОР:
* шапка бывает многострочной, внутри одной ячейки заголовок разбит на
  несколько абзацев (`["№", "п/п"]` -> `"№ п/п"`);
* вторая строка шапки часто содержит нумерацию колонок (`1, 2, 3, ...`);
* над колонками встречаются строки-группы (`Оборудование`, `Подсистема ...`),
  объединённые по горизонтали.
"""

from __future__ import annotations

import os
import re
import shutil
import tempfile
import zipfile
from dataclasses import dataclass
from typing import Any

from docx2python import docx2python
from lxml import etree

from core.transformer.schema_analyzer import normalize_header

HEADER_SCAN_DEPTH = 3
MEDIA_RE = re.compile(r"^-+media/[^-]+-+")
# docx2python ставит `--` перед абзацем-элементом списка; в самом документе его нет.
# Режем только маркер в начале строки: `ГР--10.02` остаётся как есть.
LIST_MARKER_RE = re.compile(r"^--(?=\s|$)[ \t ]*", re.MULTILINE)
# Гиперссылка приходит от docx2python разметкой (`<a href="url">текст</a>`,
# `docx_text.py`), в самом документе разметки нет: в ячейке остаётся только
# текст ссылки. Разметка бывает и разорванной между прогонами
# (`<a href="...">Legran</a>d`), поэтому текст ссылки сохраняется как есть.
HTML_LINK_RE = re.compile(r"""<a\s[^<>]*>(.*?)</a\s*>""", re.IGNORECASE | re.DOTALL)
HTML_LINK_TAG_RE = re.compile(r"""</?a(?:\s[^<>]*)?/?>""", re.IGNORECASE)


def _flatten_parts(cell: Any) -> list[str]:
    """Листья ячейки docx2python как строки (абзац может быть вложен глубже)."""
    if cell is None:
        return []
    if isinstance(cell, (list, tuple)):
        parts: list[str] = []
        for item in cell:
            parts.extend(_flatten_parts(item))
        return parts
    return [str(cell)]


def _clean_line(text: str) -> str:
    """Одна строка ячейки без разметки, переносов и лишних пробелов."""
    text = MEDIA_RE.sub("", text)
    text = LIST_MARKER_RE.sub("", text)
    text = HTML_LINK_RE.sub(r"\1", text)
    text = HTML_LINK_TAG_RE.sub("", text)
    text = text.replace("\u00a0", " ")
    text = re.sub(r"[\r\n\t]+", " ", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def cell_parts(cell: Any) -> list[str]:
    """Куски текста ячейки: абзацы и строки внутри абзаца, почищенные поштучно.

    Разметка, которую добавляет docx2python (гиперссылки `<a href="…">`),
    снимается: в ячейке остаётся только текст ссылки. Разбивка на строки нужна
    там, где одна ячейка содержит несколько значений (несколько позиций кабеля
    в строке журнала): `'87'`, `'130'`, `'84'`. Ручной перенос в Word
    (`<w:br/>`) приходит внутри абзаца через `\\n` и тоже делит значение.
    """
    parts: list[str] = []
    for piece in _flatten_parts(cell):
        for line in piece.split("\n"):
            cleaned = _clean_line(line)
            if cleaned:
                parts.append(cleaned)
    return parts


def clean_cell_text(cell: Any) -> str:
    """Склеивает куски ячейки в одну строку без переносов и табуляций."""
    return " ".join(cell_parts(cell))


DOCX_MAIN_PART = "word/document.xml"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % W_NS
# Ячейки строки вложенной таблицы разделяются так же, как в книгах отчётов
# разделяются соседние значения одной ячейки (`core.parsers.cable_positions`).
NESTED_CELL_SEPARATOR = " | "
# Каждая строка вложенной таблицы — своя строка ячейки. В XML разделителем служит
# U+2063 (невидимый разделитель), а не `\n`: XML не хранит переводы строк внутри
# `<w:t>`, а `cell_parts` режет значения по `\n` (ручной перенос Word). После
# склейки кусков ячейки маркер превращается в `\n`.
NESTED_LINE_BREAK = "\u2063"
FLAT_TEMP_PREFIX = "docx_flat_"


def _nested_table_lines(table: Any) -> list[str]:
    """Строки таблицы, вложенной в ячейку, как текст: ячейки через ` | `."""
    lines: list[str] = []
    for row in table.findall(W + "tr"):
        cells: list[str] = []
        for cell in row.findall(W + "tc"):
            paragraphs = [
                "".join(node.text or "" for node in paragraph.iter(W + "t"))
                for paragraph in cell.iter(W + "p")
            ]
            text = " ".join(part.strip() for part in paragraphs if part and part.strip())
            if text:
                cells.append(re.sub(r"\s+", " ", text))
        line = NESTED_CELL_SEPARATOR.join(cells)
        if line.strip():
            lines.append(line)
    return lines


def flatten_nested_tables(file_path: str) -> str | None:
    """Копия docx, где таблицы внутри ячеек заменены абзацами текста.

    `docx2python` не умеет таблицу внутри ячейки: внешняя таблица рвётся на
    несколько таблиц-кусков, а хвост строки с количествами уезжает в следующий
    кусок (`data/reports`, id 10142 — «05 СКОИ Спецификация … V5-ПЕЧАТЬ.doc»).
    Поэтому перед разбором вложенные таблицы превращаются в абзацы «ячейка | …»
    внутри той же ячейки: внешняя таблица читается целиком, состав комплекта
    остаётся текстом в наименовании.

    Возвращает путь к временной копии или `None`, если вложенных таблиц нет
    (тогда разбор идёт по исходному файлу). Каталог копии удаляет вызывающий.
    """
    try:
        with zipfile.ZipFile(file_path) as archive:
            if DOCX_MAIN_PART not in archive.namelist():
                return None
            root = etree.fromstring(archive.read(DOCX_MAIN_PART))
            nested = []
            for table in root.iter(W + "tbl"):
                parent = table.getparent()
                while parent is not None and parent.tag != W + "tbl":
                    parent = parent.getparent()
                if parent is not None:
                    nested.append(table)
            if not nested:
                return None
            for table in nested:
                holder = table.getparent()
                position = list(holder).index(table)
                for offset, line in enumerate(_nested_table_lines(table)):
                    paragraph = etree.Element(W + "p")
                    run = etree.SubElement(paragraph, W + "r")
                    etree.SubElement(run, W + "t").text = NESTED_LINE_BREAK + line
                    holder.insert(position + offset, paragraph)
                holder.remove(table)
            document = etree.tostring(
                root, xml_declaration=True, encoding="UTF-8", standalone=True
            )
            work_dir = tempfile.mkdtemp(prefix=FLAT_TEMP_PREFIX)
            target = os.path.join(work_dir, "flat.docx")
            with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as out:
                for item in archive.infolist():
                    data = archive.read(item.filename)
                    if item.filename == DOCX_MAIN_PART:
                        data = document
                    out.writestr(item, data)
            return target
    except (OSError, KeyError, ValueError, etree.XMLSyntaxError, zipfile.BadZipFile):
        # Битую или не-docx копию не делаем: разбор пойдёт прежним путём.
        return None


def _remove_flat_copy(path: str | None) -> None:
    """Удаляет временную копию `flatten_nested_tables` вместе с каталогом."""
    if not path:
        return
    shutil.rmtree(os.path.dirname(path), ignore_errors=True)


def _read_tables(file_path: str) -> list[list[list[list[str]]]]:
    """Таблицы документа кусками ячеек: [Таблица][Строка][Ячейка][Абзац]."""
    flat = flatten_nested_tables(file_path)
    try:
        document = docx2python(flat or file_path)
    except Exception:
        # Копия не должна остаться, если файл не открылся.
        _remove_flat_copy(flat)
        raise
    try:
        tables: list[list[list[list[str]]]] = []
        # body: [таблица][строка][ячейка][абзац]; абзацы вне таблиц — это
        # «таблицы» 1x1, их отбрасывает _looks_like_table.
        for table in _as_list(document.body):
            if not _looks_like_table(table):
                continue
            rows = [[cell_parts(cell) for cell in row] for row in table]
            if any(any(parts for parts in row) for row in rows):
                tables.append(rows)
        return tables
    finally:
        close = getattr(document, "close", None)
        if callable(close):
            close()
        _remove_flat_copy(flat)



def _cell_text(parts: list[str]) -> str:
    """Куски ячейки в одну строку: строки вложенной таблицы — с переносом.

    Обычные абзацы склеиваются пробелом (как и раньше). Куски, пришедшие из
    таблицы внутри ячейки, помечены `NESTED_LINE_BREAK`: каждый из них остаётся
    отдельной строкой значения.
    """
    text = " ".join(parts)
    if NESTED_LINE_BREAK not in text:
        return text
    lines = [line.strip() for line in text.split(NESTED_LINE_BREAK)]
    return "\n".join(line for line in lines if line)


def extract_tables_with_lines(
    file_path: str,
) -> tuple[list[list[list[str]]], list[list[list[list[str]]]]]:
    """Таблицы документа: склеенный текст ячеек и их разбивка на строки.

    Первый элемент — прежний вид `[Таблица][Строка][Ячейка]` (текст через
    пробел), второй — `[Таблица][Строка][Ячейка][Абзац]` для тех мест, где
    важно, что ячейка набрана в несколько строк (`core.parsers.cable_positions`).
    """
    parts = _read_tables(file_path)
    tables = [[[_cell_text(cell) for cell in row] for row in table] for table in parts]
    # Маркер строк вложенной таблицы — только для склейки: в абзацах ячейки
    # (разбор позиций кабеля) он не нужен.
    lines = [
        [[[part.replace(NESTED_LINE_BREAK, "") for part in cell] for cell in row] for row in table]
        for table in parts
    ]
    return tables, lines


def extract_tables_from_docx(file_path: str) -> list[list[list[str]]]:
    """Возвращает все таблицы документа: [Таблица][Строка][Ячейка]."""
    return extract_tables_with_lines(file_path)[0]


def _as_list(value: Any) -> list:
    return value if isinstance(value, list) else []


def _looks_like_table(table: Any) -> bool:
    if not isinstance(table, list) or not table:
        return False
    if not all(isinstance(row, list) for row in table):
        return False
    return len(table[0]) > 1 or len(table) > 1


def _is_empty_row(row: list[str]) -> bool:
    return not any(cell for cell in row)


def is_numbering_row(row: list[str], width: int | None = None) -> bool:
    """Строка нумерации колонок: `1, 2, 3, ...` по возрастанию."""
    cells = [cell for cell in row if cell]
    if len(cells) < 2:
        return False
    numbers: list[int] = []
    for cell in cells:
        text = cell.strip().rstrip(".").strip()
        if not text.isdigit() or len(text) > 3:
            return False
        numbers.append(int(text))
    total = width if width is not None else len(row)
    if len(numbers) < max(2, total // 2):
        return False
    return numbers == list(range(numbers[0], numbers[0] + len(numbers)))


def _is_group_row(row: list[str], header_start: int | None = None) -> bool:
    """Строка-группа: одна заполненная ячейка, остальные пустые."""
    filled = [(index, cell) for index, cell in enumerate(row) if cell]
    if len(filled) != 1:
        return False
    index, text = filled[0]
    if index == 0:
        return False
    return len(text) >= 2


def _is_banner_row(row: list[str]) -> bool:
    """Заголовок документа на всю ширину таблицы («ВЕДОМОСТЬ ОБЪЁМОВ РАБОТ»).

    docx2python повторяет объединённую ячейку в каждой колонке; это название
    таблицы, а не уровень шапки.
    """
    if len(row) < 3 or not all(row):
        return False
    return len({cell.casefold() for cell in row}) == 1


# «1», «2.», «18)», многоуровневые «41.1», «82.3»
POSITION_NUMBER_RE = re.compile(r"^\d+(\.\d+)*[.)]?$")


def _is_data_row(row: list[str]) -> bool:
    """Строка данных: первая заполненная ячейка — номер позиции («1», «2.», «41.2»)."""
    for cell in row:
        if cell:
            return POSITION_NUMBER_RE.match(cell.strip()) is not None
    return False


def _next_is_data(table: list[list[str]], index: int, width: int) -> bool:
    """Следующая непустая строка после `index` — строка данных."""
    for row in table[index + 1:index + 4]:
        padded = list(row) + [""] * (width - len(row))
        if not _is_empty_row(padded):
            return _is_data_row(padded)
    return False


def _collapse_repeats(parts: list[str]) -> list[str]:
    """Убирает подряд идущие одинаковые уровни шапки (объединённые ячейки)."""
    out: list[str] = []
    for part in parts:
        if not out or out[-1].casefold() != part.casefold():
            out.append(part)
    return out


LEVEL_SEPARATOR = "|"


@dataclass
class HeaderScan:
    """Результат разбора шапки до склейки уровней."""

    levels: list[list[str]]  # уровни каждой колонки (сырые, без схлопывания)
    positions: list[list[int]]  # номера строк шапки, из которых взяты уровни
    header_rows: int  # сколько строк заняла шапка
    data_start: int
    hierarchical: bool  # есть объединение ячеек по горизонтали над колонками

    @property
    def width(self) -> int:
        return len(self.levels)

    def is_orphan(self, index: int) -> bool:
        """Колонка без родительских уровней: в шапке есть только последняя строка или ничего.

        Это артефакт сетки docx (лишняя ячейка в нижней строке шапки).
        """
        if not self.hierarchical or self.header_rows < 2:
            return False
        positions = self.positions[index]
        return not positions or (len(positions) == 1 and positions[0] == self.header_rows - 1)


def scan_headers(table: list[list[str]]) -> HeaderScan:
    """Находит строки шапки и раскладывает их по колонкам."""
    if not table:
        return HeaderScan([], [], 0, 0, False)

    width = max(len(row) for row in table)
    levels: list[list[str]] = [[] for _ in range(width)]
    positions: list[list[int]] = [[] for _ in range(width)]
    used_rows: list[list[str]] = []
    data_start = len(table)

    for index, row in enumerate(table[:HEADER_SCAN_DEPTH]):
        normalised = list(row) + [""] * (width - len(row))
        if _is_empty_row(normalised):
            continue
        if is_numbering_row(normalised, width):
            data_start = index + 1
            break
        if _is_data_row(normalised):
            # Без уровней это таблица-продолжение (разрыв страницы): шапки нет.
            if not any(levels):
                data_start = index
            break
        if _is_banner_row(normalised):
            continue
        if _is_group_row(normalised):
            # Строка-группа («1. Оборудование автоматики») — раздел данных, а не
            # часть шапки: в имя колонки она не входит. После уровней шапки
            # она открывает данные; до них (одиночная строка) просто пропускается.
            if any(levels):
                break
            continue
        for column, cell in enumerate(normalised):
            if cell:
                levels[column].append(cell)
                positions[column].append(len(used_rows))
        used_rows.append(normalised)
        data_start = index + 1

    # Объединённая по горизонтали ячейка над колонками docx2python повторяет
    # в каждой покрытой колонке; смотрим все строки шапки, кроме нижней.
    hierarchical = any(
        row[i] and row[i].casefold() == row[i + 1].casefold()
        for row in used_rows[:-1]
        for i in range(width - 1)
    )
    return HeaderScan(levels, positions, len(used_rows), data_start, hierarchical)


def join_levels(scan: HeaderScan, index: int) -> str:
    """Имя колонки из её уровней.

    Иерархическая шапка: каждый уровень нормализуется (`normalize_header`),
    одинаковые подряд идущие уровни схлопываются, склейка через `|`.
    Плоская шапка (многострочные заголовки): уровни через пробел как есть.
    """
    parts = scan.levels[index]
    if scan.hierarchical:
        normalised = [normalize_header(part) for part in parts]
        return LEVEL_SEPARATOR.join(_collapse_repeats([part for part in normalised if part]))

    # docx2python повторяет текст объединённой ячейки в каждой покрытой
    # колонке/строке: подряд идущие одинаковые уровни схлопываем.
    parts = _collapse_repeats(parts)
    return " ".join(parts)


def extract_headers(table: list[list[str]]) -> tuple[list[str], int]:
    """Собирает шапку таблицы и возвращает её вместе с индексом первой строки данных.

    Строка нумерации колонок отбрасывается. Строка-группа не становится
    заголовком колонки: её текст запоминается как префикс для подзаголовков,
    которые идут ниже. Если над колонками есть объединённые ячейки
    (кабельный журнал), имя колонки — нормализованные уровни через `|`:
    `КабельПровод|ПоПроекту|Марка`.
    """
    scan = scan_headers(table)
    return [join_levels(scan, index) for index in range(scan.width)], scan.data_start
