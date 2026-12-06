"""Парсеры документов: извлечение таблиц и реквизитов из DOCX."""

from core.parsers.docx_parser import (
    cell_parts,
    clean_cell_text,
    extract_headers,
    extract_tables_from_docx,
    extract_tables_with_lines,
    is_numbering_row,
)
from core.parsers.doc_codes import parse_doc_code
from core.parsers.stamp_parser import (
    parse_revision_date,
    parse_stamp,
)

__all__ = [
    "cell_parts",
    "clean_cell_text",
    "extract_headers",
    "extract_tables_from_docx",
    "extract_tables_with_lines",
    "is_numbering_row",
    "parse_doc_code",
    "parse_revision_date",
    "parse_stamp",
]
