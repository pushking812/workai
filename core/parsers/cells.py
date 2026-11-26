"""Признаки содержимого ячеек, общие для разбора таблиц.

`- // -` («как в предыдущей строке») понимают и общая правка строк
(`core.parsers.header_profiles.expand_ditto`), и разбиение позиций кабеля
(`core.parsers.cable_positions`), поэтому правило живёт здесь — без встречных
импортов между этими модулями.
"""

from __future__ import annotations

import re

_DITTO_RE = re.compile(r"""^[-–—]\s*(?://|"|''|〃)\s*[-–—]$|^〃$""")


def is_ditto(value: str) -> bool:
    """`- // -`, `-//-`, `- " -`: «как в предыдущей строке»."""
    return bool(_DITTO_RE.match((value or "").strip()))
