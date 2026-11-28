"""Несколько позиций кабеля в одной строке журнала (`core.parsers.cable_positions`).

В журналах блок «По проекту» иногда набран в 2–3 строки: одна строка пункта
описывает несколько кабелей. До разбиения длина такой строки склеивалась
(`'87 130 84'`) и читалась как 8 713 084 м, а сводная и связь КЖ–СО получали
фиктивную марку. Здесь проверяются правила разбиения и защиты от ложных
срабатываний (длина с примечанием, перенос марки, «- // -»).
"""

from __future__ import annotations

from core.parsers.docx_parser import cell_parts
from core.parsers.header_profiles import parse_table

# Шапка журнала (вариант cable_basic): три уровня, блок «Проложен» отбрасывается.
HEADER = [
    ["Обозначение кабеля, провода", "Трасса", "Трасса", "Кабель, провод", "Кабель, провод",
     "Кабель, провод", "Кабель, провод", "Кабель, провод", "Кабель, провод"],
    ["Обозначение кабеля, провода", "Начало", "Конец", "По проекту", "По проекту", "По проекту",
     "Проложен", "Проложен", "Проложен"],
    ["Обозначение кабеля, провода", "Начало", "Конец", "Марка", "Кол, число и сечение жил",
     "Длина, м", "Марка", "Кол, число и сечение жил", "Длина, м"],
]
DESIGN, START, END, MARK, SECTION, LENGTH = 0, 1, 2, 3, 4, 5


def _build(data: list[dict[int, list[str]]]):
    """Таблица журнала: шапка и строки, где ячейка — список строк документа."""
    table = [list(row) for row in HEADER]
    lines = [[[cell] for cell in row] for row in HEADER]
    for values in data:
        cells = [""] * len(HEADER[0])
        parts: list[list[str]] = [[] for _ in cells]
        for index, items in values.items():
            parts[index] = list(items)
            cells[index] = " ".join(items)
        table.append(cells)
        lines.append(parts)
    return table, lines


def _row(values: list[tuple[str, str, str]]) -> dict[int, list[str]]:
    """Строка: [(марка, жильность, длина), …] плюс обозначение, начало и конец.

    Пустые значения в ячейке — это отсутствие строки в ней (в docx пустой абзац
    не даёт куска текста), поэтому из списков они выбрасываются.
    """
    return {
        DESIGN: ["3061/5"], START: ["Пом. 1.16.3, ЩРО-4-1, QF6"],
        END: ["Эскалат. зона правая, рабочее освещение, Гр.1"],
        MARK: [item[0] for item in values if item[0]],
        SECTION: [item[1] for item in values if item[1]],
        LENGTH: [item[2] for item in values if item[2]],
    }



def test_multi_position_row_splits_by_length():
    """Три позиции в строке — три строки со своими маркой, жильностью и длиной."""
    table, lines = _build([_row([
        ("ПвБПнг(А)-HF", "5х2,5", "87"),
        ("ППГнг(А)-HF", "5х2,5", "130"),
        ("ППГнг(А)-HF", "3х2,5", "84"),
    ])])
    parsed = parse_table(table, cell_lines=lines)
    assert parsed.position_splits == []
    rows = [dict(zip(parsed.headers, row)) for row in parsed.rows]
    assert [row["КабельПровод|ПоПроекту|ДлинаМ"] for row in rows] == ["87", "130", "84"]
    assert [row["КабельПровод|ПоПроекту|Марка"] for row in rows] == [
        "ПвБПнг(А)-HF", "ППГнг(А)-HF", "ППГнг(А)-HF"]
    assert [row["КабельПровод|ПоПроекту|КолЧислоИСечЖил"] for row in rows] == [
        "5х2,5", "5х2,5", "3х2,5"]
    # Обозначение и трасса повторяются: позиции относятся к тому же пункту.
    assert {row["ОбозначениеКабеляПро"] for row in rows} == {"3061/5"}
    assert {row["Трасса|Начало"] for row in rows} == {"Пом. 1.16.3, ЩРО-4-1, QF6"}


def test_single_mark_repeats_for_each_position():
    """Марка одной строкой, жильность и длина — двумя: две позиции с одной маркой."""
    table, lines = _build([_row([("ППГнг(А)-HF", "3х1,5", "49"), ("", "2х1,5", "6")])])
    parsed = parse_table(table, cell_lines=lines)
    rows = [dict(zip(parsed.headers, row)) for row in parsed.rows]
    assert len(rows) == 2
    assert [row["КабельПровод|ПоПроекту|Марка"] for row in rows] == ["ППГнг(А)-HF", "ППГнг(А)-HF"]
    assert [row["КабельПровод|ПоПроекту|ДлинаМ"] for row in rows] == ["49", "6"]



def test_length_with_note_is_not_split():
    """`13` + `+ 4 м в алюмин. коробке` — не позиции: строка остаётся как есть."""
    table, lines = _build([_row([("F/UTP Cat 5e", "4х2х0,52", "13"),
                                 ("", "", "+ 4 м в алюмин. коробке")])])
    parsed = parse_table(table, cell_lines=lines)
    assert len(parsed.rows) == 1
    assert parsed.position_splits == [
        "строка «3061/5»: длина набрана с примечанием — строка не разбита"]


def test_wrapped_mark_with_single_length_is_not_split():
    """Марка перенесена на две строки, длина одна — делить нечего, строка одна."""
    table, lines = _build([_row([("ПуГВнг(А)-LS цвет", "", ""),
                                 ("красный", "1х1,5", "0,5")])])
    parsed = parse_table(table, cell_lines=lines)
    assert len(parsed.rows) == 1
    assert parsed.position_splits == []


def test_mark_lines_mismatch_length_is_not_split():
    """Три строки марки на две длины — неоднозначно: строка остаётся как есть."""
    table, lines = _build([_row([("ПвБПнг(А)-HF", "5х2,5", "60"),
                                 ("ППГнг(А)-HF", "5х2,5", "130"),
                                 ("ППГнг(А)-HF", "", "")])])
    parsed = parse_table(table, cell_lines=lines)
    assert len(parsed.rows) == 1
    assert parsed.position_splits == [
        "строка «3061/5»: число строк марки или жильности не совпало с длиной — строка не разбита"]


def test_ditto_in_multi_position_row_is_not_split():
    """`- // -` в позициях: `expand_ditto` подставил бы значение чужой строки."""
    table, lines = _build([_row([("- // -", "1х1,5", "10"), ("- // -", "1х1,5", "20")])])
    parsed = parse_table(table, cell_lines=lines)
    assert len(parsed.rows) == 1
    assert parsed.position_splits == [
        "строка «3061/5»: в позициях стоит «- // -» — строка не разбита"]


def test_line_break_inside_paragraph_is_a_value():
    """Ручной перенос в Word (`<w:br/>`) приходит внутри абзаца и делит значение."""
    assert cell_parts(["60\n130", "55"]) == ["60", "130", "55"]
    # Так ячейку отдаёт разбор документа: три значения, два абзаца.
    table, lines = _build([{
        DESIGN: ["3061/5"], START: ["Щит"], END: ["Светильник"],
        MARK: ["ПвБПнг(А)-HF"], SECTION: ["5х2,5"], LENGTH: ["60", "130", "55"],
    }])
    table[-1][LENGTH] = "60 130 55"
    parsed = parse_table(table, cell_lines=lines)
    rows = [dict(zip(parsed.headers, row)) for row in parsed.rows]
    assert [row["КабельПровод|ПоПроекту|ДлинаМ"] for row in rows] == ["60", "130", "55"]
    assert {row["КабельПровод|ПоПроекту|Марка"] for row in rows} == {"ПвБПнг(А)-HF"}


def test_row_shorter_than_header_is_not_split():
    """Строка короче шапки (пустые хвостовые ячейки) — не разбивается и не падает.

    Индексы ролей берутся из шапки, а строка может быть короче: колонки длины в
    ней нет, значит и позиций нет — `expand_positions` оставляет строку как есть.
    """
    table, lines = _build([_row([("ПвБПнг(А)-HF", "5х2,5", "87"),
                                 ("ППГнг(А)-HF", "3х2,5", "84")])])
    table[-1] = table[-1][:4]
    lines[-1] = lines[-1][:4]
    parsed = parse_table(table, cell_lines=lines)
    assert len(parsed.rows) == 1
    assert parsed.position_splits == []


def test_vor_table_is_not_split():
    """Плоская таблица ВОР к колонкам журнала не относится — строки не меняются."""
    table = [["№", "Наименование", "Кол-во"], ["1", "Работа", "5"]]
    lines = [[["№"], ["Наименование"], ["Кол-во"]], [["1"], ["Работа"], ["5"]]]
    parsed = parse_table(table, cell_lines=lines)
    assert len(parsed.rows) == 1
    assert parsed.position_splits == []
