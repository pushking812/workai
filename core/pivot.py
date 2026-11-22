"""Лист `Сводная` без сводной таблицы: значения считает Python.

Структура повторяет сводную на модели данных (`scripts/merged_pivot.ps1`), но без
дублей объёмов (решение 2026-11-22):

  работа (пункт ВОР)        `СуммаВОР` — объём ВОР, один раз на работу;
  ├ материал (позиция СО)   `СуммаСО` — учтённый объём СО, статус пары, справочно;
  └ строка СО (пункт СО)    учтённый объём этой строки СО.

`ШифрПроекта` становится первым уровнем, только если в книге больше одного шифра
(объединённая книга): в книге комплекта шифр один и уровня нет. Группировка строк —
Excel «Структура» (`outlineLevel`), поэтому сводная таблица, модель данных и сам
Excel при сборке не нужны.

Меры считаются по правилам DAX из `docs/vor_so.md`:
- `СуммаВОР` = сумма `КолВо × ВОР_УчтеноОдинРаз` по строкам работы;
- `СуммаСО` = сумма `СО_КолВо × СО_УчтеноОдинРаз`, пусто, если `Сумма(Сравнимо) = 0`;
- `СтатусСвязи` = различные `СтатусПары` через `" | "`;
- `СправочноСО` = полный объём СО для статуса «операция над тем же материалом»
  (`СО_Справочно`), по одной строке СО: дубли по `(СО_ИмяФайла, СО_Строка)` не считаются.
Текст чисел — как у DAX `FORMAT`: пробел между группами, запятая в дробях, у чисел
меньше единицы ведущий пробел (так их показывает сводная Excel).
"""

from __future__ import annotations

from typing import Any, Iterable, Mapping, Sequence

from core import workbook

SHEET = "Сводная"
HEADERS = ("Названия строк", "СуммаВОР", "СуммаСО", "СтатусСвязи", "СправочноСО")
WIDTHS = (62, 16, 16, 34, 16)
HEADER_HEIGHT = 30
# Имена ключей строки связи (`core.pq_model.link_table.COLUMNS`).
COL_WORK = "НаименованиеРабот"
COL_MATERIAL = "СО_НаименованиеИТехХар"
COL_PROJECT = "ШифрПроекта"
STYLE_PLAN = {
    "header": {"bold": True, "color": "FFFFFFFF", "fill": "FF1F4E78",
               "horizontal": "center", "vertical": "center"},
    "project": {"bold": True, "fill": "FF9DC3E6", "vertical": "top"},
    "work": {"bold": True, "fill": "FFDDEBF7", "vertical": "top"},
    "work_amount": {"bold": True, "fill": "FFDDEBF7", "horizontal": "right", "vertical": "top"},
    "material": {"indent": 1, "vertical": "top"},
    "number": {"horizontal": "right", "vertical": "top"},
    "detail": {"italic": True, "indent": 2, "vertical": "top"},
    "detail_number": {"italic": True, "horizontal": "right", "vertical": "top"},
}


def _number(value: Any) -> float | None:
    """Число из значения ссылки: пусто, число или текст с пробелами и запятой."""
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return float(value)
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).replace("\xa0", "").replace(" ", "").replace(",", "."))
    except ValueError:
        return None


def format_number(value: float | None) -> str:
    """Число как DAX `FORMAT(s; "# ##0.###############")`: пробел в группах, запятая в дробях."""
    if value is None:
        return ""
    if abs(value - round(value)) < 1e-15:
        return "{:,}".format(int(round(value))).replace(",", " ")
    text = "{:.15f}".format(value).rstrip("0").rstrip(".")
    whole, _, fraction = text.partition(".")
    whole = "{:,}".format(int(whole)).replace(",", " ")
    return whole + "," + fraction


def measure_text(value: float | None, blank: bool = False) -> str:
    """Значение меры: пусто (BLANK) или текст; у чисел меньше единицы ведущий пробел."""
    if value is None or blank:
        return ""
    text = format_number(value)
    return " " + text if 0 < abs(value) < 1 else text


def _rows_as_dicts(rows: Iterable[Any], columns: Sequence[str] | None) -> list[dict[str, Any]]:
    """Строки связи словарями: списки раскладываются по `columns` (`link_table.COLUMNS`)."""
    result = []
    for row in rows:
        if isinstance(row, Mapping):
            result.append(dict(row))
        else:
            if not columns:
                raise ValueError("Для строк-списков нужны столбцы таблицы связи")
            result.append(dict(zip(columns, row)))
    return result


def _so_details(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Строки СО группы: одна запись на строку СО (файл СО + номер строки).

    В детальную строку идут объёмы, отнесённые к этой строке СО: учтённый объём СО
    (с `СО_УчтеноОдинРаз`) и справочный объём `СО_Справочно`, если он есть.
    """
    details: dict[tuple[Any, Any], dict[str, Any]] = {}
    for item in items:
        if item.get("СО_NПП") in (None, "") or not item.get("СО_ИмяФайла"):
            continue
        key = (item.get("СО_ИмяФайла"), item.get("СО_Строка"))
        entry = details.setdefault(key, {
            "СО_NПП": item.get("СО_NПП"),
            "СО_НаименованиеИТехХар": item.get(COL_MATERIAL) or "",
            "СО_ЕдИзм": item.get("СО_ЕдИзм") or "",
            "СтатусПары": item.get("СтатусПары") or "",
            "СО_КолВо": 0.0,
            "СО_Справочно": None,
        })
        entry["СО_КолВо"] += ((_number(item.get("СО_КолВо")) or 0.0)
                              * (_number(item.get("СО_УчтеноОдинРаз")) or 0.0))
        reference = _number(item.get("СО_Справочно"))
        if reference is not None and (entry["СО_Справочно"] is None
                                      or reference > entry["СО_Справочно"]):
            entry["СО_Справочно"] = reference
    return list(details.values())


def build(rows: Iterable[Any], columns: Sequence[str] | None = None) -> list[dict[str, Any]]:
    """Сводная из строк связи: проект → работы → материалы → строки СО.

    `rows` — строки таблицы `Связь_ВОР_СО` словарями или списками (тогда нужен
    `columns` — шапка `core.pq_model.link_table.COLUMNS`). Возвращает список
    проектов; если шифр один, он тоже попадает в результат (уровень строк
    добавляет `sheet_rows`, только когда проектов больше одного).
    """
    groups: dict[tuple[str, str, str], list[dict[str, Any]]] = {}
    for item in _rows_as_dicts(rows, columns):
        key = (str(item.get(COL_PROJECT) or ""), str(item.get(COL_WORK) or ""),
               str(item.get(COL_MATERIAL) or ""))
        groups.setdefault(key, []).append(item)

    projects: dict[str, dict[str, dict[str, Any]]] = {}
    for (project, work, material), items in groups.items():
        sum_vor = sum((_number(i.get("КолВо")) or 0.0) * (_number(i.get("ВОР_УчтеноОдинРаз")) or 0.0)
                      for i in items)
        sum_so = sum((_number(i.get("СО_КолВо")) or 0.0) * (_number(i.get("СО_УчтеноОдинРаз")) or 0.0)
                     for i in items)
        comparable = sum(_number(i.get("Сравнимо")) or 0.0 for i in items)
        statuses: list[str] = []
        for item in items:
            status = item.get("СтатусПары")
            if status not in (None, "", ) and status not in statuses:
                statuses.append(str(status))
        reference: dict[tuple[Any, Any], float] = {}
        for item in items:
            key_so = (item.get("СО_ИмяФайла"), item.get("СО_Строка"))
            value = _number(item.get("СО_Справочно"))
            if value is not None and (key_so not in reference or value > reference[key_so]):
                reference[key_so] = value
        reference_sum = sum(reference.values()) if reference else None

        works = projects.setdefault(project, {})
        entry = works.setdefault(work, {"НаименованиеРабот": work, "vor": 0.0, "Материалы": []})
        entry["vor"] += sum_vor
        entry["Материалы"].append({
            "СО_НаименованиеИТехХар": material,
            "СуммаСО": measure_text(sum_so, blank=not comparable),
            "СтатусСвязи": " | ".join(statuses),
            "СправочноСО": measure_text(reference_sum, blank=reference_sum is None),
            "Детали": _so_details(items),
        })

    result = []
    for project in sorted(projects):
        works = []
        for work in sorted(projects[project], key=str.lower):
            entry = projects[project][work]
            entry["Материалы"].sort(key=lambda item: item["СО_НаименованиеИТехХар"].lower())
            works.append({"НаименованиеРабот": work,
                          "СуммаВОР": measure_text(entry["vor"]),
                          "Материалы": entry["Материалы"]})
        result.append({"ШифрПроекта": project, "Работы": works})
    return result

    return " " + text if 0 < abs(value) < 1 else text



def sheet_rows(projects: Sequence[Mapping[str, Any]]) -> list[dict[str, Any]]:
    """Строки листа `Сводная`: шапка, работы, материалы, строки СО и уровни структуры.

    Уровни: работа — 0 (или 1, если проект стал уровнем строк), материал — +1,
    строка СО — +2. Заголовок группы стоит выше строк группы (`summaryBelow="0"`).
    """
    multi = len(projects) > 1
    rows: list[dict[str, Any]] = [
        {"cells": [("text", name, "header") for name in HEADERS], "height": HEADER_HEIGHT},
    ]
    for project in projects:
        base = 0
        if multi:
            rows.append({"cells": [("text", project["ШифрПроекта"], "project")], "level": 0})
            base = 1
        for work in project["Работы"]:
            rows.append({
                "cells": [("text", work["НаименованиеРабот"], "work"),
                          ("text", work["СуммаВОР"], "work_amount")],
                "level": base,
            })
            for material in work["Материалы"]:
                rows.append({
                    "cells": [("text", material["СО_НаименованиеИТехХар"], "material"),
                              ("text", "", None),
                              ("text", material["СуммаСО"], "number"),
                              ("text", material["СтатусСвязи"], None),
                              ("text", material["СправочноСО"], "number")],
                    "level": base + 1,
                })
                for detail in material["Детали"]:
                    label = "п. %s · %s" % (detail["СО_NПП"], detail["СО_НаименованиеИТехХар"])
                    if detail["СО_ЕдИзм"]:
                        label += ", %s" % detail["СО_ЕдИзм"]
                    rows.append({
                        "cells": [("text", label, "detail"),
                                  ("text", "", None),
                                  ("text", measure_text(detail["СО_КолВо"]), "detail_number"),
                                  ("text", detail["СтатусПары"], None),
                                  ("text", measure_text(detail["СО_Справочно"],
                                                        blank=detail["СО_Справочно"] is None),
                                   "detail_number")],
                        "level": base + 2,
                    })
    return rows


def write_book(path: str, rows: Iterable[Any], columns: Sequence[str] | None = None,
               sheet: str = SHEET) -> int:
    """Пишет лист `Сводная` книги значениями; возвращает число заполненных строк.

    Книга правится как zip (`core.workbook.write_values_sheet`), поэтому запросы,
    таблицы и остальные листы остаются как есть. `rows` — строки связи словарями
    или списками с шапкой `columns` (`link_table.COLUMNS`).
    """
    projects = build(rows, columns)
    values = sheet_rows(projects)
    workbook.write_values_sheet(path, sheet, values, style_plan=STYLE_PLAN,
                                widths=WIDTHS, header_height=HEADER_HEIGHT)
    return len(values) - 1


def _openpyxl_style(name: str) -> tuple[Any, Any, Any]:
    """Стиль openpyxl (шрифт, заливка, выравнивание) по имени из `STYLE_PLAN`."""
    from openpyxl.styles import Alignment, Font, PatternFill

    plan = STYLE_PLAN[name]
    font = Font(bold=plan.get("bold", False), italic=plan.get("italic", False),
                color=plan.get("color"))
    fill = PatternFill("solid", start_color=plan["fill"][2:]) if plan.get("fill") else None
    alignment = Alignment(horizontal=plan.get("horizontal"),
                          vertical=plan.get("vertical", "top"),
                          indent=plan.get("indent", 0), wrap_text=False)
    return font, fill, alignment


def write_openpyxl_sheet(sheet: Any, projects: Sequence[Mapping[str, Any]]) -> int:
    """То же на листе openpyxl (объединённая книга собирается openpyxl); возвращает число строк."""
    values = sheet_rows(projects)
    styles = {name: _openpyxl_style(name) for name in STYLE_PLAN}
    for number, row in enumerate(values, 1):
        for index, spec in enumerate(row["cells"], 1):
            _kind, value = spec[0], spec[1]
            style_name = spec[2]
            cell = sheet.cell(row=number, column=index, value=value if value != "" else None)
            if style_name and style_name in styles:
                font, fill, alignment = styles[style_name]
                cell.font = font
                if fill is not None:
                    cell.fill = fill
                cell.alignment = alignment
        sheet.row_dimensions[number].outline_level = int(row.get("level") or 0)
        if row.get("height"):
            sheet.row_dimensions[number].height = row["height"]
    for index, width in enumerate(WIDTHS, 1):
        sheet.column_dimensions[workbook.col_letter(index - 1)].width = width
    sheet.sheet_properties.outlinePr.summaryBelow = False
    sheet.freeze_panes = "A2"
    return len(values) - 1
