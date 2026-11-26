"""Лист `Сводная` без сводной таблицы: значения считает Python.

Структура повторяет сводную на модели данных (`scripts/merged_pivot.ps1`), но без
дублей объёмов:

  работа (пункт ВОР)        `СуммаВОР` и `СуммаСО` работы — один раз на работу;
  ├ материал (позиция СО)   `СуммаСО` — учтённый объём СО, статус пары, справочно;
  └ строка СО (пункт СО)    учтённый объём этой строки СО.

Ключ группы строк — `key_columns`: в книге комплекта это шифр (`PROJECT_KEY`), в
объединённой книге — комплект (`KIT_KEY`: шифр, номер изменения, дата), иначе
комплекты одного шифра сливались бы в одну ветку. Уровень группы пишется, только
когда групп больше одной. Группировка строк — Excel «Структура» (`outlineLevel`),
поэтому сводная таблица, модель данных и сам Excel при сборке не нужны.

Значения — числа, а не текст: формат `NUMBER_FORMAT` (пробел в группах, запятая в
дробях; локаль проекта — только ru_RU) показывает их как в исходных документах.

Отдельный вид — сводная с разделами (`build_sections`, `sheet_rows_sections`,
`write_sections`): пункты группируются по пути колонки `Раздел`
(«ОБОРУДОВАНИЕ | Шкафы»), разделы становятся уровнями «Структуры», после каждого
раздела пишется «Итог по разделу …», в конце — «Общий итог». Так собираются
сводные книг комплекта ВОР, СО и КЖ; у объединённых ВОР/СО остаётся плоская
сводная (`sheet_rows_flat`).
"""

from __future__ import annotations

import datetime as dt
from typing import Any, Iterable, Mapping, Sequence

from core import numbers, workbook

SHEET = "Сводная"
HEADERS = ("Названия строк", "СуммаВОР", "СуммаСО", "СтатусСвязи", "СправочноСО")
WIDTHS = (62, 16, 16, 34, 16)
HEADER_HEIGHT = 30
NUMBER_FORMAT = workbook.NUMBER_FORMAT
INTEGER_FORMAT = workbook.INTEGER_FORMAT
# Имена ключей строки связи (`core.pq_model.link_table.COLUMNS`).
COL_WORK = "НаименованиеРабот"
COL_MATERIAL = "СО_НаименованиеИТехХар"
COL_PROJECT = "ШифрПроекта"
COL_REVISION = "НомИзмПроекта"
COL_DATE = "ДатаИзм"
# Ключ группы строк: книга комплекта — шифр, объединённая книга — комплект.
PROJECT_KEY = (COL_PROJECT,)
KIT_KEY = (COL_PROJECT, COL_REVISION, COL_DATE)
STYLE_PLAN = {
    "header": {"bold": True, "color": "FFFFFFFF", "fill": "FF1F4E78",
               "horizontal": "center", "vertical": "center"},
    "project": {"bold": True, "fill": "FF9DC3E6", "vertical": "top"},
    "work": {"bold": True, "fill": "FFDDEBF7", "vertical": "top"},
    "number_col": {"vertical": "top"},
    "material": {"indent": 1, "vertical": "top"},
    "detail": {"italic": True, "indent": 2, "vertical": "top"},
}
# Числовые стили в двух вариантах: целым — формат без дробной части (`INTEGER_FORMAT`),
# иначе Excel оставляет на конце запятую («10,»).
NUMBER_STYLES = {
    "work_amount": {"bold": True, "fill": "FFDDEBF7", "horizontal": "right",
                    "vertical": "top"},
    "number": {"horizontal": "right", "vertical": "top"},
    "detail_number": {"italic": True, "horizontal": "right", "vertical": "top"},
}
for _name, _plan in NUMBER_STYLES.items():
    STYLE_PLAN[_name] = dict(_plan, num_fmt=NUMBER_FORMAT)
    STYLE_PLAN[_name + "_int"] = dict(_plan, num_fmt=INTEGER_FORMAT)


def as_number(value: Any) -> float | None:
    """Число из значения ссылки: пусто, число или текст с пробелами и запятой."""
    return numbers.as_number(value)


# Длина — одно число без пробелов: `'1 234 567'` в журнале означает склейку
# нескольких значений (`as_number` снял бы пробелы и получил миллионы метров).
LENGTH_TEXT_RE = numbers.LENGTH_TEXT_RE


def as_length_number(value: Any) -> float | None:
    """Число длины: одно числовое значение (`'87'`, `'0,5'`, `'1979'`).

    Правило живёт в `core.numbers` (им пользуется и разбор журнала), здесь —
    переэкспорт для отчётов: `as_number` снял бы пробелы и прочитал склейку
    `'87 130 84'` как 8 713 084 м.
    """
    return numbers.as_length_number(value)


def as_date(value: Any) -> dt.date | None:
    """Дата из значения: дата, серийный номер Excel или строка «гггг-мм-дд»."""
    if value is None or value == "" or isinstance(value, bool):
        return None
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    if isinstance(value, (int, float)):
        return dt.date(1899, 12, 30) + dt.timedelta(days=int(value))
    try:
        return dt.date.fromisoformat(str(value)[:10])
    except ValueError:
        return None


def number_style(base: str, value: Any) -> str:
    """Имя числового стиля: целому — вариант без дробей (иначе Excel пишет «10,»)."""
    if value is None:
        return base
    try:
        return base + "_int" if float(value).is_integer() else base
    except (TypeError, ValueError):
        return base


def _key_text(name: str, value: Any) -> str:
    """Часть метки группы: номер изменения — с «изм.», дата — дд.мм.гггг."""
    if value is None or value == "":
        return ""
    if name == COL_REVISION:
        return "изм. %s" % value
    if name == COL_DATE:
        day = as_date(value)
        return day.strftime("%d.%m.%Y") if day else str(value)[:10]
    return str(value)


def _key_label(key_columns: Sequence[str], item: Mapping[str, Any]) -> str:
    """Метка группы строк по `key_columns` (пустые части отбрасываются)."""
    parts = [_key_text(name, item.get(name)) for name in key_columns]
    return ", ".join(part for part in parts if part)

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
        entry["СО_КолВо"] += ((as_number(item.get("СО_КолВо")) or 0.0)
                              * (as_number(item.get("СО_УчтеноОдинРаз")) or 0.0))
        reference = as_number(item.get("СО_Справочно"))
        if reference is not None and (entry["СО_Справочно"] is None
                                      or reference > entry["СО_Справочно"]):
            entry["СО_Справочно"] = reference
    return list(details.values())


def build(rows: Iterable[Any], columns: Sequence[str] | None = None,
          key_columns: Sequence[str] = PROJECT_KEY) -> list[dict[str, Any]]:
    """Сводная из строк связи: группа (комплект или шифр) → работы → материалы → строки СО.

    `rows` — строки таблицы `Связь_ВОР_СО` словарями или списками (тогда нужен
    `columns` — шапка `core.pq_model.link_table.COLUMNS`). `key_columns` — ключ
    группы строк: `PROJECT_KEY` для книги комплекта, `KIT_KEY` для объединённой,
    чтобы комплекты одного шифра не сливались. Возвращает список групп; уровень
    строки группы добавляет `sheet_rows`, только когда групп больше одной.
    """
    groups: dict[tuple[str, str, str], list[dict[str, Any]]] = {}
    for item in _rows_as_dicts(rows, columns):
        key = (_key_label(key_columns, item), str(item.get(COL_WORK) or ""),
               str(item.get(COL_MATERIAL) or ""))
        groups.setdefault(key, []).append(item)

    collected: dict[str, dict[str, dict[str, Any]]] = {}
    for (group, work, material), items in groups.items():
        sum_vor = sum((as_number(i.get("КолВо")) or 0.0) * (as_number(i.get("ВОР_УчтеноОдинРаз")) or 0.0)
                      for i in items)
        sum_so = sum((as_number(i.get("СО_КолВо")) or 0.0) * (as_number(i.get("СО_УчтеноОдинРаз")) or 0.0)
                     for i in items)
        comparable = sum(as_number(i.get("Сравнимо")) or 0.0 for i in items)
        statuses: list[str] = []
        for item in items:
            status = item.get("СтатусПары")
            if status not in (None, "") and status not in statuses:
                statuses.append(str(status))
        reference: dict[tuple[Any, Any], float] = {}
        for item in items:
            key_so = (item.get("СО_ИмяФайла"), item.get("СО_Строка"))
            value = as_number(item.get("СО_Справочно"))
            if value is not None and (key_so not in reference or value > reference[key_so]):
                reference[key_so] = value
        reference_sum = sum(reference.values()) if reference else None

        works = collected.setdefault(group, {})
        entry = works.setdefault(work, {"НаименованиеРабот": work, "СуммаВОР": 0.0,
                                        "СуммаСО": 0.0, "ЕстьСО": False, "Материалы": []})
        entry["СуммаВОР"] += sum_vor
        if comparable:
            entry["СуммаСО"] += sum_so
            entry["ЕстьСО"] = True
        entry["Материалы"].append({
            "СО_НаименованиеИТехХар": material,
            "СуммаСО": sum_so if comparable else None,
            "СтатусСвязи": " | ".join(statuses),
            "СправочноСО": reference_sum,
            "Детали": _so_details(items),
        })

    result = []
    for group in sorted(collected):
        works = []
        for work in sorted(collected[group], key=str.lower):
            entry = collected[group][work]
            entry["Материалы"].sort(key=lambda item: item["СО_НаименованиеИТехХар"].lower())
            works.append({"НаименованиеРабот": work,
                          "СуммаВОР": entry["СуммаВОР"],
                          "СуммаСО": entry["СуммаСО"] if entry["ЕстьСО"] else None,
                          "Материалы": entry["Материалы"]})
        result.append({"Группа": group, "Работы": works})
    return result

def build_flat(records: Iterable[Mapping[str, Any]]) -> list[dict[str, Any]]:
    """Сводная одного уровня: группа → строки → сумма.

    Нужна объединённым книгам `ВОР` и `СО`: там строки не делятся на материалы и
    строки СО, поэтому каждая строка — работа ВОР или материал СО. `records` —
    `{"Группа": метка комплекта, "Строка": наименование, "Объём": значение}`.
    """
    sums: dict[str, dict[str, float]] = {}
    for record in records:
        group = str(record.get("Группа") or "")
        name = str(record.get("Строка") or "")
        value = as_number(record.get("Объём")) or 0.0
        rows = sums.setdefault(group, {})
        rows[name] = rows.get(name, 0.0) + value
    return [{"Группа": group,
             "Строки": [(name, sums[group][name]) for name in sorted(sums[group], key=str.lower)]}
            for group in sorted(sums)]


def sheet_rows(groups: Sequence[Mapping[str, Any]]) -> list[dict[str, Any]]:
    """Строки листа `Сводная`: шапка, работы, материалы, строки СО и уровни структуры.

    Уровни: работа — 0 (или 1, если группа стала уровнем строк), материал — +1,
    строка СО — +2. Заголовок группы стоит выше строк группы (`summaryBelow="0"`).
    """
    multi = len(groups) > 1
    rows: list[dict[str, Any]] = [
        {"cells": [("text", name, "header") for name in HEADERS], "height": HEADER_HEIGHT},
    ]
    for group in groups:
        base = 0
        if multi:
            rows.append({"cells": [("text", group["Группа"], "project")], "level": 0})
            base = 1
        for work in group["Работы"]:
            rows.append({
                "cells": [("text", work["НаименованиеРабот"], "work"),
                          ("number", work["СуммаВОР"],
                           number_style("work_amount", work["СуммаВОР"])),
                          ("number", work["СуммаСО"],
                           number_style("work_amount", work["СуммаСО"]))],
                "level": base,
            })
            for material in work["Материалы"]:
                rows.append({
                    "cells": [("text", material["СО_НаименованиеИТехХар"], "material"),
                              ("text", "", None),
                              ("number", material["СуммаСО"],
                               number_style("number", material["СуммаСО"])),
                              ("text", material["СтатусСвязи"], None),
                              ("number", material["СправочноСО"],
                               number_style("number", material["СправочноСО"]))],
                    "level": base + 1,
                })
                for detail in material["Детали"]:
                    label = "п. %s · %s" % (detail["СО_NПП"], detail["СО_НаименованиеИТехХар"])
                    if detail["СО_ЕдИзм"]:
                        label += ", %s" % detail["СО_ЕдИзм"]
                    rows.append({
                        "cells": [("text", label, "detail"),
                                  ("text", "", None),
                                  ("number", detail["СО_КолВо"],
                                   number_style("detail_number", detail["СО_КолВо"])),
                                  ("text", detail["СтатусПары"], None),
                                  ("number", detail["СО_Справочно"],
                                   number_style("detail_number", detail["СО_Справочно"]))],
                        "level": base + 2,
                    })
    return rows


def sheet_rows_flat(groups: Sequence[Mapping[str, Any]], column: int = 1) -> list[dict[str, Any]]:
    """Строки листа `Сводная` одного уровня: группа → строки, сумма в колонке `column`.

    Колонка 1 — `СуммаВОР` (работы ВОР), колонка 2 — `СуммаСО` (материалы СО).
    Остальные колонки шапки остаются пустыми: пары нет, статуса и справочного
    объёма у одиночного отчёта не бывает.
    """
    multi = len(groups) > 1
    rows: list[dict[str, Any]] = [
        {"cells": [("text", name, "header") for name in HEADERS], "height": HEADER_HEIGHT},
    ]
    for group in groups:
        base = 0
        if multi:
            rows.append({"cells": [("text", group["Группа"], "project")], "level": 0})
            base = 1
        for name, value in group["Строки"]:
            cells = [("text", "", None) for _ in range(column)]
            cells[0] = ("text", name, "material")
            cells.append(("number", value, number_style("number", value)))
            rows.append({"cells": cells, "level": base})
    return rows


# Заголовок колонки наименований сводной с разделами (`sheet_rows_sections`).
ROW_HEADER = "Названия строк"
# Заголовок колонки номера пункта: у сводных ВОР и СО первой идёт `Пункт`.
NUMBER_HEADER = "Пункт"
# Подписи итоговых строк сводной: «Итог по разделу <имя>» и «Общий итог».
SUBTOTAL_LABEL = "Итог по"
TOTAL_LABEL = "Общий итог"
# Ширины колонок сводной с разделами: наименование и до четырёх сумм.
SECTION_WIDTHS = (62, 16, 12, 12, 12)
# Ширины сводной с колонкой номера пункта: номер, наименование и суммы.
NUMBER_WIDTHS = (10, 62, 16, 12, 12, 12)


def new_tree(kind: str = "разделу") -> dict[str, Any]:
    """Пустой узел дерева сводной: `Строки` — пункты узла, `Дети` — вложенные узлы.

    `Порядок` — исходная последовательность элементов узла: пункты и вложенные
    узлы идут так, как встретились в документах (без сортировки).
    `СвояСтрока` — строка самого узла (комплект «… в составе:»): она печатается
    заголовком с объёмом, её пункты идут уровнем ниже, своего итога у узла нет.
    """
    return {"Имя": "", "Вид": kind, "Строки": {}, "Дети": {}, "СвояСтрока": None,
            "Порядок": []}


def child(node: dict[str, Any], name: str, kind: str = "разделу") -> dict[str, Any]:
    """Вложенный узел по имени; порядок появления запоминается один раз."""
    name = str(name).strip()
    node_child = node["Дети"].get(name)
    if node_child is None:
        node_child = node["Дети"][name] = new_tree(kind)
        node["Порядок"].append(("Дети", name))
    node_child["Имя"] = name
    return node_child


def add_row(node: dict[str, Any], name: str, values: Sequence[float],
            number: str = "") -> None:
    """Добавляет пункт к узлу: значения одного имени складываются (как в сводной)."""
    key = str(name).strip()
    if key not in node["Строки"]:
        node["Порядок"].append(("Строка", key))
    entry = node["Строки"].setdefault(
        key, {"Значения": [0.0] * len(values), "Пункт": str(number or "").strip()})
    for index, value in enumerate(values):
        entry["Значения"][index] += float(value or 0.0)


def set_own_row(node: dict[str, Any], name: str, values: Sequence[float],
                number: str = "") -> None:
    """Своя строка узла (комплект): заголовок с объёмом, без отдельного итога."""
    node["СвояСтрока"] = {"Имя": str(name).strip(),
                          "Значения": [float(value or 0.0) for value in values],
                          "Пункт": str(number or "").strip()}


def build_sections(records: Iterable[Mapping[str, Any]], kit_key: str | None = None,
                   kit_in_path: bool = False) -> list[dict[str, Any]]:
    """Дерево сводной по разделам: `{«Раздел»: путь, «Строка»: имя, «Объём»: значение}`.

    `Раздел` — путь уровней через «|» (`ОБОРУДОВАНИЕ | Шкафы`), как в модели ВОР и
    СО; пустой раздел — пункт на верхнем уровне. Одинаковые имена внутри раздела
    складываются. `Пункт` попадает в колонку номера, а `kit_key` (`Комплект`)
    добавляет уровень комплекта: строка самого комплекта (`Пункт` равен
    `Комплекту`) печатается заголовком с объёмом, остальные пункты — ниже.
    `kit_in_path` — комплект стоит внутри раздела (книга СО: раздел → комплект →
    пункты), иначе комплект — верхний уровень (объединённая книга нескольких
    комплектов). Порядок пунктов и разделов — как в документах, без сортировки.
    """
    root = new_tree()
    for record in records:
        name = str(record.get("Строка") or "").strip()
        if not name:
            continue
        values = [as_number(record.get("Объём")) or 0.0]
        number = str(record.get("Пункт") or "").strip()
        path = [part.strip() for part in str(record.get("Раздел") or "").split("|")
                if part.strip()]
        kit = str(record.get(kit_key) or "").strip() if kit_key else ""
        node = root
        if kit and not kit_in_path:
            node = child(node, kit, "комплекту")
        if kit and kit_in_path:
            path.append(kit)
        for index, part in enumerate(path):
            last_kit = kit_in_path and kit and part == kit and index == len(path) - 1
            node = child(node, part, "комплекту" if last_kit else "разделу")
        if kit and number == kit:
            set_own_row(node, name, values, number)
            continue
        add_row(node, name, values, number)
    return finalize_root(root)


def finalize_root(node: Mapping[str, Any]) -> list[dict[str, Any]]:
    """Узлы сводной; пункты без раздела идут первым узлом без заголовка и итога."""
    groups = finalize(node)
    rows = [(name, list(entry["Значения"]), entry["Пункт"])
            for name, entry in node["Строки"].items()]
    if not rows:
        return groups
    total = [0.0] * len(rows[0][1])
    for _name, values, _number in rows:
        total = [a + b for a, b in zip(total, values)]
    groups.insert(0, {"Имя": "", "Вид": "разделу", "Строки": rows, "Дети": [],
                      "Итог": total, "БезЗаголовка": True, "СвояСтрока": None,
                      "Элементы": [{"Строка": name, "Значения": values, "Пункт": number}
                                   for name, values, number in rows]})
    return groups


def finalize(node: Mapping[str, Any]) -> list[dict[str, Any]]:
    """Дочерние узлы дерева: порядок вставки, итоги, только непустые ветки.

    `Элементы` — пункты и вложенные узлы в исходной последовательности документа
    (по `Порядок` узла), чтобы печать не переставляла разделы после пунктов.
    """
    result = []
    for name, node_child in node["Дети"].items():
        children = finalize(node_child)
        rows = [(row_name, list(entry["Значения"]), entry["Пункт"])
                for row_name, entry in node_child["Строки"].items()]
        own = node_child.get("СвояСтрока")
        if not rows and not children and not own:
            continue
        if rows:
            width = len(rows[0][1])
        elif own:
            width = len(own["Значения"])
        else:
            width = len(children[0]["Итог"])
        total = [0.0] * width
        if own:
            total = [a + b for a, b in zip(total, own["Значения"])]
        for _row_name, values, _number in rows:
            total = [a + b for a, b in zip(total, values)]
        for item in children:
            total = [a + b for a, b in zip(total, item["Итог"])]
        by_name = {item["Имя"]: item for item in children}
        elements: list[dict[str, Any]] = []
        for kind, key in node_child.get("Порядок") or []:
            entry = node_child["Строки"].get(key) if kind == "Строка" else None
            if entry is not None:
                elements.append({"Строка": key, "Значения": list(entry["Значения"]),
                                 "Пункт": entry["Пункт"]})
            elif kind == "Дети" and key in by_name:
                elements.append({"Раздел": by_name[key]})
        result.append({"Имя": name, "Вид": node_child.get("Вид", "разделу"), "Строки": rows,
                       "Дети": children, "Итог": total, "СвояСтрока": own,
                       "Элементы": elements})
    return result


def sheet_rows_sections(groups: Sequence[Mapping[str, Any]], headers: Sequence[str],
                        number_column: bool | None = None) -> list[dict[str, Any]]:
    """Строки сводной с разделами: уровни «Структуры», итоги разделов и общий итог.

    `headers` — шапка: `Пункт` (если есть), наименование, дальше суммы. Уровень
    раздела — глубина пути (раздел верхнего уровня — 0), пункты и вложенные
    разделы — на уровень глубже; после раздела пишется его итог, в конце —
    «Общий итог». Заголовок группы стоит выше строк (`summaryBelow=false`).
    """
    width = len(headers)
    if number_column is None:
        number_column = bool(headers) and headers[0] == NUMBER_HEADER
    rows: list[dict[str, Any]] = [
        {"cells": [("text", name, "header") for name in headers], "height": HEADER_HEIGHT},
    ]
    total = [0.0] * (width - 1 - (1 if number_column else 0))
    for group in groups:
        total = [a + b for a, b in zip(total, group["Итог"])]
        _section_rows(rows, group, width, 0, number_column)
    if groups:
        rows.append({"cells": _section_cells(TOTAL_LABEL, total, width, "project",
                                             number_column),
                     "level": 0})
    return rows


def _section_rows(rows: list[dict[str, Any]], node: Mapping[str, Any], width: int,
                  level: int, number_column: bool = False) -> None:
    """Раздел с пунктами и вложенными узлами, затем итог раздела.

    Узел `БезЗаголовка` — пункты документа без раздела: пишутся на текущем
    уровне, без строки-заголовка и без своего итога. Узел со своей строкой
    (комплект «… в составе:») печатает её заголовком с объёмом и без своего
    итога: объём уже стоит в самой строке.
    """
    headless = bool(node.get("БезЗаголовка"))
    own = node.get("СвояСтрока")
    if not headless:
        style = "project" if level == 0 else "work"
        if own:
            rows.append({"cells": _section_cells(own["Имя"], own["Значения"], width, style,
                                                 number_column, own["Пункт"]),
                         "level": level})
        else:
            rows.append({"cells": _section_cells(str(node["Имя"]), None, width, style,
                                                 number_column),
                         "level": level})
    item_level = level if headless else level + 1
    elements = node.get("Элементы")
    if elements is None:
        elements = ([{"Строка": name, "Значения": values, "Пункт": number}
                     for name, values, number in node["Строки"]]
                    + [{"Раздел": item} for item in node["Дети"]])
    for element in elements:
        if "Строка" in element:
            rows.append({"cells": _section_cells(element["Строка"], element["Значения"],
                                                 width, "material", number_column,
                                                 element["Пункт"]),
                         "level": item_level})
        else:
            _section_rows(rows, element["Раздел"], width, item_level, number_column)
    if not headless and not own:
        label = "%s %s %s" % (SUBTOTAL_LABEL, node.get("Вид", "разделу"), node["Имя"])
        rows.append({"cells": _section_cells(label, node["Итог"], width, "work",
                                             number_column),
                     "level": level})


def _section_cells(label: str, values: Sequence[float] | None, width: int,
                   style: str, number_column: bool = False,
                   number: str = "") -> list[tuple]:
    """Ячейки строки сводной: пункт, наименование и суммы (итоги — жирным)."""
    cells: list[tuple] = []
    if number_column:
        cells.append(("text", number, "number_col"))
        width -= 1
    cells.append(("text", label, style))
    if values is None:
        cells.extend(("text", "", None) for _ in range(width - 1))
        return cells
    base = "work_amount" if style in ("work", "project") else "number"
    cells.extend(("number", value, number_style(base, value)) for value in values)
    return cells


def write_sections(sheet: Any, groups: Sequence[Mapping[str, Any]],
                   headers: Sequence[str], widths: Sequence[int] | None = None) -> int:
    """Пишет сводную с разделами и итогами на лист openpyxl; возвращает строк данных."""
    values = sheet_rows_sections(groups, headers)
    numbered = bool(headers) and headers[0] == NUMBER_HEADER
    default = NUMBER_WIDTHS if numbered else SECTION_WIDTHS
    write_openpyxl_rows(sheet, values, widths=(widths or default)[:len(headers)])
    return len(values) - 1


def write_book(path: str, rows: Iterable[Any], columns: Sequence[str] | None = None,
               sheet: str = SHEET, key_columns: Sequence[str] = PROJECT_KEY) -> int:
    """Пишет лист `Сводная` книги значениями; возвращает число заполненных строк.

    Книга правится как zip (`core.workbook.write_values_sheet`), поэтому запросы,
    таблицы и остальные листы остаются как есть. `rows` — строки связи словарями
    или списками с шапкой `columns` (`link_table.COLUMNS`).
    """
    groups = build(rows, columns, key_columns)
    values = sheet_rows(groups)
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


def write_openpyxl_rows(sheet: Any, values: Sequence[Mapping[str, Any]],
                        widths: Sequence[int] | None = None) -> int:
    """Готовые строки листа на лист openpyxl; возвращает число строк данных.

    `widths` — ширины колонок (по умолчанию `WIDTHS` сводной ВОР+СО).
    """
    styles = {name: _openpyxl_style(name) for name in STYLE_PLAN}
    for number, row in enumerate(values, 1):
        for index, spec in enumerate(row["cells"], 1):
            _kind, value = spec[0], spec[1]
            style_name = spec[2] if len(spec) > 2 else None
            cell = sheet.cell(row=number, column=index, value=None if value == "" else value)
            if style_name and style_name in styles:
                font, fill, alignment = styles[style_name]
                cell.font = font
                if fill is not None:
                    cell.fill = fill
                cell.alignment = alignment
                num_fmt = STYLE_PLAN[style_name].get("num_fmt")
                if num_fmt and isinstance(value, (int, float)) and not isinstance(value, bool):
                    cell.number_format = num_fmt
        sheet.row_dimensions[number].outline_level = int(row.get("level") or 0)
        if row.get("height"):
            sheet.row_dimensions[number].height = row["height"]
    for index, width in enumerate(widths or WIDTHS, 1):
        sheet.column_dimensions[workbook.col_letter(index - 1)].width = width
    sheet.sheet_properties.outlinePr.summaryBelow = False
    sheet.freeze_panes = "A2"
    return len(values) - 1


def write_openpyxl_sheet(sheet: Any, groups: Sequence[Mapping[str, Any]]) -> int:
    """То же на листе openpyxl (объединённая книга собирается openpyxl); возвращает число строк."""
    return write_openpyxl_rows(sheet, sheet_rows(groups))
