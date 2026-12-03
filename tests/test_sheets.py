"""core/pq_model/sheets.py: листы книги ВОР+СО на синтетических данных.

Эталон — `PQ/ВОР+СО/шаблон ВОР+СО.xlsx` (`Пересечение`, `Только_в_СО`,
`Только_в_ВОР`, `Ошибки`); сверка на комплектах — `scripts/pq_vs_python.py`
с ключом `--kind crossing|only_so|only_vor|errors` (описано в `docs/pq_parity.md`).
"""
from core.pq_model import link_table, sheets, so_table


def vor(i, npp, name, ed="шт.", kol=1, refs="", row=None, date=100, section=""):
    """Строка `ВОР_Строки` с полями, которые нужны листам."""
    return {"ИдСтроки": i, "ШифрПроекта": "Ш", "НомИзмПроекта": "1", "ДатаИзм": date,
            "ИмяФайла": "вор.docx", "Таблица": 1, "Строка": row or npp, "Раздел": section,
            "NПП": npp, "НаименованиеРабот": name, "ЕдИзм": ed, "КолВо": kol,
            "ДопКолВО": "", "NППРДСО": refs}


def so(npp, name, key="K", ed="шт.", kol=1, note="", row=None, date=100, section="", kit=""):
    """Строка `СО_Строки`; `КлючСО` по умолчанию не совпадает с ключом связи."""
    return {"ИдСтроки": f"со|{key}", "ШифрПроекта": "Ш", "НомИзмПроекта": "1", "ДатаИзм": date,
            "ИмяФайла": "со.doc", "Таблица": 1, "Строка": row or npp, "Раздел": section,
            "Комплект": kit, "NПП": npp, "НаименованиеИТехХар": name, "ЕдИзм": ed, "КолВо": kol,
            "Примечание": note, "КлючСО": key}


def row_of(header, row):
    return dict(zip(header, row))


def problems(header, rows):
    return [row_of(header, row)["ТипПроблемы"] for row in rows]


def test_sheet_headers_follow_the_queries():
    """Шапки листов — колонки запросов в их порядке."""
    assert sheets.CROSSING_COLUMNS == ("ШифрПроекта", "НомИзмПроекта", "ДатаИзм", "NППСО",
                                       "СО_Наименование", "СтрокВОР", "СтрокСО", "Связь", "КлючСО")
    assert len(sheets.ONLY_SO_COLUMNS) == 21 and sheets.ONLY_SO_COLUMNS[-1] == "КлючСО"
    assert sheets.ONLY_SO_COLUMNS == so_table.COLUMNS
    assert len(sheets.ONLY_VOR_COLUMNS) == 16
    assert sheets.ONLY_VOR_COLUMNS[13:] == ("NППСО", "Причина", "КлючСО")
    assert len(sheets.ERROR_COLUMNS) == 12
    assert sheets.ERROR_COLUMNS[:5] == ("ТипПроблемы", "ШифрПроекта", "НомИзмПроекта",
                                        "ДатаИзм", "NПП")


def test_crossing_counts_both_sides():
    """Пересечение: строка на пункт СО, `СтрокВОР` — различные строки ВОР."""
    key = link_table._key("Ш", "1", 100, "4")
    v = [vor("v1", "1.1", "Работа", refs="4"), vor("v2", "1.2", "Работа", refs="4")]
    s = [so("4", "Работа", key=key, row=7), so("4", "Работа", key=key, row=8)]
    header, rows = sheets.crossing(v, s)
    assert len(rows) == 1
    row = row_of(header, rows[0])
    assert (row["NППСО"], row["СтрокВОР"], row["СтрокСО"]) == ("4", 2, 2)
    assert (row["Связь"], row["СО_Наименование"], row["КлючСО"]) == ("по номеру", "Работа", key)


def test_crossing_marks_date_and_name_links():
    """`Связь`: «без даты» и «по наименованию, ВОР <номер>»."""
    v = [vor("v1", "1.1", "Работа", refs="4", date=100)]
    s = [so("4", "Работа", key="K105", date=105)]
    header, rows = sheets.crossing(v, s)
    assert row_of(header, rows[0])["Связь"] == "без даты"

    v = [vor("v1", "1.8", "Речевой автоинформатор настенный")]
    s = [so("1.11", "Речевой автоинформатор", key="K11")]
    header, rows = sheets.crossing(v, s)
    assert row_of(header, rows[0])["Связь"] == "по наименованию, ВОР 1.8"


def test_only_in_so_lists_unlinked_points():
    """Только_в_СО: пункты, чей ключ не встречается в связи."""
    key = link_table._key("Ш", "1", 100, "4")
    v = [vor("v1", "1.1", "Работа", refs="4")]
    s = [so("4", "Работа", key=key), so("5", "Другая работа", key="K5", row=5, kit="2.1")]
    header, rows = sheets.only_in_so(v, s)
    assert [row_of(header, row)["NПП"] for row in rows] == ["5"]
    assert row_of(header, rows[0])["Комплект"] == "2.1"
    assert len(header) == 21


def test_only_in_vor_two_reasons():
    """Только_в_ВОР: «пункт СО не найден» и «нет ссылки на СО»."""
    key = link_table._key("Ш", "1", 100, "4")
    v = [vor("v1", "1.1", "Работа", refs="9"), vor("v2", "1.2", "Другая работа", refs="")]
    s = [so("4", "Работа", key=key)]
    header, rows = sheets.only_in_vor(v, s)
    assert [(row_of(header, row)["NПП"], row_of(header, row)["NППСО"],
             row_of(header, row)["Причина"]) for row in rows] == [
        ("1.1", "9", "пункт СО не найден"), ("1.2", None, "нет ссылки на СО")]
    assert row_of(header, rows[1])["КлючСО"] is None


def test_name_pair_moves_row_out_of_only_lists():
    """Пара «по наименованию» есть в Пересечении, значит нет ни в одном из «Только_в_*»."""
    v = [vor("v1", "1.8", "Речевой автоинформатор настенный")]
    s = [so("1.11", "Речевой автоинформатор", key="K11")]
    assert sheets.only_in_vor(v, s)[1] == []
    assert sheets.only_in_so(v, s)[1] == []


def test_errors_duplicate_numbers():
    """Блоки 1 и 2: дубли номеров в СО и в ВОР — одна запись на номер."""
    key = link_table._key("Ш", "1", 100, "4")
    v = [vor("v1", "1.1", "Работа", refs="4"), vor("v2", "1.1", "Работа", refs="4")]
    s = [so("4", "Работа", key=key, row=7), so("4", "Работа", key=key, row=8)]
    header, rows = sheets.errors(v, s)
    types = problems(header, rows)
    assert "дубль номера в СО" in types and "дубль номера в ВОР" in types
    so_row = next(row_of(header, row) for row in rows
                  if row_of(header, row)["ТипПроблемы"] == "дубль номера в СО")
    assert (so_row["NПП"], so_row["СтрокСО"], so_row["НаименованиеСО"]) == ("4", 2, "Работа")
    vor_row = next(row_of(header, row) for row in rows
                   if row_of(header, row)["ТипПроблемы"] == "дубль номера в ВОР")
    assert (vor_row["NПП"], vor_row["СтрокВОР"]) == ("1.1", 2)


def test_errors_duplicate_vor_without_number():
    """Блок 2 в PQ отбрасывает только `null`: группа с пустым номером остаётся."""
    key = link_table._key("Ш", "1", 100, "4")
    v = [vor("v1", "", "Работа", refs="4"), vor("v2", "", "Работа", refs="4")]
    s = [so("4", "Работа", key=key)]
    header, rows = sheets.errors(v, s)
    row = next(row_of(header, row) for row in rows
               if row_of(header, row)["ТипПроблемы"] == "дубль номера в ВОР")
    assert (row["NПП"], row["СтрокВОР"]) == ("", 2)


def test_errors_many_vor_per_so_row():
    """Блок 3: строк ВОР на пункт СО больше, чем строк в самом пункте."""
    key = link_table._key("Ш", "1", 100, "4")
    v = [vor("v1", "1.1", "Работа", refs="4"), vor("v2", "1.2", "Работа", refs="4")]
    s = [so("4", "Работа", key=key)]
    header, rows = sheets.errors(v, s)
    row = next(row_of(header, row) for row in rows
               if row_of(header, row)["ТипПроблемы"] == "много ВОР на одну строку СО")
    assert (row["NПП"], row["СтрокВОР"], row["СтрокСО"]) == ("4", 2, 1)


def test_errors_without_date_single_point():
    """Блок 5: до пяти пунктов на пару дат — запись на пункт с обеими датами."""
    v = [vor("v1", "1.1", "Работа", refs="4", date=100)]
    s = [so("4", "Работа", key="K105", date=105)]
    header, rows = sheets.errors(v, s)
    row = next(row_of(header, row) for row in rows
               if row_of(header, row)["ТипПроблемы"] == "связь без даты")
    assert (row["NПП"], row["СтрокВОР"]) == ("4", 1)
    assert "дата в ВОР 09.04.1900, в СО 14.04.1900" in row["Пояснение"]


def test_errors_without_date_collapsed_for_whole_kit():
    """Блок 5: больше пяти пунктов на пару дат — одна запись с первыми номерами."""
    v = [vor(f"v{i}", f"1.{i}", "Работа", refs=str(i)) for i in range(1, 7)]
    s = [so(str(i), "Работа", key=f"K{i}", row=i, date=105) for i in range(1, 7)]
    header, rows = sheets.errors(v, s)
    without_date = [row_of(header, row) for row in rows
                    if row_of(header, row)["ТипПроблемы"] == "связь без даты"]
    assert len(without_date) == 1
    row = without_date[0]
    assert (row["NПП"], row["СтрокВОР"], row["СтрокСО"]) == ("1", 6, 6)
    assert "Первые номера: 1, 2, 3, 4, 5." in row["Пояснение"]


def test_errors_name_warnings():
    """Блок 6: «по наименованию» и «неоднозначно» — предупреждения с именами обеих сторон."""
    v = [vor("v1", "1.8", "Речевой автоинформатор настенный")]
    s = [so("1.11", "Речевой автоинформатор", key="K11")]
    header, rows = sheets.errors(v, s)
    row = next(row_of(header, row) for row in rows
               if row_of(header, row)["ТипПроблемы"] == "связь по наименованию")
    assert (row["NПП"], row["СтрокСО"], row["НаименованиеСО"]) == ("1.8", 1, "Речевой автоинформатор")

    v = [vor("v1", "1.8", "Хомут кабельный нейлоновый черный")]
    s = [so("2.1", "Хомут кабельный нейлоновый", key="K21", row=1),
         so("2.2", "Хомут кабельный нейлоновый", key="K22", row=2)]
    header, rows = sheets.errors(v, s)
    row = next(row_of(header, row) for row in rows
               if row_of(header, row)["ТипПроблемы"] == "связь по наименованию неоднозначна")
    assert (row["NПП"], row["СтрокСО"]) == ("1.8", 2)
    assert "всего 2: 2.1, 2.2." in row["Пояснение"]


def test_errors_shifted_reference_hint():
    """Блок 7: ссылка не подтверждается наименованием, пара находится по словам."""
    v = [vor("a", "14.12", "Хомут кабельный нейлоновый", refs="14.12"),
         vor("b", "14.13", "Лента монтажная перфорированная", refs="14.12")]
    s = [so("14.11", "Хомут кабельный", key="K11", row="14.11"),
         so("14.12", "Лента монтажная", key="K12", row="14.12")]
    header, rows = sheets.errors(v, s)
    row = next(row_of(header, row) for row in rows
               if row_of(header, row)["ТипПроблемы"] == "ссылка, вероятно, сдвинута")
    assert (row["NПП"], row["КлючСО"]) == ("14.12", "K11")
    assert (row["НаименованиеВОР"], row["НаименованиеСО"]) == ("Хомут кабельный нейлоновый",
                                                              "Хомут кабельный")
    assert "ссылается на пункт СО 14.12" in row["Пояснение"]


def _no_ref_explanation(v, s):
    header, rows = sheets.errors(v, s)
    found = [row_of(header, row) for row in rows
             if row_of(header, row)["ТипПроблемы"] == "нет ссылки на СО"]
    assert len(found) == 1
    return found[0]["Пояснение"]


def test_errors_no_reference_hint_by_mark_and_section():
    """«Нет ссылки на СО»: в пояснении — пункт СО с той же маркой и сечением; связь не строится."""
    v = [vor("a", "5.1", "Монтаж кабеля ПвБПнг(А)-HF-3х70/35")]
    s = [so("2", "Кабель силовой экранированный ПвБПнг(А)-HF-3х70/35", key="K2", ed="м"),
         so("3", "Кабель силовой экранированный ПвБПнг(А)-HF-3х120/35", key="K3", ed="м")]
    text = _no_ref_explanation(v, s)
    assert text.startswith("NППРДСО пуст или ссылка не распознана.")
    assert "Возможная пара в СО по марке и сечению: п. 2 «Кабель силовой экранированный ПвБПнг(А)-HF-3х70/35»." in text
    assert "п. 3" not in text
    header, rows = sheets.crossing(v, s)
    assert rows == []  # связи нет: подсказка суммы и связь не трогает


def test_errors_no_reference_hint_needs_mark_and_ignores_other_projects():
    """Без марки в ВОР подсказки нет; СО другого шифра не подходит; сечение, если есть с обеих сторон, обязано совпасть."""
    s = [so("2", "Кабель силовой экранированный ПвБПнг(А)-HF-3х70/35", key="K2", ed="м")]
    assert _no_ref_explanation([vor("a", "5.1", "Разработка грунта")], s) == \
        "NППРДСО пуст или ссылка не распознана."
    other = dict(s[0], ШифрПроекта="Другой")
    assert "Возможная пара" not in _no_ref_explanation(
        [vor("a", "5.1", "Монтаж кабеля ПвБПнг(А)-HF-3х70/35")], [other])
    assert "Возможная пара" not in _no_ref_explanation(
        [vor("a", "5.1", "Монтаж кабеля ПвБПнг(А)-HF-3х120/35")], s)
    # русское слово с дефисом — не марка
    assert "Возможная пара" not in _no_ref_explanation(
        [vor("a", "5.1", "Демонтаж устройств «пассажир-кассир»")],
        [so("7", "Аппаратура «Пассажир-кассир» в составе", key="K7")])


def test_errors_no_reference_hint_lists_few_candidates():
    """Много пунктов СО с одной маркой: в подсказке первые три и «и ещё N»."""
    v = [vor("a", "5.1", "Прокладка кабеля КПСнг(А)-FRLS")]
    s = [so(str(i), "Кабель контрольный экранированный КПСнг(А)-FRLS", key=f"K{i}", row=i) for i in range(1, 6)]
    text = _no_ref_explanation(v, s)
    assert "п. 1 «" in text and "п. 3 «" in text and "п. 4" not in text and "и ещё 2." in text


def test_empty_documents_give_headers_only():
    """Пустой комплект: шапки листов есть, строк нет (как `Заготовка` в запросе)."""
    for builder, columns in ((sheets.crossing, sheets.CROSSING_COLUMNS),
                             (sheets.only_in_so, sheets.ONLY_SO_COLUMNS),
                             (sheets.only_in_vor, sheets.ONLY_VOR_COLUMNS),
                             (sheets.errors, sheets.ERROR_COLUMNS)):
        header, rows = builder([], [])
        assert rows == []
        assert header == list(columns)


