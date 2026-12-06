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
    assert _no_ref_explanation([vor("a", "5.1", "Работа без марки")], s) == \
        "NППРДСО пуст или ссылка не распознана."
    other = dict(s[0], ШифрПроекта="Другой")
    assert "Возможная пара" not in _no_ref_explanation(
        [vor("a", "5.1", "Монтаж кабеля ПвБПнг(А)-HF-3х70/35")], [other])
    assert "Возможная пара" not in _no_ref_explanation(
        [vor("a", "5.1", "Монтаж кабеля ПвБПнг(А)-HF-3х120/35")], s)
    # русское слово с дефисом — не марка
    assert "Возможная пара" not in _no_ref_explanation(
        [vor("a", "5.1", "Монтаж устройств «пассажир-кассир»")],
        [so("7", "Аппаратура «Пассажир-кассир» в составе", key="K7")])


def test_errors_no_reference_hint_lists_few_candidates():
    """Много пунктов СО с одной маркой: в подсказке первые три и «и ещё N»."""
    v = [vor("a", "5.1", "Прокладка кабеля КПСнг(А)-FRLS")]
    s = [so(str(i), "Кабель контрольный экранированный КПСнг(А)-FRLS", key=f"K{i}", row=i) for i in range(1, 6)]
    text = _no_ref_explanation(v, s)
    assert "п. 1 «" in text and "п. 3 «" in text and "п. 4" not in text and "и ещё 2." in text


def test_errors_collapse_when_most_rows_have_no_reference():
    """Ссылок нет почти ни у кого: одна запись со счётчиком; строка с подсказкой по марке остаётся отдельно."""
    v = [vor(f"a{i}", str(i), f"Без ссылки {i}") for i in range(1, 9)]
    v.append(vor("m", "9", "Монтаж кабеля ПвБПнг(А)-HF-3х70/35"))
    s = [so("2", "Кабель силовой ПвБПнг(А)-HF-3х70/35", key="K2", ed="м")]
    header, rows = sheets.errors(v, s)
    found = [row_of(header, row) for row in rows if row_of(header, row)["ТипПроблемы"] == "нет ссылки на СО"]
    assert len(found) == 2
    folded = next(row for row in found if row["Пояснение"].startswith("Свёрнуто:"))
    assert "8 из 9 строк ВОР без ссылки на СО" in folded["Пояснение"]
    assert folded["СтрокВОР"] == 8 and folded["НаименованиеВОР"] == "Свёрнуто замечаний: 8"
    assert any("Возможная пара" in row["Пояснение"] for row in found if row is not folded)
    # счётчики Сводки считают замечания построчно
    got = _summary(v, s)
    assert got[("Замечания", "Всего")] == 9
    assert got[("Замечания", "Записей на листе «Ошибки» (однотипные свёрнуты)")] == 2


def test_errors_collapse_needs_count_and_share():
    """Не больше пяти замечаний или не больше 30% строк ВОР: построчно, как раньше."""
    few = [vor(f"a{i}", str(i), f"Работа {i}") for i in range(1, 6)]
    header, rows = sheets.errors(few, [])
    assert problems(header, rows).count("нет ссылки на СО") == 5
    key = link_table._key("Ш", "1", 100, "1")
    linked = [vor(f"b{i}", f"b{i}", f"Связанная {i}", refs="1") for i in range(1, 21)]
    many = [vor(f"c{i}", f"c{i}", f"Без ссылки {i}") for i in range(1, 8)]  # 7 из 27 ≈ 26%
    header, rows = sheets.errors(linked + many, [so("1", "Связанная", key=key)])
    texts = [row_of(header, row)["Пояснение"] for row in rows
             if row_of(header, row)["ТипПроблемы"] == "нет ссылки на СО"]
    assert len(texts) == 7 and not any(text.startswith("Свёрнуто") for text in texts)


def test_work_without_so_dictionary_matches_word_start():
    """Словарь «работа без ссылки»: демонтаж, измерения, грунт, погрузка, пробивка; грунтовка — отделочная работа."""
    for name in ("Демонтаж кабеля", "ДЕМОНТАЖНЫЕ РАБОТЫ", "Измерение сопротивления изоляции",
                 "Измерения и испытания", "Разработка грунта в отвал", "Погрузочно-разгрузочные работы",
                 "Пробивка отверстий"):
        assert sheets.work_without_so(name), name
    for name in ("Грунтовка стен", "Грунтование основания", "Монтаж кабеля", "Прокладка кабеля", ""):
        assert not sheets.work_without_so(name), name


def test_errors_work_without_so_is_reference_type():
    """Словарь: работа без ссылки — отдельный тип с пояснением; обычная строка остаётся «нет ссылки на СО»."""
    v = [vor("a", "1", "Демонтаж кабеля"), vor("b", "2", "Монтаж кабеля")]
    header, rows = sheets.errors_ranked(v, [])
    found = {row_of(header, row)["НаименованиеВОР"]: row_of(header, row) for row in rows}
    assert found["Демонтаж кабеля"]["ТипПроблемы"] == "работа без ссылки"
    assert found["Демонтаж кабеля"]["Важность"] == "справочно"
    assert "строк СО обычно нет" in found["Демонтаж кабеля"]["Пояснение"]
    assert found["Монтаж кабеля"]["ТипПроблемы"] == "нет ссылки на СО"
    assert sheets.importance("работа без ссылки") == "справочно"
    # стендовая `errors` (сверка с PQ) правило Python не применяет
    assert "работа без ссылки" not in problems(*sheets.errors(v, []))


def test_errors_work_without_so_is_one_reference_record():
    """Справочные «работа без ссылки» — одна запись на документ со счётчиком и важностью «справочно»."""
    v = [vor(f"a{i}", str(i), f"Разработка грунта {i}") for i in range(1, 4)]
    header, rows = sheets.errors_ranked(v, [])
    found = [row_of(header, row) for row in rows
             if row_of(header, row)["ТипПроблемы"] == "работа без ссылки"]
    assert len(found) == 1
    assert found[0]["Важность"] == "справочно" and found[0]["СтрокВОР"] == 3
    assert found[0]["Пояснение"].startswith("Свёрнуто: работы, для которых строк СО обычно нет")
    assert "3 из 3 строк ВОР" in found[0]["Пояснение"]


def test_work_without_so_keeps_mark_hint():
    """Подсказка по марке важнее словаря: строка остаётся «нет ссылки на СО» со ссылкой на пару."""
    v = [vor("a", "5.1", "Демонтаж кабеля ПвБПнг(А)-HF-3х70/35")]
    s = [so("2", "Кабель силовой экранированный ПвБПнг(А)-HF-3х70/35", key="K2", ed="м")]
    header, rows = sheets.errors_ranked(v, s)
    row = row_of(header, rows[0])
    assert row["ТипПроблемы"] == "нет ссылки на СО" and "Возможная пара" in row["Пояснение"]


def test_errors_ranked_adds_importance_and_sorts_by_it():
    """`Важность` — последняя колонка книг продукта; «исправить» идёт первым, «справочно» последним."""
    v = [vor("a", "1", "Работа", refs="9"), vor("b", "2", "Без ссылки")]
    s = [so("4", "Другая работа", key=link_table._key("Ш", "1", 100, "4"))]
    header, rows = sheets.errors_ranked(v, s)
    assert header == list(sheets.ERROR_COLUMNS) + ["Важность"]
    by_type = {row_of(header, row)["ТипПроблемы"]: row_of(header, row)["Важность"] for row in rows}
    assert by_type["пункт СО не найден"] == "исправить"
    assert by_type["нет ссылки на СО"] == "проверить"
    order = [sheets.IMPORTANCE_ORDER.index(row[-1]) for row in rows]
    assert order == sorted(order)
    # лист стенда PQ остаётся 12-колонным
    assert len(sheets.errors(v, s)[0]) == 12


def test_importance_of_known_types_and_unknown_type():
    assert sheets.importance("много ВОР на одну строку СО") == "справочно"
    assert sheets.importance("ссылка, вероятно, сдвинута") == "исправить"
    assert sheets.importance("новый тип") == "проверить"
    assert set(sheets.IMPORTANCE_BY_TYPE.values()) == set(sheets.IMPORTANCE_ORDER)


def _summary(v, s):
    header, rows = sheets.summary(v, s)
    assert header == list(sheets.SUMMARY_COLUMNS)
    return {(row[0], row[1]): row[2] for row in rows}


def test_summary_without_references_gives_one_conclusion():
    """В ВОР нет ни одной ссылки: паспорт говорит об этом один раз, счётчики сходятся с `Ошибки`."""
    v = [vor("a", "1", "Разработка грунта"), vor("b", "2", "Монтаж кабеля ПвБПнг(А)-HF-3х70/35"),
         vor("c", "3", "Измерение сопротивления")]
    s = [so("2", "Кабель силовой ПвБПнг(А)-HF-3х70/35", key="K2", ed="м")]
    got = _summary(v, s)
    assert "нет ни в одной из 3 строк" in got[("Вывод", "Ссылки на СО в ВОР")]
    assert got[("ВОР", "Строк ВОР")] == 3
    assert got[("ВОР", "Строк с заполненной ссылкой на СО")] == 0
    assert got[("ВОР", "Связаны с пунктом СО")] == 0
    assert got[("ВОР", "Не связаны: нет ссылки на СО")] == 1
    assert got[("ВОР", "Не связаны: работа без ссылки (справочно)")] == 2
    assert got[("ВОР", "из них с подсказкой пары по марке")] == 1
    assert got[("СО", "Пунктов СО (различных номеров)")] == 1
    assert got[("СО", "Пунктов без ссылок из ВОР")] == 1
    header, errors = sheets.errors(v, s)
    assert got[("Замечания", "Всего")] == len(errors) == 3
    # работы из словаря («разработка грунта», «измерение») — справочные, отдельный тип
    assert got[("Замечания", "нет ссылки на СО")] == 1
    assert got[("Замечания", "работа без ссылки")] == 2


def test_summary_counts_linked_and_missing_points():
    """Часть строк связана по номеру, одна ссылается на пункт, которого в СО нет."""
    key = link_table._key("Ш", "1", 100, "4")
    v = [vor("a", "1", "Работа", refs="4"), vor("b", "2", "Другая работа", refs="9"),
         vor("c", "3", "Без ссылки")]
    s = [so("4", "Работа", key=key)]
    got = _summary(v, s)
    assert got[("Вывод", "Ссылки на СО в ВОР")] == "указаны в 2 из 3 строк"
    assert got[("ВОР", "Связаны с пунктом СО")] == 1
    assert got[("ВОР", "Не связаны: пункт СО не найден")] == 1
    assert got[("ВОР", "Не связаны: нет ссылки на СО")] == 1
    assert got[("СО", "Пунктов, на которые есть ссылки из ВОР")] == 1
    assert got[("СО", "Пунктов без ссылок из ВОР")] == 0


def test_summary_of_empty_documents_has_zero_counters():
    header, rows = sheets.summary([], [])
    values = {(row[0], row[1]): row[2] for row in rows}
    assert header == list(sheets.SUMMARY_COLUMNS)
    assert ("Вывод", "Ссылки на СО в ВОР") not in values
    assert values[("ВОР", "Строк ВОР")] == 0 and values[("Замечания", "Всего")] == 0


def test_empty_documents_give_headers_only():
    """Пустой комплект: шапки листов есть, строк нет (как `Заготовка` в запросе)."""
    for builder, columns in ((sheets.crossing, sheets.CROSSING_COLUMNS),
                             (sheets.only_in_so, sheets.ONLY_SO_COLUMNS),
                             (sheets.only_in_vor, sheets.ONLY_VOR_COLUMNS),
                             (sheets.errors, sheets.ERROR_COLUMNS)):
        header, rows = builder([], [])
        assert rows == []
        assert header == list(columns)


def _pair(ident, kol, so_kol=153, so_row=1, unit="м"):
    return {"ИдСтроки": ident, "КолВо": kol, "ЕдИзм": unit, "СО_ИмяФайла": "со.doc", "СО_Таблица": 1,
            "СО_Строка": so_row, "СО_КолВо": so_kol, "СО_ЕдИзм": unit}


def test_volume_text_shows_sum_and_difference():
    """«проверить вручную»: числа ВОР и СО и разница, чтобы не открывать документ."""
    text = sheets._volume_text([_pair("a", 113), _pair("b", 36)])
    assert text == "Объёмы: ВОР 113+36=149 м, СО 153 м; ВОР меньше СО на 4."
    assert "объёмы равны" in sheets._volume_text([_pair("a", 153)])
    assert sheets._volume_text([_pair("a", "нет")]) == ""  # не число — подсказки нет


def test_merge_by_point_keeps_most_important_reason_and_lists_others():
    """Один пункт СО — одна запись; справочные пункты без других причин не трогаются."""
    def rec(problem, key, note=""):
        return {"ТипПроблемы": problem, "КлючСО": key, "NПП": "4", "Пояснение": note}
    records = [rec("проверить вручную", "K", "A"), rec("проверить вручную", "K", "A"),
               rec("ВОР без доли", "K"), rec("много ВОР на одну строку СО", "K"),
               rec("ВОР без доли", "K2"), rec("ВОР без доли", "K2"), rec("нет ссылки на СО", "")]
    got = sheets._merge_by_point(records)
    assert [r["ТипПроблемы"] for r in got] == ["проверить вручную", "ВОР без доли", "ВОР без доли",
                                              "нет ссылки на СО"]
    assert got[0]["Пояснение"] == "A Также по этому пункту: ВОР без доли; много ВОР на одну строку СО."


def test_duplicate_vor_numbers_with_references_are_reference_only():
    """Повтор номера ВОР при заполненных ссылках на СО — не ошибка документа; без ссылок — «исправить»."""
    key = link_table._key("Ш", "1", 100, "4")
    s = [so("4", "Работа", key=key)]
    with_refs = [vor("v1", "1.1", "Работа", refs="4"), vor("v2", "1.1", "Работа", refs="4")]
    header, rows = sheets.errors_ranked(with_refs, s)
    got = [row_of(header, row) for row in rows if row_of(header, row)["ТипПроблемы"] == "дубль номера в ВОР"]
    assert [row["Важность"] for row in got] == ["справочно"]
    without = [vor("v1", "1.1", "Работа", refs="4"), vor("v2", "1.1", "Работа")]
    header, rows = sheets.errors_ranked(without, s)
    got = [row_of(header, row) for row in rows if row_of(header, row)["ТипПроблемы"] == "дубль номера в ВОР"]
    assert [row["Важность"] for row in got] == ["исправить"]


def test_duplicate_vor_note_names_rows_and_reference():
    """Пояснение называет строки, номер (или «без номера») и говорит, есть ли ссылка на СО."""
    s = [so("4", "Работа", key=link_table._key("Ш", "1", 100, "4"))]

    def note(v):
        header, rows = sheets.errors(v, s)
        return next(row_of(header, row)["Пояснение"] for row in rows
                    if row_of(header, row)["ТипПроблемы"] == "дубль номера в ВОР")

    text = note([vor("v1", "", "Грунт, из них: в отвал"), vor("v2", "", "Грунт, из них: в самосвал")])
    assert text.startswith("В ВОР 2 строки без номера п/п: «Грунт, из них: в отвал»; «Грунт, из них: в самосвал».")
    assert "Ссылок на пункты СО у этих строк нет" in text
    text = note([vor("v1", "1.1", "Работа А", refs="4"), vor("v2", "1.1", "Работа Б", refs="4")])
    assert "с одним номером 1.1" in text and "на связь не влияет" in text
    text = note([vor("v1", "1.1", "Работа А", refs="4"), vor("v2", "1.1", "Работа Б")])
    assert "указана только у 1 из 2" in text
    assert [sheets._plural(n, "строка", "строки", "строк") for n in (1, 2, 5, 11, 21, 22)] == [
        "строка", "строки", "строк", "строк", "строка", "строки"]


def _many_vor_points(count):
    v, s = [], []
    for i in range(1, count + 1):
        v += [vor(f"a{i}", f"{i}.1", "Работа", refs=str(i)), vor(f"b{i}", f"{i}.2", "Работа", refs=str(i))]
        s.append(so(str(i), "Работа", key=link_table._key("Ш", "1", 100, str(i))))
    return v, s


def test_reference_types_are_always_one_record_per_type():
    """Справочные замечания одного типа — одна запись даже ниже порога свёртки."""
    v, s = _many_vor_points(3)
    header, rows = sheets.errors_ranked(v, s)
    many = [row_of(header, row) for row in rows if row_of(header, row)["ТипПроблемы"] == "много ВОР на одну строку СО"]
    assert len(many) == 1 and many[0]["Пояснение"].startswith("Свёрнуто:")
    assert many[0]["НаименованиеВОР"] == "Свёрнуто замечаний: 3" and many[0]["Важность"] == "справочно"
    # лист стенда PQ остаётся построчным
    assert problems(*sheets.errors(v, s)).count("много ВОР на одну строку СО") == 3


def test_summary_conclusion_counts_raw_remarks_and_names_sheet_records():
    v, s = _many_vor_points(3)
    got = _summary(v, s)
    assert got[("Заключение", "Справочно: много ВОР на одну строку СО")] == "3"
    assert "сведены в" in got[("Заключение", "Итог")]
    header, rows = sheets.summary([], [])
    assert [row for row in rows if row[0] == "Заключение"] == [["Заключение", "Итог", "Замечаний нет"]]


def test_summary_conclusion_gives_advice_for_fixes():
    v = [vor("a", "1", "Работа", refs="9")]
    got = _summary(v, [so("4", "Другая", key=link_table._key("Ш", "1", 100, "4"))])
    text = got[("Заключение", "Исправить: пункт СО не найден")]
    assert text.startswith("1 (п. 9)") and "исправить ссылки в ВОР" in text


