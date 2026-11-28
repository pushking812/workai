from core.parsers.header_profiles import parse_table

HEAD = ["№ п/п", "№ в ЛСР", "Наименование работ", "Ед. изм.", "Кол-во"]

# Шапка кабельного журнала (три уровня): блок «Проложен» отбрасывается.
JOURNAL_HEAD = [
    ["Обозначение кабеля, провода", "Трасса", "Трасса", "Кабель, провод", "Кабель, провод",
     "Кабель, провод", "Кабель, провод", "Кабель, провод", "Кабель, провод"],
    ["Обозначение кабеля, провода", "Начало", "Конец", "По проекту", "По проекту", "По проекту",
     "Проложен", "Проложен", "Проложен"],
    ["Обозначение кабеля, провода", "Начало", "Конец", "Марка", "Кол, число и сечение жил",
     "Длина, м", "Марка", "Кол, число и сечение жил", "Длина, м"],
]
# Строка журнала: обозначение, трасса, марка, жильность и длина по проекту и по факту.
JOURNAL_ROW = ["3061/5", "Щит", "Прибор", "ВВГнг(А)-LS", "3х2,5", "10",
               "ВВГнг(А)-LS", "3х2,5", "10"]


def test_headerless_continuation_keeps_first_table_columns():
    first = parse_table([HEAD, ["1", "2", "3", "4", "5"], ["1", "", "Труба", "м", "7"]])
    cont = parse_table([["18", "", "Кран", "шт", "3"], ["19", "", "Тройник", "шт", "4"]], like=first)
    assert cont.headers == first.headers
    assert cont.rows[0] == ["18", "", "Кран", "шт", "3"]


def test_headerless_continuation_with_extra_empty_cells():
    # Часть строк .doc приходит с лишней пустой ячейкой справа (10 вместо 5+1).
    first = parse_table([HEAD, ["1", "2", "3", "4", "5"], ["1", "", "Труба", "м", "7"]])
    cont = parse_table(
        [
            ["34", "", "Кабель", "м", "10", ""],
            ["35", "", "Кран", "шт", "3"],
            ["36", "", "Тройник", "шт", "4", ""],
        ],
        like=first,
    )
    assert cont.headers == first.headers
    assert [row[0] for row in cont.rows] == ["34", "35", "36"]
    assert all(len(row) == len(first.headers) for row in cont.rows)


def test_headerless_extra_nonempty_column_is_not_forced():
    first = parse_table([HEAD, ["1", "2", "3", "4", "5"], ["1", "", "Труба", "м", "7"]])
    cont = parse_table([["34", "", "Кабель", "м", "10", "лишнее"]], like=first)
    assert not any(cont.headers)


def test_headerless_other_width_is_not_forced():
    first = parse_table([HEAD, ["1", "2", "3", "4", "5"], ["1", "", "Труба", "м", "7"]])
    cont = parse_table([["18", "Кран", "шт"]], like=first)
    assert not any(cont.headers)


def test_journal_continuation_gets_first_table_columns():
    """Продолжение журнала без шапки — колонки первой таблицы, а не свои.

    Иерархическая таблица раньше не отдавала шапку продолжению: строка из 9
    ячеек накладывалась на 6 заголовков и данные съезжали (длина читалась как
    марка).
    """
    first = parse_table(JOURNAL_HEAD + [JOURNAL_ROW])
    cont = parse_table([["3061/6", "Щит", "Розетка", "ВВГнг(А)-LS", "3х1,5", "5",
                         "ВВГнг(А)-LS", "3х1,5", "5"]], like=first)
    assert cont.headers == first.headers
    assert len(cont.rows[0]) == len(cont.headers)
    assert not [name for name in cont.headers if "Проложен" in name]
    row = dict(zip(cont.headers, cont.rows[0]))
    assert row["ОбозначениеКабеляПро"] == "3061/6"
    assert row["Трасса|Конец"] == "Розетка"
    assert row["КабельПровод|ПоПроекту|Марка"] == "ВВГнг(А)-LS"
    assert row["КабельПровод|ПоПроекту|ДлинаМ"] == "5"


def test_journal_continuation_section_row_keeps_columns():
    """Строка-раздел продолжения не съезжает в колонку длины."""
    first = parse_table(JOURNAL_HEAD + [JOURNAL_ROW])
    cont = parse_table([["КЛ-6кВ"] * 9,
                        ["3061/6", "Щит", "Розетка", "ВВГнг(А)-LS", "3х1,5", "5", "", "", ""]],
                       like=first)
    rows = [dict(zip(cont.headers, row)) for row in cont.rows]
    assert rows[0]["ОбозначениеКабеляПро"] == "КЛ-6кВ"
    assert rows[1]["ОбозначениеКабеляПро"] == "3061/6"
    assert rows[1]["КабельПровод|ПоПроекту|ДлинаМ"] == "5"


def test_journal_continuation_without_tail_columns_is_padded():
    """У продолжения нет хвостовых колонок — строки дополняются до шапки.

    Пустые ячейки docx не отдаёт, поэтому последние строки журнала приходят
    короче шапки; без дополнения данные встали бы под чужие заголовки.
    """
    first = parse_table(JOURNAL_HEAD + [JOURNAL_ROW])
    cont = parse_table([["3061/6", "Щит", "Розетка", "ВВГнг(А)-LS", "3х1,5"]], like=first)
    assert cont.headers == first.headers
    row = dict(zip(cont.headers, cont.rows[0]))
    assert row["ОбозначениеКабеляПро"] == "3061/6"
    assert row["КабельПровод|ПоПроекту|КолЧислоИСечЖил"] == "3х1,5"
    assert row["КабельПровод|ПоПроекту|ДлинаМ"] == ""


def test_narrow_table_after_journal_is_not_its_continuation():
    """Таблица в 2–3 колонки после журнала — не продолжение (примечания)."""
    first = parse_table(JOURNAL_HEAD + [JOURNAL_ROW])
    cont = parse_table([["Примечание", "Текст пояснения"]], like=first)
    assert any(name.strip() for name in cont.headers)


def test_stage_codes_are_inherited_by_continuation():
    """Шифры стадий из шапки относятся к документу: продолжение их наследует."""
    head = ["№ п/п", "Наименование работ", "Кол-во (стадия Р) ЕСТ-1-ИОС2.2.ВОР"]
    first = parse_table([head, ["1", "Труба", "7"]])
    cont = parse_table([["2", "Кран", "3"]], like=first)
    assert first.stage_codes == {"Р": "ЕСТ-1-ИОС2.2.ВОР"}
    assert cont.stage_codes == first.stage_codes
