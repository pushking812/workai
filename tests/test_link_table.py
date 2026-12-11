"""core/pq_model/link_table.py: связь ВОР — СО (34 колонки) на синтетических данных.

Эталон — `PQ/ВОР+СО/шаблон ВОР+СО.xlsx` → `Связь_ВОР_СО`; сверка на комплектах —
`scripts/pq_vs_python.py --kind link` (описано в `docs/pq_parity.md`).
"""
from core.pq_model import link_table


def vor(i, npp, name, ed="шт.", kol=1, refs="", row=None, date=100, section=""):
    """Строка `ВОР_Строки` с полями, которые нужны связи."""
    return {"ИдСтроки": i, "ШифрПроекта": "Ш", "НомИзмПроекта": "1", "ДатаИзм": date,
            "ИмяФайла": "вор.docx", "Таблица": 1, "Строка": row or npp, "Раздел": section,
            "NПП": npp, "НаименованиеРабот": name, "ЕдИзм": ed, "КолВо": kol,
            "ДопКолВО": "", "NППРДСО": refs}


def so(npp, name, key="K", ed="шт.", kol=1, note="", row=None, date=100, section=""):
    """Строка `СО_Строки` (ключ по умолчанию совпадает с датой 100 → 1900-04-09)."""
    return {"ИдСтроки": f"со|{key}", "ШифрПроекта": "Ш", "НомИзмПроекта": "1", "ДатаИзм": date,
            "ИмяФайла": "со.doc", "Таблица": 1, "Строка": row or npp, "Раздел": section,
            "NПП": npp, "НаименованиеИТехХар": name, "ЕдИзм": ed, "КолВо": kol,
            "Примечание": note, "КлючСО": key}


def test_link_header_is_the_template_header():
    """Шапка — эталон модели `Связь_ВОР_СО`, 34 колонки в порядке запроса."""
    assert len(link_table.COLUMNS) == 34
    assert link_table.COLUMNS[:3] == ("ИдСтроки", "ШифрПроекта", "НомИзмПроекта")
    assert link_table.COLUMNS[14:16] == ("КлючСО", "СО_ИмяФайла")
    assert link_table.COLUMNS[25:] == ("ВОР_СтрокГруппы", "СО_СтрокГруппы", "СО_УчтеноОдинРаз",
                                       "ВОР_УчтеноОдинРаз", "СтатусПары", "ОценкаПары", "ЭтоПара",
                                       "СО_Справочно", "Сравнимо")


def test_book_header_adds_so_type_code_supplier():
    """Книга `ВОР+СО`: эталон плюс тип, код и поставщик СО сразу после наименования СО."""
    cols = link_table.BOOK_COLUMNS
    assert len(cols) == 37
    assert [c for c in cols if c not in link_table.COLUMNS] == [
        "СО_ТипМаркаОбозначение", "СО_КодПродукции", "СО_Поставщик"]
    at = cols.index("СО_НаименованиеИТехХар")
    assert cols[at + 1:at + 5] == ("СО_ТипМаркаОбозначение", "СО_КодПродукции",
                                   "СО_Поставщик", "СО_ЕдИзм")


def test_book_table_carries_so_type_code_supplier():
    """Значения типа, кода и поставщика берутся из строки СО пары."""
    key = link_table._key("Ш", "1", 100, "4")
    v = [vor("v1", "1.1", "Работа", refs="4")]
    s = [dict(so("4", "Работа", key=key), ТипМаркаОбозначение="ВВГнг(А)-LS 3х2,5",
              КодПродукции="1234", Поставщик="ООО «Завод»")]
    row = dict(zip(link_table.BOOK_COLUMNS, link_table.table(v, s, link_table.BOOK_COLUMNS)[0]))
    assert (row["СО_ТипМаркаОбозначение"], row["СО_КодПродукции"], row["СО_Поставщик"]) == (
        "ВВГнг(А)-LS 3х2,5", "1234", "ООО «Завод»")
    assert len(link_table.table(v, s)[0]) == 34  # эталон PQ не меняется


def test_strict_key_links_row_to_so():
    """Точный ключ `Шифр|НомИзм|Дата|NПП` связывает строки без флага «без даты»."""
    key = link_table._key("Ш", "1", 100, "4")
    v = [vor("v1", "1.1", "Работа", refs="4")]
    s = [so("4", "Работа", key=key)]
    links = link_table.by_number(v, s)
    assert [(x["NПП"], x["КлючСО"], x["СвязьБезДаты"]) for x in links] == [("4", key, 0)]


def test_key_without_date_takes_nearest_row():
    """Ключа с датой нет — берётся тот же пункт без даты, ближайший по дате изменения."""
    v = [vor("v1", "1.1", "Работа", refs="4", date=100)]
    s = [so("4", "Работа", key="far", row=1, date=400),
         so("4", "Работа", key="near", row=2, date=105)]
    link = link_table.by_number(v, s)[0]
    assert (link["КлючСО"], link["СвязьБезДаты"], link["ДатаСО"]) == ("near", 1, 105)


def test_numbers_from_reference_are_cleaned():
    """Номера из `NППРДСО`: крайние точки убираются, недопустимые значения отбрасываются."""
    assert link_table._numbers("12.,.4.15,2-8.,12") == ["12", "4.15"]
    assert link_table._numbers("") == []
    assert link_table._numbers("4, 5") == ["4"]  # пробел в номере недопустим (как fnOnlyAllowedChars)


def test_name_pair_is_added_to_the_link():
    """Строка без ссылки на СО связывается однозначной парой «по наименованию»."""
    v = [vor("v1", "1.8", "Речевой автоинформатор настенный", refs="")]
    s = [so("1.11", "Речевой автоинформатор", key="K11")]
    links = link_table.link_rows(v, s)
    assert [(x["ИдСтроки"], x["КлючСО"], x["СвязьПоИмени"], x["NППВОР"]) for x in links] == [
        ("v1", "K11", 1, "1.8")]


def test_rows_without_number_are_not_linked():
    """Строка СО без `NПП` и строка ВОР без `ИдСтроки` в связь не входят (`СО_Строки`/`ВОР_Строки`)."""
    key = link_table._key("Ш", "1", 100, "4")
    v = [vor("v1", "1.1", "Работа", refs="4"), vor("", "1.2", "Работа", refs="4")]
    s = [so("4", "Работа", key=key), so("", "Работа", key="K9", row=9)]
    assert len(link_table.table(v, s)) == 1


def test_table_row_counts_shares_and_flags():
    """Одна строка ВОР на одну строку СО: вся доля одной паре, флаги как в запросе."""
    key = link_table._key("Ш", "1", 100, "4")
    v = [vor("v1", "1.1", "Работа", refs="4", kol=2, row=3)]
    s = [so("4", "Работа", key=key, kol=2, row=7)]
    header, rows = list(link_table.COLUMNS), link_table.table(v, s)
    assert len(rows) == 1
    row = dict(zip(header, rows[0]))
    assert (row["ИдСтроки"], row["NППСО"], row["КлючСО"]) == ("v1", "4", key)
    assert (row["СО_ИмяФайла"], row["СО_Таблица"], row["СО_Строка"]) == ("со.doc", 1, 7)
    assert (row["ВОР_СтрокГруппы"], row["СО_СтрокГруппы"]) == (1, 1)
    assert (row["СО_УчтеноОдинРаз"], row["ВОР_УчтеноОдинРаз"], row["ЭтоПара"]) == (1.0, 1, 1)
    assert (row["СтатусПары"], row["ОценкаПары"], row["Сравнимо"]) == ("единственная", None, 1)
    assert row["СО_Справочно"] in (None, "")

