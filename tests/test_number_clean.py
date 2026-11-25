from core import kits
from core.parsers.header_profiles import clean_row_numbers, parse_table, suspect_row_numbers


def test_row_numbers_not_modified():
    rows = [["18)", "Работа"], ["1.2.", "x"]]
    assert clean_row_numbers(["№ п/п", "Наименование"], rows) == rows


def test_suspect_row_numbers():
    rows = [["18)", "Работа"], ["1.2.", "x"], ["", "Раздел"], ["Итого", "y"], ["№ 5", "z"]]
    assert suspect_row_numbers(["№ п/п", "Наименование"], rows) == ["18)", "№ 5"]


def test_suspect_other_columns_ignored():
    assert suspect_row_numbers(["Наименование", "Ед. изм."], [["a1)", "b)"]]) == []


def test_repeated_item_number_moves_from_name_even_below_threshold():
    rows = [["1", "2", "3"]]
    for i in range(1, 9):
        rows.append([f"13.{i}", f"Прибор {i}", "шт"])
    rows += [
        ["14.1", "Кабель 1x2", "м"],
        ["14.1", "Кабель 1x2", "м"],
        ["", "14.1 Кабель 1x2", "м"],
        ["", "14.1 Кабель 1x2", "м"],
        ["14.2", "Кабель 3x2", "м"],
        ["", "14.2 Кабель 3x2", "м"],
    ]
    parsed = parse_table([["Поз.", "Наименование", "Ед. изм."]] + rows)
    tail = parsed.rows[-6:]
    assert [r[0] for r in tail] == ["14.1", "14.1", "14.1", "14.1", "14.2", "14.2"]
    assert {r[1] for r in tail[:4]} == {"Кабель 1x2"}
    assert tail[5][1] == "Кабель 3x2"


def test_parse_table_flags_bracket_number():
    table = [
        ["№ п/п", "Наименование работ", "Ед. изм.", "Кол-во"],
        ["1", "Раздел", "", ""],
        ["18)", "Монтаж", "шт", "2"],
    ]
    parsed = parse_table(table)
    idx = parsed.headers.index("№ п/п")
    assert [r[idx] for r in parsed.rows][-1] == "18)"
    assert parsed.number_issues == ["18)"]


def test_number_moves_from_name_to_position_column():
    table = [
        ["Поз.", "Наименование и техническая характеристика", "Кол-во"],
        ["1", "2", "3"],
        ["", "1. 2. Прибор", "1"],
        ["", "1. 3. Кабель", "3"],
        ["", "1. 4 Разъем", "4"],
        ["", "2.", "5"],
        ["", "2. 1. Шина", "6"],
        ["", "100 шт", "7"],
        ["2.2", "Уже есть", "8"],
    ]
    rows = parse_table(table).rows
    assert [(r[0], r[1]) for r in rows] == [
        ("1.2", "Прибор"),
        ("1.3", "Кабель"),
        ("1.4", "Разъем"),
        ("2", ""),
        ("2.1", "Шина"),
        ("", "100 шт"),
        ("2.2", "Уже есть"),
    ]


def test_numbers_not_moved_below_threshold():
    table = [
        ["Поз.", "Наименование", "Кол-во"],
        ["1", "2", "3"],
        ["", "1. Прибор", "1"],
        ["", "Оборудование", ""],
        ["", "Кабели", ""],
        ["", "2. Кабель", "3"],
    ]
    rows = parse_table(table).rows
    assert [(r[0], r[1]) for r in rows] == [
        ("", "1. Прибор"), ("", "Оборудование"), ("", "Кабели"), ("", "2. Кабель")]


def test_numbers_moved_with_some_unnumbered_rows():
    table = [
        ["Поз.", "Наименование", "Кол-во"],
        ["1", "2", "3"],
        ["", "1. Прибор", "1"],
        ["", "2. Кабель", "3"],
        ["", "3. Шина", "3"],
        ["", "4. Шкаф", "3"],
        ["", "Раздел", ""],
    ]
    rows = parse_table(table).rows
    assert [r[0] for r in rows] == ["1", "2", "3", "4", ""]


def test_wrapped_name_merged_by_sequence():
    table = [
        ["№ п/п", "Наименование", "Ед. изм.", "Кол-во"],
        ["1", "2", "3", "4"],
        ["2.36", "Труба", "м", "5"],
        ["2.37", "Труба с", "м", "6"],
        ["", "воздуховодами", "", ""],
        ["2.38", "Хомут", "шт", "7"],
        ["3.", "Кабельная продукция", "", ""],
        ["3.1", "Кабель", "м", "1"],
    ]
    rows = parse_table(table).rows
    assert [(r[0], r[1]) for r in rows] == [
        ("2.36", "Труба"),
        ("2.37", "Труба с воздуховодами"),
        ("2.38", "Хомут"),
        ("3.", "Кабельная продукция"),
        ("3.1", "Кабель"),
    ]


def test_wrap_before_section_merged():
    table = [
        ["№ п/п", "Наименование", "Ед. изм.", "Кол-во"],
        ["1", "2", "3", "4"],
        ["2.44", "Труба", "м", "5"],
        ["2.45", "Труба с", "м", "6"],
        ["", "воздуховодами", "", ""],
        ["3", "Кабельная продукция", "", ""],
        ["3.1", "Кабель", "м", "1"],
    ]
    names = [r[1] for r in parse_table(table).rows]
    assert names == ["Труба", "Труба с воздуховодами", "Кабельная продукция", "Кабель"]


def test_text_in_position_column_with_name_number_is_flagged():
    table = [
        ["Поз.", "Наименование", "Кол-во"],
        ["1", "2", "3"],
        ["УПСД ЭЭ (ЕДЦМ)", "1. Шкаф", "1"],
        ["", "1.1 Шина", "2"],
    ]
    parsed = parse_table(table)
    assert [(r[0], r[1]) for r in parsed.rows] == [("УПСД ЭЭ (ЕДЦМ)", "1. Шкаф"), ("1.1", "Шина")]
    assert parsed.number_issues == ["УПСД ЭЭ (ЕДЦМ)"]


def test_kit_info_reports_number_issues_but_check_ignores_them():
    row = {
        "id": 1,
        "path": "ЕСТ-ПМ-80825-Р-1-АГПП/ИЗМ0/a.docx",
        "doc_code": "ЕСТ-ПМ-80825-Р-1-АГПП.ВОР",
        "revision": 0,
        "meta_json": '{"number_issues": ["18)"]}',
    }
    info = kits.kit_info(row)
    assert "18)" in info["kit_problem"]
    assert kits.check_kits([row]) == []




def test_repeated_number_all_in_names_column_empty():
    rows = [['1', '2', '3']]
    rows.append(['', '14. Раздел', ''])
    for _ in range(4):
        rows.append(['', '14.1 Кабель 1x2', 'м'])
    rows.append(['', '14.2 Коробка', 'шт'])
    rows.append(['', '14.3 Лента', 'шт'])
    t = [['Поз.', 'Наименование', 'Ед. изм.']] + rows
    parsed = parse_table(t)
    nums = [r[0] for r in parsed.rows if r[1].startswith('Кабель')]
    assert nums == ['14.1'] * 4


def test_wrapped_supplier_is_merged_with_name():
    """«Поставщик», разбитый на две строки таблицы, дописывается к пункту (как наименование)."""
    from core.parsers.header_profiles import expand_ditto, merge_wrapped_names
    headers = ['Поз.', 'Наименование и техническая характеристика', 'Тип', 'Поставщик',
               'Ед. изме- ре- ния', 'Коли- чест- во']
    rows = [
        ['2.40', 'Клапан сброса избыточного давления', 'КСИД', 'АСПТ Спецавтоматика', 'шт.', '8'],
        ['2.41', 'Автономный модуль с кронштейном с 2-мя', 'FireDETEC', 'ООО «Пожарная', 'к-т', '2'],
        ['', 'распылительными насадками', '', 'Автоматика»', '', ''],
        ['2.42', 'Автономный модуль с заправкой', 'FireDETEC', '- // -', 'шт.', '1'],
    ]
    merged = merge_wrapped_names(headers, rows)
    assert len(merged) == 3
    assert merged[1][1] == 'Автономный модуль с кронштейном с 2-мя распылительными насадками'
    assert merged[1][3] == 'ООО «Пожарная Автоматика»'
    # `- // -` ниже берёт уже полное значение поставщика
    ditto = expand_ditto(headers, merged)
    assert ditto[2][3] == 'ООО «Пожарная Автоматика»'

def test_wrapped_name_with_data_in_second_row_is_merged():
    from core.parsers.header_profiles import merge_wrapped_names
    headers = ['Поз.', 'Наименование и техническая характеристика', 'Тип', 'Поставщик', 'Ед. изме- ре- ния', 'Коли- чест- во']
    rows = [
        ['30', 'Громкоговоритель настенный', 'АСР-10', 'НПП', 'шт.', '2'],
        ['31', 'Громкоговоритель для наклонного хода', '', '', 'шт.', ''],
        ['', 'в комплекте с кронштейном', 'АСР-06', '- // -', 'шт.', '1'],
        ['32', 'Громкоговоритель рупорный', 'ГР-10', '- // -', 'шт.', '1'],
    ]
    out = merge_wrapped_names(headers, rows)
    assert len(out) == 3
    assert out[1] == ['31', 'Громкоговоритель для наклонного хода в комплекте с кронштейном', 'АСР-06', '- // -', 'шт.', '1']


SO_HEADERS = ['Поз.', 'Наименование и техническая характеристика', 'Тип', 'Поставщик',
              'Ед. изме- ре- ния', 'Коли- чест- во', 'Приме- чание']


def test_supplier_fragment_row_is_merged_with_item():
    """«Поставщик» разбит на две строки таблицы при пустом наименовании — клеится к пункту.

    Случай АГПП, поз. 4.31: «ООО «Пожарная» + «Автоматика»» в отдельной строке, а
    следующие пункты берут поставщика через `- // -` — он должен получить полное имя.
    """
    from core.parsers.header_profiles import expand_ditto, merge_wrapped_names
    rows = [
        ['4.31', 'Самоклеящаяся стяжка для сенсорной трубки', '', 'ООО «Пожарная', 'шт.', '350', ''],
        ['', '', '', 'Автоматика»', '', '', ''],
        ['4.32', 'Фитинг для прохода сквозь панель', '', '- // -', 'шт.', '11', ''],
        ['4.33', 'Фиксатор для стальной трубы 3/8"', '', '- // -', 'шт.', '16', ''],
    ]
    merged = merge_wrapped_names(SO_HEADERS, rows)
    assert len(merged) == 3
    assert merged[0][:2] == ['4.31', 'Самоклеящаяся стяжка для сенсорной трубки']
    assert merged[0][3] == 'ООО «Пожарная Автоматика»'
    assert merged[0][5] == '350'
    ditto = expand_ditto(SO_HEADERS, merged)
    assert [row[3] for row in ditto] == ['ООО «Пожарная Автоматика»'] * 3


def test_note_fragment_row_is_merged_with_item():
    """«Примечание», разбитое на две строки таблицы, дописывается к пункту."""
    from core.parsers.header_profiles import merge_wrapped_names
    rows = [
        ['12', 'Кабель монтажный', 'МКШ', '', 'м', '290', '100м- надземная часть'],
        ['', '', '', '', '', '', 'остальное- подземная часть'],
        ['13', 'Кабель оптический', '', '', 'м', '580', 'Надземная часть'],
        ['14', 'Коробка монтажная', '', '', 'шт.', '4', ''],
        ['15', 'Труба стальная', '', '', 'м', '12', ''],
    ]
    out = merge_wrapped_names(SO_HEADERS, rows)
    assert len(out) == 4
    assert out[0][6] == '100м- надземная часть остальное- подземная часть'
    assert out[0][5] == '290'
    assert [row[0] for row in out] == ['12', '13', '14', '15']


def test_totals_row_is_not_merged_with_item():
    """Строка-итог без наименования остаётся отдельной, даже когда нумерация ниже продолжается."""
    from core.parsers.header_profiles import merge_wrapped_names
    rows = [
        ['24', 'Кабель', 'КВВГ', '', 'м', '700', ''],
        ['25', 'Кабель монтажный', 'МКШ', '', 'м', '290', ''],
        ['', '', '', '', '', '', 'Итого: надземная часть 340м'],
        ['26', 'Коробка монтажная', '', '', 'шт.', '4', ''],
    ]
    out = merge_wrapped_names(SO_HEADERS, rows)
    assert len(out) == 4
    assert out[2][6] == 'Итого: надземная часть 340м'


def test_ditto_only_row_is_not_merged_with_item():
    """Строка, где заполнены только `- // -`, к пункту не клеится: это не текст переноса."""
    from core.parsers.header_profiles import merge_wrapped_names
    rows = [
        ['1', 'Кабель', 'КВВГ', 'ДКС', 'м', '10', ''],
        ['2', 'Кабель', 'КВВГ', '- // -', 'м', '20', ''],
        ['', '', '', '- // -', '', '', ''],
        ['3', 'Коробка монтажная', '', '- // -', 'шт.', '4', ''],
    ]
    out = merge_wrapped_names(SO_HEADERS, rows)
    assert len(out) == 4

def test_note_only_totals_row_is_dropped():
    """Строка-справка «Итого: …» (только примечание) в данные не попадает.

    Спецификация АИИС ТУЭР (файл id 11122): последняя строка таблицы — четыре
    абзаца «Итого: надземная часть кабель в трубе – 340м …» без номера,
    наименования, типа и объёма. Пунктом она не является, а её числа ломали бы
    сопоставление ВОР↔СО (`core.so_allocation`).
    """
    from core.parsers.header_profiles import drop_note_only_totals
    rows = [
        ['26', 'Кабель монтажный, 2х0,75', 'МКШнг(А)-HF 2x0,75', '', 'м', '290',
         '100м- надземная часть'],
        ['', '', '', '', '', '',
         'Итого: надземная часть кабель в трубе – 340м; подземная часть – 100м'],
    ]
    out = drop_note_only_totals(SO_HEADERS, rows)
    assert len(out) == 1
    assert out[0][0] == '26'


def test_totals_text_with_name_is_kept():
    """«Итого» в примечании пункта с наименованием строку не убирает."""
    from core.parsers.header_profiles import drop_note_only_totals
    rows = [['7', 'Кабель', 'КВВГ', '', 'м', '10', 'Итого: 10м']]
    assert drop_note_only_totals(SO_HEADERS, rows) == rows


def test_totals_text_with_quantity_is_kept():
    """Строка с примечанием-итогом, но заполненным объёмом остаётся."""
    from core.parsers.header_profiles import drop_note_only_totals
    rows = [['', '', '', '', 'м', '340', 'Итого: 340м']]
    assert drop_note_only_totals(SO_HEADERS, rows) == rows


def test_note_only_row_without_totals_prefix_is_kept():
    """Без номера и наименования, но примечание не итог — строку разбирает склейка."""
    from core.parsers.header_profiles import drop_note_only_totals
    rows = [['', '', '', '', '', '', 'Надземная часть']]
    assert drop_note_only_totals(SO_HEADERS, rows) == rows


def test_parse_table_drops_note_only_totals_row():
    """Через конвейер `parse_table` строка-справка не доходит до данных."""
    table = [SO_HEADERS] + [
        ['26', 'Кабель монтажный, 2х0,75', 'МКШнг(А)-HF 2x0,75', '', 'м', '290', ''],
        ['', '', '', '', '', '', 'Итого: надземная часть – 340м; подземная часть – 100м'],
    ]
    parsed = parse_table(table)
    assert [row[0] for row in parsed.rows] == ['26']
    assert parsed.rows[0][6] == ''

