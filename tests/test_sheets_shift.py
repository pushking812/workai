"""core/pq_model/sheets.py: групповой сдвиг ссылок (`_find_shifts`, `_group_shifts`) на синтетических данных."""
from core.pq_model import link_table, sheets


def vor(i, npp, name, ed="м", kol=1, refs=""):
    return {"ИдСтроки": i, "ШифрПроекта": "Ш", "НомИзмПроекта": "1", "ДатаИзм": 100,
            "ИмяФайла": "вор.docx", "Таблица": 1, "Строка": npp, "Раздел": "",
            "NПП": npp, "НаименованиеРабот": name, "ЕдИзм": ed, "КолВо": kol,
            "ДопКолВО": "", "NППРДСО": refs}


def so(npp, name, ed="м", kol=1):
    return {"ИдСтроки": f"со|{npp}", "ШифрПроекта": "Ш", "НомИзмПроекта": "1", "ДатаИзм": 100,
            "ИмяФайла": "со.doc", "Таблица": 1, "Строка": npp, "Раздел": "",
            "Комплект": "", "NПП": npp, "НаименованиеИТехХар": name, "ЕдИзм": ed, "КолВо": kol,
            "Примечание": "", "КлючСО": link_table._key("Ш", "1", 100, npp)}


VOLUMES = [11, 22, 33, 44, 55, 66, 77, 88]


def shifted_case(count=8, shift=1):
    """ВОР п. n ссылается на СО п. n, а объём ВОР п. n лежит в СО п. n+shift."""
    v = []
    for n in range(1, count + 1):  # у пункта две строки ВОР: V и 1 (сумма V+1), как «наземная»+«подземная»
        v.append(vor(f"v{n}a", f"{n}.1", f"Работа {n}", kol=VOLUMES[n - 1], refs=str(n)))
        v.append(vor(f"v{n}b", f"{n}.2", f"Работа {n} подземная", kol=1, refs=str(n)))
    s = [so(str(n), f"Другое {n}", kol=(VOLUMES[n - 1 - shift] + 1 if n - 1 - shift >= 0 else 5))
         for n in range(1, count + 1 + shift)]
    return v, s


def test_find_shifts_detects_constant_offset():
    vor_sums = {n: (float(VOLUMES[n - 1]), "м") for n in range(1, 9)}
    so_sums = {n + 1: (float(VOLUMES[n - 1]), "м") for n in range(1, 9)}
    so_sums[1] = (5.0, "м")
    assert sheets._find_shifts(vor_sums, so_sums) == (1, list(range(1, 9)))


def test_find_shifts_extends_back_over_coincidence():
    """Пункт 3 случайно совпал и без сдвига (1 = 1), но ВОР(3) = СО(4): сдвиг начинается с него."""
    vor_sums = {1: (60.0, "шт."), 2: (33.0, "шт."), 3: (1.0, "шт.")}
    so_sums = {1: (60.0, "шт."), 2: (33.0, "шт."), 3: (1.0, "шт."), 4: (1.0, "шт.")}
    for n in range(4, 10):
        vor_sums[n] = (float(n * 11), "м")
        so_sums[n + 1] = (float(n * 11), "м")
    assert sheets._find_shifts(vor_sums, so_sums) == (1, list(range(3, 10)))


def test_find_shifts_needs_five_points_and_same_unit():
    vor_sums = {n: (float(VOLUMES[n - 1]), "м") for n in range(1, 5)}
    so_sums = {n + 1: (float(VOLUMES[n - 1]), "м") for n in range(1, 5)}
    assert sheets._find_shifts(vor_sums, so_sums) is None  # только четыре пункта
    vor_sums = {n: (float(VOLUMES[n - 1]), "м") for n in range(1, 9)}
    so_sums = {n + 1: (float(VOLUMES[n - 1]), "шт.") for n in range(1, 9)}
    assert sheets._find_shifts(vor_sums, so_sums) is None  # единицы разные


def test_find_shifts_ignores_equal_volumes_at_same_point():
    """Объёмы сошлись на том же пункте: это не сдвиг (даже если соседний пункт тоже совпал)."""
    vor_sums = {n: (10.0, "м") for n in range(1, 9)}
    so_sums = {n: (10.0, "м") for n in range(1, 10)}
    assert sheets._find_shifts(vor_sums, so_sums) is None


def test_group_shift_replaces_per_point_records_with_one():
    v, s = shifted_case()
    header, rows = sheets.errors_ranked(v, s)
    records = [dict(zip(header, row)) for row in rows]
    shifts = [record for record in records if record["ТипПроблемы"] == sheets.SHIFT_TYPE]
    assert len(shifts) == 1
    record = shifts[0]
    assert record["NПП"] == "1–8" and record["Важность"] == "исправить"
    assert "сдвинуты на -1" in record["Пояснение"] and "ссылки на п. 1 дают 12 м" in record["Пояснение"]
    assert "столько же в СО п. 2" in record["Пояснение"]
    # «проверить вручную» по этим пунктам отдельно больше не показан
    assert not [r for r in records if r["ТипПроблемы"] == "проверить вручную"]


def history(npp, name):
    """Строка СО предыдущего изменения: для сравнения названий нужны номер, название и изм."""
    return {"НомИзмПроекта": "0", "NПП": npp, "НаименованиеИТехХар": name}


def shift_record(header, rows):
    records = [dict(zip(header, row)) for row in rows]
    return next(record for record in records if record["ТипПроблемы"] == sheets.SHIFT_TYPE)


def test_group_shift_not_applied_without_pattern():
    v = [vor(f"v{n}", str(n), f"Работа {n}", kol=n * 7, refs=str(n)) for n in range(1, 9)]
    s = [so(str(n), f"Другое {n}", kol=n * 7 + 1) for n in range(1, 9)]
    header, rows = sheets.errors_ranked(v, s)
    assert sheets.SHIFT_TYPE not in [dict(zip(header, row))["ТипПроблемы"] for row in rows]


def test_shift_cause_previous_revision_when_names_moved():
    """Названия СО пред(n) совпали с текущей СО(n+1) — ссылки остались с прошлой редакции."""
    v, s = shifted_case()
    past = [history(str(n), f"Другое {n + 1}") for n in range(1, 10)]
    record = shift_record(*sheets.errors_ranked(v, s, past))
    assert "Ссылки остались с прошлой редакции" in record["Пояснение"]
    assert "8 из 8" in record["Пояснение"] and "Изм.0" in record["Пояснение"]


def test_shift_cause_half_matches_is_previous_revision():
    """Порог: половина совпавших пунктов и больше — этого достаточно."""
    v, s = shifted_case()
    past = [history(str(n), f"Другое {n + 1}" if n <= 4 else f"Другое {n}")
            for n in range(1, 10)]
    record = shift_record(*sheets.errors_ranked(v, s, past))
    assert "Ссылки остались с прошлой редакции" in record["Пояснение"]


def test_shift_cause_inserted_point_when_vor_matches_new_numbers():
    """Названия СО не совпали, а ВОР подходит текущей СО(n+1) — нумерация СО сдвинулась."""
    v, s = shifted_case()
    for row in v:  # ВОР обновлён по текущей редакции: наименования как у СО на новых номерах
        row["НаименованиеРабот"] = f"Другое {int(str(row['NПП']).split('.')[0]) + 1}"
    past = [history(str(n), f"Другое {n}") for n in range(1, 10)]
    record = shift_record(*sheets.errors_ranked(v, s, past))
    assert "вставили или удалили пункт" in record["Пояснение"]
    assert "Изм.0" in record["Пояснение"] and "16 из 16" in record["Пояснение"]


def test_shift_cause_doubtful_keeps_neutral_text():
    """Ни СО предыдущего изменения, ни строки ВОР не подтверждают причину — нейтральный текст."""
    v, s = shifted_case()
    past = [history(str(n), f"Другое {n}") for n in range(1, 10)]
    record = shift_record(*sheets.errors_ranked(v, s, past))
    assert "Возможная причина" in record["Пояснение"]
    assert "прошлой редакции" not in record["Пояснение"]


def test_shift_cause_without_history_keeps_neutral_text():
    """СО предыдущего изменения нет — прежняя формулировка с двумя возможными причинами."""
    v, s = shifted_case()
    record = shift_record(*sheets.errors_ranked(v, s))
    assert "Возможная причина" in record["Пояснение"]
