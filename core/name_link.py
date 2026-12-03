"""Эталон на Python: связь по наименованию и подсказка «ссылка, вероятно, сдвинута».

Зеркало PQ/ВОР+СО/запросы/СвязьПоИмени.pq и блока 7 запроса Ошибки.pq. Правка правила - в обоих местах.
Сверка с Excel: scripts/compare_name_link.py.

Строки - словари с именами столбцов запросов PQ (ВОР_Строки, СО_Строки, ВОР_СвязьСО, Связь_ВОР_СО).
"""
import re

_SEP = ["/", ",", "(", ")", ";", ":", "-", "–", "—", "«", "»", '"', "'", "\xa0", "\n", "\r", "\t", "=", "+", "*", "[", "]", "|", " "]
_DIGIT = re.compile(r"[0-9]")


def _t(x):
    return "" if x is None else str(x)


def has_digit(w):
    return bool(_DIGIT.search(w))


def words(text):
    """Слова наименования: нижний регистр, ё->е, слова без цифр короче 3 знаков выброшены,
    слово без цифр - первые 5 знаков, слово с цифрой - целиком; без повторов, порядок сохранён."""
    s = _t(text).lower().replace("ё", "е")
    for d in _SEP:
        s = s.replace(d, " ")
    out = []
    for w in s.split(" "):
        w = w.strip(".")
        if len(w) >= 3 or has_digit(w):
            out.append(w if has_digit(w) else w[:5])
    return list(dict.fromkeys(out))


def fits(so_words, vor_words):
    """Все слова наименования СО (не меньше двух) есть в наименовании ВОР."""
    return len(so_words) >= 2 and set(so_words) <= set(vor_words)


def _best(cands):
    """cands: [(i, j, k)] -> [(i, j, k, ok_vor_unique_best, ok_so_unique_best)]"""
    by_v, by_s = {}, {}
    for i, j, k in cands:
        by_v.setdefault(i, []).append(k)
        by_s.setdefault(j, []).append(k)
    mv = {i: (max(ks), ks.count(max(ks))) for i, ks in by_v.items()}
    ms = {j: (max(ks), ks.count(max(ks))) for j, ks in by_s.items()}
    out = []
    for i, j, k in cands:
        out.append((i, j, k, mv[i], ms[j]))
    return out


def _so_id(r):
    return "#".join((_t(r.get("КлючСО")), _t(r.get("ИмяФайла")), _t(r.get("Таблица")), _t(r.get("Строка"))))


def name_match(vor_rows, so_rows, links):
    """Связь по наименованию для строк, не связанных по номеру (СвязьПоИмени.pq).

    vor_rows - ВОР_Строки, so_rows - СО_Строки, links - ВОР_СвязьСО (нужны ИдСтроки и КлючСО).
    Возвращает список записей: Статус «по наименованию» (одна на пару) или «неоднозначно» (одна на строку ВОР).
    """
    so_keys = {_t(r["КлючСО"]) for r in so_rows}
    linked_ids = {_t(l["ИдСтроки"]) for l in links}
    linked_keys = {_t(l["КлючСО"]) for l in links}
    lost = {_t(l["ИдСтроки"]) for l in links if _t(l["КлючСО"]) not in so_keys}
    vor_ids = lost | {_t(v["ИдСтроки"]) for v in vor_rows if _t(v["ИдСтроки"]) not in linked_ids}
    vo = [v for v in vor_rows if _t(v["ИдСтроки"]) in vor_ids]
    so = [s for s in so_rows if _t(s["КлючСО"]) not in linked_keys]

    vw = [words(v["НаименованиеРабот"]) for v in vo]
    sw = [words(s["НаименованиеИТехХар"]) for s in so]
    sprim = [[w for w in words(s.get("Примечание")) if not has_digit(w)] for s in so]
    vsec = [words(v.get("Раздел")) for v in vo]
    ssec = [[w for w in words(s.get("Раздел")) if not has_digit(w)] for s in so]

    cands = []
    for i, v in enumerate(vo):
        for j, s in enumerate(so):
            if v["ШифрПроекта"] != s["ШифрПроекта"] or v["НомИзмПроекта"] != s["НомИзмПроекта"]:
                continue
            if not fits(sw[j], vw[i]):
                continue
            k = (len(sw[j]) * 1000000
                 + min(len(set(sprim[j]) & set(vw[i])), 999) * 1000
                 + min(len(set(ssec[j]) & set(vsec[i])), 999))
            cands.append((i, j, k))

    exact, amb = [], {}
    for i, j, k, (mv, nv), (ms, ns) in _best(cands):
        if k == mv and k == ms and nv == 1 and ns == 1:
            exact.append((i, j))
        elif k == mv or k == ms:
            amb.setdefault(i, []).append(j)

    res = []
    for i, j in exact:
        v, s = vo[i], so[j]
        res.append(_record("по наименованию", v, s, 1, _t(s["NПП"])))
    for i, js in amb.items():
        js = sorted(js)
        v, s = vo[i], so[js[0]]
        res.append(_record("неоднозначно", v, s, len(js),
                           ", ".join(_t(so[x]["NПП"]) for x in js[:5])))
    return res


def _record(status, vor_row, so_row, count, numbers):
    """Запись `СвязьПоИмени.pq`: поля ВОР и СО, статус, число подходящих пунктов СО и первые номера."""
    return {"Статус": status, "ИдСтроки": vor_row.get("ИдСтроки"),
            "ШифрПроекта": vor_row.get("ШифрПроекта"), "НомИзмПроекта": vor_row.get("НомИзмПроекта"),
            "ДатаИзм": vor_row.get("ДатаИзм"), "NПП": vor_row.get("NПП"),
            "НаименованиеВОР": _t(vor_row.get("НаименованиеРабот")),
            "ДатаСО": so_row.get("ДатаИзм"), "NППСО": so_row.get("NПП"),
            "НаименованиеСО": _t(so_row.get("НаименованиеИТехХар")), "КлючСО": so_row.get("КлючСО"),
            "СтрокСО": count, "Номера": numbers}


_X = "[xх×]"
_SECTION = re.compile(r"\d+(?:[.,]\d+)?(?:\s*" + _X + r"\s*\d+(?:[.,]\d+)?)+(?:/\d+)?", re.I)
_MARK_TOKEN = re.compile(r"[A-Za-zА-Яа-я][A-Za-zА-Яа-я0-9()\-]*")
# Русское слово с дефисом («пассажир-кассир») — не марка: нужна цифра, латинская буква или «(».
_MARK_SIGN = re.compile(r"[0-9A-Za-z(]")


def marks(text):
    """Марки в наименовании: слова от 5 знаков с «-» или «(» (ПвБПнг(А)-HF-3х70, МКШнг(А)-HF), нижний регистр, без ГОСТ."""
    out = set()
    for tok in _MARK_TOKEN.findall(_t(text)):
        tok = tok.lower().strip("-")
        if (len(tok) >= 5 and ("-" in tok or "(" in tok) and not tok.startswith("гост")
                and _MARK_SIGN.search(tok)):
            out.add(tok)
    return out


def sections(text):
    """Сечения («3х70/35», «5x0,75», «2x2x0.52») в единой записи: нижний регистр, латинская x, точка."""
    out = set()
    for sec in _SECTION.findall(_t(text)):
        sec = re.sub(r"\s", "", sec.lower()).replace(",", ".").replace("х", "x").replace("×", "x")
        out.add(sec)
    return out


def mark_hints(vor_rows, so_rows):
    """Подсказки «возможная пара в СО» для строк ВОР без ссылки: общая марка и, если сечение есть
    с обеих сторон, общее сечение; шифр и номер изменения равны.

    vor_rows - строки ВОР (ИдСтроки, ШифрПроекта, НомИзмПроекта, НаименованиеРабот), so_rows - СО_Строки.
    Возвращает {ИдСтроки: [(NПП, наименование СО)]}: пункты без повторов, в порядке СО. Это только
    подсказка: связи и суммы она не меняет (ложные пары возможны: марка может стоять в описании другой работы).
    """
    so = []
    for s in so_rows:
        text = " ".join(x for x in (_t(s.get("НаименованиеИТехХар")), _t(s.get("ТипМаркаОбозначение"))) if x)
        so.append((s, marks(text), sections(text)))
    res = {}
    for v in vor_rows:
        name = _t(v.get("НаименованиеРабот"))
        vm, vs = marks(name), sections(name)
        if not vm:
            continue
        found = []
        for s, sm, ss in so:
            if v.get("ШифрПроекта") != s.get("ШифрПроекта") or v.get("НомИзмПроекта") != s.get("НомИзмПроекта"):
                continue
            if not (vm & sm) or (vs and ss and not (vs & ss)):
                continue
            item = (_t(s.get("NПП")), _t(s.get("НаименованиеИТехХар")))
            if item not in found:
                found.append(item)
        if found:
            res[v.get("ИдСтроки")] = found
    return res


def shift_hints(link_rows, so_rows):
    """Подсказки «ссылка, вероятно, сдвинута» (блок 7 в Ошибки.pq).

    link_rows - Связь_ВОР_СО (34 столбца), so_rows - СО_Строки.
    Строка ВОР не подтверждена, если ни у одной связанной строки СО все слова не входят в её наименование;
    строка СО не подтверждена, если её не подтверждает ни одна связанная ВОР. Пара берётся, если она единственная
    лучшая и для ВОР, и для СО (оценка = число слов СО), шифр и номер изменения равны.
    """
    seen = set()
    vor_info = {}      # ИдСтроки -> запись ВОР (первая)
    vor_ok = {}        # ИдСтроки -> подтверждена
    vor_refs = {}      # ИдСтроки -> номера пунктов СО
    so_ok = set()
    for r in link_rows:
        sid = "#".join((_t(r["КлючСО"]), _t(r["СО_ИмяФайла"]), _t(r["СО_Таблица"]), _t(r["СО_Строка"])))
        tag = (r["ИдСтроки"], sid, _t(r["NППСО"]))
        if tag in seen:
            continue
        seen.add(tag)
        ok = fits(words(r["СО_НаименованиеИТехХар"]), words(r["НаименованиеРабот"]))
        vor_info.setdefault(r["ИдСтроки"], r)
        vor_ok[r["ИдСтроки"]] = vor_ok.get(r["ИдСтроки"], False) or ok
        refs = vor_refs.setdefault(r["ИдСтроки"], [])
        if _t(r["NППСО"]) not in refs:
            refs.append(_t(r["NППСО"]))
        if ok:
            so_ok.add(sid)

    vo = [vor_info[i] for i in vor_info if not vor_ok[i]]
    so = [s for s in so_rows if _so_id(s) not in so_ok]
    vw = [words(v["НаименованиеРабот"]) for v in vo]
    sw = [words(s["НаименованиеИТехХар"]) for s in so]
    cands = []
    for i, v in enumerate(vo):
        for j, s in enumerate(so):
            if v["ШифрПроекта"] == s["ШифрПроекта"] and v["НомИзмПроекта"] == s["НомИзмПроекта"] and fits(sw[j], vw[i]):
                cands.append((i, j, len(sw[j])))
    res = []
    for i, j, k, (mv, nv), (ms, ns) in _best(cands):
        if k == mv and k == ms and nv == 1 and ns == 1:
            v, s = vo[i], so[j]
            res.append({"ИдСтроки": v["ИдСтроки"], "NПП": _t(v["NПП"]), "КлючСО": s["КлючСО"], "NППСО": _t(s["NПП"]),
                        "СО_ИмяФайла": s.get("ИмяФайла"), "СО_Таблица": s.get("Таблица"),
                        "СО_Строка": s.get("Строка"),
                        "Ссылки": ", ".join(vor_refs[v["ИдСтроки"]])})
    return res
