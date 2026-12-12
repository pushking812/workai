"""Оборудование на концах трасс КЖ и его пары в спецификации (СО). Только чтение.

Использование (из корня проекта):

    python -m scripts.equipment_check [--db data/app.db] [--ref data/reference.db]
                                      [--out data/exports/probes] [--limit 0]

Шаг 1 задачи «привязать устанавливаемое оборудование к помещениям»: сначала
проверяем, можно ли алгоритмически выделить оборудование из концов трасс и
сопоставить его со строками СО. Книги, БД и справочник не меняются — соединение
открывается `mode=ro`.

Откуда данные:
- КЖ — сохранённые строки документов `PROCESSED` (`document_tables`/
  `document_rows`), колонки «ОбозначениеКабеляПро», «Трасса|Начало»,
  «Трасса|Конец»;
- СО — модель Python `ФайлBinary` (`core.pq_model`, вид `so`): там уже посчитаны
  `Раздел`, количества после сворачивания повторов `NПП` и `КлючСО`.

Как ищется оборудование в тексте трассы:
- текст режется по « / »: так `join_roles` склеил подколонки шапки
  («Шкаф / Устройство / Порт»);
- обозначение — слово, где есть и буквы, и цифры (`SC3.16.1-5`, `ЩА-К`,
  `АСР-03.1.5`); «пом. 1.2.1» обозначением не считается;
- тип — слово-тип перед обозначением (`шкаф`, `щит`, `коммутатор`…). Слова
  целиком: «Кроссовая» и «Аппаратная» — названия помещений, а не оборудование;
- обозначение вида «префикс + код помещения» (`SC3.16.1-5`, `TR0.16.25-2`,
  `PP3.16.1-4.1`) — шкаф/стойка проекта: в СО таких кодов нет (СКС-спецификация
  описывает шкаф моделью `C3 42U`), поэтому они идут отдельным листом
  «Шкафы_по_проекту», а не парой.

Режимы пары (по порядку, первый сработавший побеждает):
1. «обозначение» — нормализованное обозначение КЖ совпало с обозначением СО
   (наименование, марка или код продукции);
2. «вхождение» — обозначение СО входит в обозначение КЖ или наоборот
   (`E2K-EDCM.AHS-SC3.16.1-1-SW1` содержит `SC3.16.1-1`), и строка СО одна;
3. «тип+слова» — тип совпал и не меньше двух значимых слов наименования,
   кандидат ровно один.
Больше одного кандидата в режимах 2–3 — «спорные»: пара не выбирается.

Режим «тип+слова» — подсказка, а не доказательство: на замере 12.12 из 29 110
обозначений он дал 52 пары, и там встречаются разные приборы с похожим описанием
(`MOXA.FRN-02` ↔ `ioLogik E2210`). В книге такие строки видны по колонке «Режим».

Нечёткое сравнение целых обозначений не делается: на замере 12.12 оно давало
0,86–0,88 у ЧУЖИХ шкафов (`SC3.16.1-5` → `SC3.16.2-1`).

Результат — `КЖ_Оборудование.xlsx` в папке `--out`: «Итоги» (по комплектам),
«Пары», «Только_в_КЖ», «Только_в_СО», «Шкафы_по_проекту», «Спорные»,
«Без_обозначения». Код выхода 1 — БД не открылась или у документа ошибка чтения.
"""

from __future__ import annotations

import argparse
import collections
import re
import sqlite3
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable, Sequence

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from core import database, documents_store, route_rooms  # noqa: E402
from core.doc_types import CABLE_LOG, SPEC  # noqa: E402
from core.pq_model import build as pq_build  # noqa: E402
from core.statuses import FileStatus  # noqa: E402
from scripts.report_utils import (  # noqa: E402
    MARK_ERROR, Progress, print_plan, print_summary, reason_of, write_workbook,
)

# Колонки журнала, по которым ищется оборудование (как в книге КЖ, `core.kzh`).
DATA_START = "Трасса|Начало"
DATA_END = "Трасса|Конец"
ENDPOINTS: tuple[tuple[str, str], ...] = ((DATA_START, "Начало"), (DATA_END, "Конец"))
CODE_COLUMN = "ОбозначениеКабеляПро"
MARK_COLUMN = "КабельПровод|ПоПроекту|Марка"
SECTION_COLUMN = "КабельПровод|ПоПроекту|КолЧислоИСечЖил"
# Разделитель склеенных подколонок шапки (`core.documents_import.join_roles`).
SEGMENT_SEPARATOR = " / "

# Режим пары и причины, по которым пары нет.
EXACT = "обозначение"
PART = "вхождение"
WORDS = "тип+слова"
MODES = (EXACT, PART, WORDS)
PROJECT = "шкаф проекта"
ONLY_KZH = "только в КЖ"
AMBIGUOUS = "спорные"
NO_DESIGNATION = "без обозначения"

# Слово текста трассы: внутри допустимы точки, дефисы и «/» (`SC3.16.1-5`,
# `PP.2.16.26-7-MI2-1E1`, `48/S2/E1`).
_TOKEN = re.compile(r"[A-Za-zА-Яа-яЁё0-9][A-Za-zА-Яа-яЁё0-9\-./]*")
# Префикс «пом.»: такие слова — код помещения, а не обозначение оборудования.
_ROOM_PREFIX = re.compile(r"^пом(?:ещ(?:ение|ения|ении)?)?\.?", re.IGNORECASE)
# Семейства обозначений шкафов и стоек проекта после приведения кириллицы к
# латинице (`СP2.16.26-3.1`, `РР3.16.1-5.1`, `SС2.12.4-3`): SC (СКС), TR, PP
# (патч-панель), CP, OK, RR (кросс). Без списка «BTH1.1.4» и «Х1.16.10» —
# обозначения устройств — тоже выглядели бы шкафами.
CABINET_PREFIXES = frozenset({"sc", "tr", "pp", "cp", "ok", "rr"})
# Кириллица, неотличимая от латиницы: префикс «SС» (лат. S + кир. С) — это «SC».
_LOOKALIKE = str.maketrans("авекмнорстух", "abekmhopctyx")
# Шкаф/стойка проекта: префикс и код помещения (`SC3.16.1-5`, `TR0.16.25-2`,
# `PP3.16.1-4.1`, `СP2.16.26-3.1`). «АСР-03.1.5» и «ВПП-24» сюда не попадают:
# после префикса сразу дефис, а кода из трёх чисел нет.
_CABINET = re.compile(
    r"^(?P<prefix>[A-Za-zА-Яа-яЁё]{1,3})[ .]?"
    r"(?P<code>\d{1,2}\.\d{1,2}\.\d{1,3}[а-яА-ЯёЁ]?)(?P<tail>[-.].*)?$")
# Значимое слово наименования для режима «тип+слова».
_WORD = re.compile(r"[A-Za-zА-Яа-яЁё]{5,}")
# Буквенные серии нормализованного обозначения — для быстрого поиска «вхождения».
_LETTER_RUN = re.compile(r"[a-zа-яё]{2,}")

# Тип оборудования: слово целиком. Синонимы ведут к одной подписи.
TYPE_WORDS: dict[str, str] = {
    "шкаф": "шкаф", "шкафы": "шкаф",
    "стойка": "стойка", "стойки": "стойка", "статив": "стойка",
    "щит": "щит", "щиты": "щит",
    "коммутатор": "коммутатор", "коммутаторы": "коммутатор",
    "патч-панель": "патч-панель", "патч": "патч-панель", "панель": "панель",
    "кросс": "кросс", "плинт": "плинт", "плинты": "плинт",
    "коробка": "коробка", "коробки": "коробка", "короб": "коробка",
    "розетка": "розетка", "розетки": "розетка",
    "зажим": "зажим", "зажимы": "зажим",
    "модуль": "модуль", "модули": "модуль",
    "блок": "блок", "контроллер": "контроллер",
    "датчик": "датчик", "извещатель": "извещатель",
    "камера": "камера", "светильник": "светильник",
    "табло": "табло", "оповещатель": "оповещатель",
    "пульт": "пульт", "устройство": "устройство",
    "прибор": "прибор", "аппарат": "аппарат",
    "сервер": "сервер", "регистратор": "регистратор",
}
# Длинные слова идут первыми: «патч-панель» раньше «панели».
_TYPE_RE = re.compile(r"\b(?:%s)\b" % "|".join(
    re.escape(word) for word in sorted(TYPE_WORDS, key=len, reverse=True)),
    re.IGNORECASE)

# Слова наименования, которые не помогают отличить оборудование друг от друга
# (тип сюда попадает отдельно — он сравнивается своим полем).
STOP_WORDS = frozenset({
    "комплект", "комплекте", "составе", "состав", "установка", "установке",
    "крепление", "монтаж", "монтажный", "настенный", "напольный", "навесной",
    "высота", "ширина", "глубина", "степень", "защиты", "питания", "провод",
    "кабель", "кабельный", "помещение", "помещении", "этаж",
    "кроссовая", "аппаратная", "серверная", "вестибюль",
})

# Разделы СО первой ступени, которые считаются оборудованием. «Кабельная
# продукция» и «Монтажные материалы» сюда не входят: их не устанавливают.
EQUIPMENT_SECTIONS = (
    "оборудование", "щитовое", "электроустановочные", "аппаратное",
    "шкафы телекоммуникационные", "средства связи", "программный",
    "изделия", "технологическое оборудование", "светотехнические",
)

# Сколько примеров текста хранить на обозначение и сколько строк «Без
# обозначения» показывать (как в `scripts/route_rooms_check.py`).
EXAMPLES = 3
NO_DESIGNATION_LIMIT = 50
# Минимальная длина нормализованного обозначения для режима «вхождение»:
# короткие («rj45», «щро») дают слишком много случайных вхождений.
PART_MIN = 6


def _percent(part: int, total: int) -> float:
    """Доля в процентах с одним знаком; пустой знаменатель — 0."""
    return round(100.0 * part / total, 1) if total else 0.0


def normalize(text: Any) -> str:
    """Ключ обозначения: нижний регистр, без знаков и пробелов, «ё» -> «е».

    `SC3.16.1-5` -> `sc31615`, `PP.2.16.26-7-MI2-1E1` -> `pp216267mi21e1`.
    """
    return re.sub(r"[^0-9a-zа-яё]", "", str(text or "").casefold().replace("ё", "е"))


def is_designation(token: str) -> bool:
    """Обозначение — слово с буквами и цифрами (`SC3.16.1-5`, `ЩА-К`), не код."""
    return (len(normalize(token)) >= 4 and any(char.isalpha() for char in token)
            and any(char.isdigit() for char in token))


def cabinet_code(token: str) -> str:
    """Код помещения из обозначения шкафа/стойки проекта; пусто, если его нет."""
    match = _CABINET.match(str(token or ""))
    if not match:
        return ""
    prefix = match.group("prefix").casefold().translate(_LOOKALIKE)
    if prefix not in CABINET_PREFIXES:
        return ""
    return match.group("code")


def kind_of(text: str, token: str = "") -> str:
    """Тип оборудования в тексте: слово-тип перед обозначением, иначе первое в тексте."""
    position = text.find(token) if token else -1
    head = text[:position] if position >= 0 else text
    found = _TYPE_RE.findall(head) or _TYPE_RE.findall(text)
    return TYPE_WORDS.get(found[-1].casefold(), "") if found else ""


def words_of(text: str) -> frozenset[str]:
    """Значимые слова наименования: длина от 5 букв, без служебных и типов."""
    result = set()
    for word in _WORD.findall(str(text or "").casefold().replace("ё", "е")):
        if word in STOP_WORDS or word in TYPE_WORDS:
            continue
        result.add(word)
    return frozenset(result)


def equipment_section(section: str) -> bool:
    """Раздел СО первой ступени относится к оборудованию."""
    root = str(section or "").split(" | ")[0].strip().casefold()
    return any(root.startswith(prefix) for prefix in EQUIPMENT_SECTIONS)


@dataclass(frozen=True)
class Candidate:
    """Оборудование, найденное в тексте одного конца трассы."""

    designation: str
    segment: str
    kind: str = ""
    cabinet: str = ""

    @property
    def key(self) -> str:
        """Ключ сравнения обозначения."""
        return normalize(self.designation)


def candidates(text: Any) -> list[Candidate]:
    """Кандидаты оборудования в тексте конца трассы — по одному на обозначение.

    Текст режется по « / » (подколонки шапки), в каждом куске ищутся слова с
    буквами и цифрами. Коды помещений («пом. 1.2.1») и повторы пропускаются.
    """
    found: list[Candidate] = []
    seen: set[str] = set()
    for segment in (part.strip() for part in str(text or "").split(SEGMENT_SEPARATOR)):
        if not segment:
            continue
        for token in _TOKEN.findall(segment):
            if _ROOM_PREFIX.match(token) or not is_designation(token):
                continue
            key = normalize(token)
            if key in seen:
                continue
            seen.add(key)
            found.append(Candidate(designation=token, segment=segment,
                                   kind=kind_of(segment, token),
                                   cabinet=cabinet_code(token)))
    return found


@dataclass
class SoRow:
    """Строка спецификации, по которой ищется пара."""

    document: str
    section: str
    number: str
    name: str
    mark: str
    unit: str
    qty: Any
    equipment: bool
    kind: str
    tokens: frozenset[str] = frozenset()
    words: frozenset[str] = frozenset()


@dataclass(frozen=True)
class Match:
    """Результат поиска обозначения журнала в СО.

    `rows` — строки СО пары (одна или несколько), `rivals` — кандидаты «спорных».
    """

    mode: str
    rows: tuple[int, ...] = ()
    rivals: tuple[int, ...] = ()


def _wrapped(short: str, long: str) -> bool:
    """Короткое обозначение входит в длинное с заметной обвязкой, а не одной цифрой.

    `sc31613` в `e2kedcmahssc31613sw1` — обвязка «e2k…» и «sw1»; а `бкс03пм` в
    `бкс03пм3` отличается одной цифрой — это другая ревизия прибора, не пара.
    """
    if short == long or short not in long:
        return False
    extra = long.replace(short, "", 1)
    return len(extra) >= 3 and any(char.isalpha() for char in extra)


class SoIndex:
    """Строки СО и индексы для сопоставления с обозначениями журнала."""

    def __init__(self, columns: Sequence[str], rows: Iterable[Sequence[Any]]) -> None:
        self.rows: list[SoRow] = []
        self.by_designation: dict[str, list[int]] = {}
        self.by_kind: dict[str, list[int]] = {}
        self.tokens_by_run: dict[str, set[str]] = {}
        self.token_rows: dict[str, list[int]] = {}
        for values in rows:
            item = dict(zip(columns, values))
            name = str(item.get("НаименованиеИТехХар") or "").strip()
            mark = str(item.get("ТипМаркаОбозначение") or "").strip()
            code = str(item.get("КодПродукции") or "").strip()
            if not name and not mark:
                continue
            tokens = frozenset(
                normalize(token)
                for text in (name, mark, code)
                for token in _TOKEN.findall(text)
                if is_designation(token))
            row = SoRow(
                document=str(item.get("ИмяФайла") or ""),
                section=str(item.get("Раздел") or ""),
                number=str(item.get("NПП") or ""),
                name=name, mark=mark,
                unit=str(item.get("ЕдИзм") or ""),
                qty=item.get("КолВо"),
                equipment=equipment_section(str(item.get("Раздел") or "")),
                kind=kind_of(name),
                tokens=tokens,
                words=words_of(name),
            )
            number = len(self.rows)
            self.rows.append(row)
            for token in tokens:
                self.by_designation.setdefault(token, []).append(number)
            if row.equipment:
                self.by_kind.setdefault(row.kind, []).append(number)
                for token in tokens:
                    if len(token) < PART_MIN:
                        continue
                    self.token_rows.setdefault(token, []).append(number)
                    for run in _LETTER_RUN.findall(token):
                        self.tokens_by_run.setdefault(run, set()).add(token)

    def partial(self, key: str) -> list[str]:
        """Обозначения СО, входящие в обозначение журнала (или наоборот).

        Кандидаты берутся только из общих буквенных серий: перебирать все 3 000
        обозначений на каждый конец трассы не нужно.
        """
        found: set[str] = set()
        for run in _LETTER_RUN.findall(key):
            for token in self.tokens_by_run.get(run, ()):
                if _wrapped(token, key) or _wrapped(key, token):
                    found.add(token)
        return sorted(found)

    def by_words(self, kind: str, words: frozenset[str]) -> list[int]:
        """Строки оборудования того же типа, где совпало не меньше двух слов."""
        if not kind or len(words) < 2:
            return []
        return [number for number in self.by_kind.get(kind, ())
                if len(words & self.rows[number].words) >= 2]


def match(candidate: Candidate, so: SoIndex,
          rooms: route_rooms.RoomIndex | None = None) -> Match:
    """Пара обозначения журнала в СО: первый сработавший режим побеждает.

    «Шкаф проекта» — только когда код помещения из обозначения есть в справочнике:
    по одной структуре `BTH1.1.4` или `X1.01.11` тоже похожи на шкаф, а это
    обозначения устройств.
    """
    rows = tuple(dict.fromkeys(so.by_designation.get(candidate.key, ())))
    if rows:
        return Match(EXACT, rows)
    if candidate.cabinet and rooms is not None and rooms.candidates(candidate.cabinet):
        return Match(PROJECT)
    if len(candidate.key) < PART_MIN:
        # «RJ45» и подобные стандарты входят в десятки марок — не пара.
        return Match(ONLY_KZH)
    rivals = tuple(dict.fromkeys(
        number for token in so.partial(candidate.key)
        for number in so.token_rows.get(token, ())))
    if len(rivals) == 1:
        return Match(PART, rivals)
    if rivals:
        return Match(AMBIGUOUS, rivals=rivals)
    rivals = tuple(so.by_words(candidate.kind, words_of(candidate.segment)))
    if len(rivals) == 1:
        return Match(WORDS, rivals)
    if rivals:
        return Match(AMBIGUOUS, rivals=rivals)
    return Match(ONLY_KZH)


@dataclass
class KitStat:
    """Счётчики одного комплекта."""

    documents: int = 0
    rows: int = 0
    endpoints: int = 0
    candidates: int = 0
    paired_rows: int = 0
    pairs: int = 0
    modes: collections.Counter = field(default_factory=collections.Counter)
    paired_so: set = field(default_factory=set)


class Scan:
    """Накопитель замера по всем документам и по комплектам."""

    def __init__(self) -> None:
        self.kits: dict[str, KitStat] = {}
        self.pair_rows: list[list] = []
        self.only_kzh: dict[tuple[str, str], dict] = {}
        self.project: dict[tuple[str, str], dict] = {}
        self.ambiguous: dict[tuple[str, str], dict] = {}
        self.no_designation: collections.Counter = collections.Counter()

    @property
    def rows(self) -> int:
        return sum(kit.rows for kit in self.kits.values())

    @property
    def endpoints(self) -> int:
        return sum(kit.endpoints for kit in self.kits.values())

    @property
    def candidates(self) -> int:
        return sum(kit.candidates for kit in self.kits.values())

    @property
    def paired_rows(self) -> int:
        return sum(kit.paired_rows for kit in self.kits.values())

    @property
    def modes(self) -> collections.Counter:
        total: collections.Counter = collections.Counter()
        for kit in self.kits.values():
            total.update(kit.modes)
        return total

    def merge(self, stats: dict, kit: str) -> None:
        """Добавляет замер одного документа журнала."""
        target = self.kits.setdefault(kit, KitStat())
        target.documents += 1
        target.rows += stats["rows"]
        target.endpoints += stats["endpoints"]
        target.candidates += stats["candidates"]
        target.paired_rows += stats["paired_rows"]
        target.pairs += len(stats["pairs"])
        target.modes.update(stats["modes"])
        target.paired_so |= stats["paired_so"]
        self.pair_rows.extend([kit] + row for row in stats["pairs"])
        for key, item in stats["only_kzh"].items():
            entry = self.only_kzh.setdefault((kit, key), {"n": 0, "kinds": set(), "texts": []})
            entry["n"] += item["n"]
            entry["kinds"] |= item["kinds"]
            for text in item["texts"]:
                if len(entry["texts"]) < EXAMPLES and text not in entry["texts"]:
                    entry["texts"].append(text)
        for key, item in stats["project"].items():
            entry = self.project.setdefault((kit, key), {"n": 0, "code": item["code"]})
            entry["n"] += item["n"]
        for key, item in stats["ambiguous"].items():
            entry = self.ambiguous.setdefault((kit, key), {"n": 0, "kinds": set(),
                                                           "rivals": collections.Counter()})
            entry["n"] += item["n"]
            entry["kinds"] |= item["kinds"]
            entry["rivals"].update(item["rivals"])
        self.no_designation.update(stats["no_designation"])


def _kinds(kinds: Iterable[str]) -> str:
    """Подпись типов через запятую в устойчивом порядке."""
    return ", ".join(sorted(kind for kind in kinds if kind))


def _room_state(code: str, rooms: route_rooms.RoomIndex | None) -> str:
    """Есть ли код помещения из обозначения в справочнике."""
    if rooms is None or not code:
        return ""
    found = rooms.candidates(code)
    if not found:
        return "нет"
    distinct = {(room.building, room.floor, room.code) for room in found}
    return "да" if len(distinct) == 1 else "неоднозначно"


def _kit_rows(scan: Scan) -> list[list]:
    """Лист «Итоги»: счётчики по комплектам и итоговая строка «ВСЕГО»."""
    modes = scan.modes
    result = []
    for kit in sorted(scan.kits):
        stat = scan.kits[kit]
        result.append([
            kit, stat.documents, stat.rows, stat.endpoints, stat.candidates,
            stat.modes[EXACT], stat.modes[PART], stat.modes[WORDS],
            stat.modes[PROJECT], stat.modes[AMBIGUOUS], stat.modes[ONLY_KZH],
            stat.modes[NO_DESIGNATION], stat.paired_rows, stat.pairs,
            _percent(stat.paired_rows, stat.rows),
        ])
    result.append([
        "ВСЕГО", sum(kit.documents for kit in scan.kits.values()), scan.rows,
        scan.endpoints, scan.candidates, modes[EXACT], modes[PART], modes[WORDS],
        modes[PROJECT], modes[AMBIGUOUS], modes[ONLY_KZH], modes[NO_DESIGNATION],
        scan.paired_rows, len(scan.pair_rows), _percent(scan.paired_rows, scan.rows),
    ])
    return result


def _sheets(scan: Scan, so_indexes: dict[str, SoIndex],
            rooms: route_rooms.RoomIndex | None) -> list[dict]:
    """Листы книги замера: итоги, пары, остатки и материал для словаря."""
    only_kzh = sorted(scan.only_kzh.items(), key=lambda item: (-item[1]["n"], item[0]))
    project = sorted(scan.project.items(), key=lambda item: (-item[1]["n"], item[0]))
    ambiguous = sorted(scan.ambiguous.items(), key=lambda item: (-item[1]["n"], item[0]))
    only_so = []
    for kit in sorted(so_indexes):
        index = so_indexes[kit]
        paired = scan.kits.get(kit, KitStat()).paired_so
        for number, row in enumerate(index.rows):
            if row.equipment and number not in paired:
                only_so.append([kit] + _so_values(row))
    return [
        {"title": "Итоги",
         "header": ["Комплект", "Документов", "Строк", "Концов", "Обозначений",
                    EXACT, PART, WORDS, PROJECT, AMBIGUOUS, ONLY_KZH,
                    NO_DESIGNATION, "Строк с парой", "Пар", "Строк с парой, %"],
         "rows": _kit_rows(scan), "freeze": "B2",
         "widths": {1: 34, 2: 10, 3: 8, 4: 8, 5: 14}},
        {"title": "Пары",
         "header": ["Комплект", "Документ", "Таблица", "Строка", "Сторона",
                    "Обозначение кабеля", "Марка кабеля", "Жильность",
                    "Оборудование", "Тип", "Фрагмент трассы", "Режим",
                    "СО_Документ", "СО_Раздел", "СО_NПП", "СО_Наименование",
                    "СО_Марка", "СО_ЕдИзм", "СО_КолВо"],
         "rows": scan.pair_rows, "freeze": "A2",
         "widths": {1: 30, 2: 40, 3: 8, 4: 8, 5: 10, 6: 18, 7: 30, 8: 14,
                    9: 24, 10: 14, 11: 110, 12: 12, 13: 40, 14: 30, 15: 8,
                    16: 90, 17: 40, 18: 8, 19: 10}},
        {"title": "Только_в_КЖ",
         "header": ["Комплект", "Обозначение", "Типы", "Встреч", "Пример текста"],
         "rows": [[kit, designation, _kinds(item["kinds"]), item["n"],
                   " | ".join(item["texts"])]
                  for (kit, designation), item in only_kzh],
         "freeze": "A2", "widths": {1: 30, 2: 28, 3: 16, 4: 8, 5: 120}},
        {"title": "Только_в_СО",
         "header": ["Комплект", "СО_Документ", "СО_Раздел", "СО_NПП",
                    "СО_Наименование", "СО_Марка", "СО_ЕдИзм", "СО_КолВо"],
         "rows": only_so, "freeze": "A2",
         "widths": {1: 30, 2: 40, 3: 34, 4: 8, 5: 100, 6: 34, 7: 8, 8: 10}},
        {"title": "Шкафы_по_проекту",
         "header": ["Комплект", "Обозначение", "Код помещения", "Встреч",
                    "В справочнике"],
         "rows": [[kit, designation, item["code"], item["n"],
                   _room_state(item["code"], rooms)]
                  for (kit, designation), item in project],
         "freeze": "A2", "widths": {1: 30, 2: 24, 3: 14, 4: 8, 5: 16}},
        {"title": "Спорные",
         "header": ["Комплект", "Обозначение", "Типы", "Встреч", "Кандидаты"],
         "rows": [[kit, designation, _kinds(item["kinds"]), item["n"],
                   " || ".join("%s (%d)" % (label, count)
                               for label, count in item["rivals"].most_common(5))]
                  for (kit, designation), item in ambiguous],
         "freeze": "A2", "widths": {1: 30, 2: 24, 3: 14, 4: 8, 5: 120}},
        {"title": "Без_обозначения",
         "header": ["Текст трассы", "Встреч"],
         "rows": [[text, count]
                  for text, count in scan.no_designation.most_common(NO_DESIGNATION_LIMIT)],
         "freeze": "A2", "widths": {1: 120, 2: 10}},
    ]


def _connect_ro(path: str) -> sqlite3.Connection:
    """Соединение только для чтения: скрипт ничего не меняет."""
    connection = sqlite3.connect("file:%s?mode=ro" % Path(path).as_posix(), uri=True)
    connection.row_factory = sqlite3.Row
    return connection


def _documents(connection: sqlite3.Connection, doc_type: str) -> list[sqlite3.Row]:
    """Документы типа, по которым уже сохранены данные (`PROCESSED`).

    Берутся все редакции: в базе и `Изм0`, и `Изм1` (обе `is_current = 1`), а
    правило «актуальная редакция» — отдельное решение (`core.route_rooms`), в
    замер оно не переносится.
    """
    return list(connection.execute(
        "SELECT id, kit_id, doc_code, filename, path FROM files"
        " WHERE doc_type = ? AND status = ? ORDER BY id",
        (doc_type, FileStatus.PROCESSED.value)))


def _kits(connection: sqlite3.Connection) -> dict[int, str]:
    """Комплект файла подписью `<шифр>|Изм<N>`; без комплекта — «без комплекта»."""
    return {
        int(row["id"]): "%s|Изм%s" % (row["code"] or "без шифра", row["revision"] or 0)
        for row in connection.execute("SELECT id, code, revision FROM kits")}


def _so_index(connection: sqlite3.Connection, file_ids: Sequence[int]) -> SoIndex:
    """Строки СО комплекта: модель `ФайлBinary` (`core.pq_model`, вид `so`)."""
    columns, rows = pq_build("so", connection, [int(i) for i in file_ids])
    return SoIndex(columns, rows)


def _kzh_rows(connection: sqlite3.Connection, file_id: int):
    """Непустые строки журнала с каноническими значениями (как их видит книга КЖ)."""
    for table in documents_store.load_tables(connection, file_id):
        for row in documents_store.load_rows(connection, table["id"]):
            canonical = row.get("canonical") or {}
            values = [canonical.get(column) for column, _ in ENDPOINTS]
            if row.get("is_empty") or not any(str(value or "").strip() for value in values):
                continue
            yield table, row, canonical


def _so_values(row: SoRow) -> list[Any]:
    """Правые колонки листа «Пары»: строка спецификации."""
    return [row.document, row.section, row.number, row.name, row.mark, row.unit, row.qty]


def _rival_label(number: int, so: SoIndex) -> str:
    """Подпись кандидата «спорных»: документ, пункт, наименование и марка."""
    row = so.rows[number]
    return "%s | %s | %s | %s" % (row.document, row.number, row.name[:80], row.mark[:40])


def _add_example(target: dict, text: str) -> None:
    """Добавляет пример текста, если его ещё нет (не больше `EXAMPLES`)."""
    if len(target["texts"]) < EXAMPLES and text not in target["texts"]:
        target["texts"].append(text)


def _add_only(items: dict, item: Candidate, text: str) -> None:
    """Строка листа «Только_в_КЖ»: обозначения без пары в спецификации."""
    target = items.setdefault(item.designation, {"n": 0, "kinds": set(), "texts": []})
    target["n"] += 1
    if item.kind:
        target["kinds"].add(item.kind)
    _add_example(target, text)


def _add_project(items: dict, item: Candidate) -> None:
    """Строка листа «Шкафы_по_проекту»: шкаф/стойка проекта и код помещения."""
    target = items.setdefault(item.designation, {"n": 0, "code": item.cabinet or ""})
    target["n"] += 1


def _add_ambiguous(items: dict, item: Candidate, result: Match, so: SoIndex) -> None:
    """Строка листа «Спорные»: несколько кандидатов, пара не выбирается."""
    target = items.setdefault(item.designation, {"n": 0, "kinds": set(), "rivals": collections.Counter()})
    target["n"] += 1
    if item.kind:
        target["kinds"].add(item.kind)
    for number in result.rivals[:5]:
        target["rivals"][_rival_label(number, so)] += 1


def _measure_document(connection: sqlite3.Connection, file_id: int, document: str,
                      so: SoIndex, rooms: route_rooms.RoomIndex | None = None) -> dict:
    """Замер одного журнала: концы трасс, обозначения, пары и остатки."""
    stats: dict[str, Any] = {
        "rows": 0, "endpoints": 0, "candidates": 0, "paired_rows": 0,
        "modes": collections.Counter(), "pairs": [], "only_kzh": {},
        "project": {}, "ambiguous": {}, "no_designation": collections.Counter(),
        "paired_so": set(),
    }
    for table, row, canonical in _kzh_rows(connection, file_id):
        stats["rows"] += 1
        code = str(canonical.get(CODE_COLUMN) or "")
        cable_mark = str(canonical.get(MARK_COLUMN) or "")
        section = str(canonical.get(SECTION_COLUMN) or "")
        paired_row = False
        for column, side in ENDPOINTS:
            text = str(canonical.get(column) or "").strip()
            if not text:
                continue
            stats["endpoints"] += 1
            found = candidates(text)
            if not found:
                stats["no_designation"][text] += 1
                stats["modes"][NO_DESIGNATION] += 1
                continue
            for item in found:
                stats["candidates"] += 1
                result = match(item, so, rooms)
                stats["modes"][result.mode] += 1
                if result.mode in MODES:
                    paired_row = True
                    for number in result.rows:
                        stats["paired_so"].add(number)
                        stats["pairs"].append([
                            document, table["table_no"], row["row_index"], side,
                            code, cable_mark, section,
                            item.designation, item.kind, item.segment, result.mode,
                        ] + _so_values(so.rows[number]))
                elif result.mode == AMBIGUOUS:
                    _add_ambiguous(stats["ambiguous"], item, result, so)
                elif result.mode == PROJECT:
                    _add_project(stats["project"], item)
                else:
                    _add_only(stats["only_kzh"], item, text)
        if paired_row:
            stats["paired_rows"] += 1
    return stats


def _summary(scan: Scan, so_indexes: dict[str, SoIndex]) -> list[str]:
    """Итоговые строки в консоль."""
    modes = scan.modes
    lines = [
        "Строк КЖ: %d, концов трасс: %d, обозначений: %d" % (
            scan.rows, scan.endpoints, scan.candidates),
    ]
    for mode in (EXACT, PART, WORDS, PROJECT, AMBIGUOUS, ONLY_KZH):
        lines.append("%s: %d (%.1f%% от обозначений)" % (
            mode, modes[mode], _percent(modes[mode], scan.candidates)))
    lines.append("концов без обозначения: %d" % modes[NO_DESIGNATION])
    lines.append("строк журнала с парой: %d из %d (%.1f%%)" % (
        scan.paired_rows, scan.rows, _percent(scan.paired_rows, scan.rows)))
    equipment = sum(1 for index in so_indexes.values()
                    for row in index.rows if row.equipment)
    paired = 0
    for kit, index in so_indexes.items():
        used = scan.kits.get(kit, KitStat()).paired_so
        paired += sum(1 for number, row in enumerate(index.rows)
                      if row.equipment and number in used)
    lines.append("строк СО в разделах оборудования: %d, из них с парой: %d" % (
        equipment, paired))
    for title, items in (("Только в КЖ", scan.only_kzh),
                         ("Шкафы по проекту", scan.project),
                         ("Спорные", scan.ambiguous)):
        # Одно обозначение может встретиться в разных комплектах — в консоли
        # показываем сумму по комплектам, в книге строки раздельные.
        totals: collections.Counter = collections.Counter()
        for (_kit, designation), value in items.items():
            totals[designation] += value["n"]
        top = totals.most_common(5)
        tail = ", ".join("%s — %d" % (designation, count) for designation, count in top)
        lines.append("%s: %d%s" % (title, len(totals),
                                   ("; топ: " + tail) if tail else ""))
    return lines


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--db", default=str(ROOT / "data" / "app.db"),
                        help="файл БД документов")
    parser.add_argument("--ref", default="", help="справочник (по умолчанию рядом с БД)")
    parser.add_argument("--out", default="data/exports/probes", help="папка результата")
    parser.add_argument("--limit", type=int, default=0,
                        help="только первые N журналов (0 — все)")
    args = parser.parse_args(argv)
    out_dir = Path(args.out)

    if not Path(args.db).is_file():
        print("нет файла — БД документов: %s" % args.db)
        return 1

    app = _connect_ro(args.db)
    try:
        kzh_documents = _documents(app, CABLE_LOG)
        so_documents = _documents(app, SPEC)
        if args.limit:
            kzh_documents = kzh_documents[: args.limit]
        if not kzh_documents:
            print("в БД нет документов %s со статусом %s" % (
                CABLE_LOG, FileStatus.PROCESSED.value))
            return 0
        kits = _kits(app)
        so_by_kit: dict[str, list[int]] = {}
        for document in so_documents:
            label = kits.get(int(document["kit_id"] or 0), "без комплекта")
            so_by_kit.setdefault(label, []).append(int(document["id"]))
        # Строки СО строятся по комплектам: пара ищется в спецификации того же
        # комплекта, иначе одинаковые марки соседних комплектов слились бы.
        so_indexes = {label: _so_index(app, ids) for label, ids in sorted(so_by_kit.items())}
        print_plan("Документы", [(args.db, len(kzh_documents) + len(so_documents))], out_dir)
        print("СО: документов %d, строк %d, комплектов с СО %d" % (
            len(so_documents), sum(len(index.rows) for index in so_indexes.values()),
            len(so_indexes)))

        rooms = None
        ref_path = args.ref or database.reference_db_path(args.db)
        if Path(ref_path).is_file():
            ref = _connect_ro(ref_path)
            try:
                rooms = route_rooms.RoomIndex.from_connection(ref)
            finally:
                ref.close()
        else:
            print("справочник не найден — колонка «В справочнике» будет пустой:", ref_path)

        scan = Scan()
        empty = SoIndex((), ())
        progress = Progress(len(kzh_documents))
        problems: list[tuple[str, str, str, str]] = []
        for number, document in enumerate(kzh_documents, 1):
            name = document["filename"] or document["path"]
            label = kits.get(int(document["kit_id"] or 0), "без комплекта")
            progress.step(CABLE_LOG, number, len(kzh_documents), name)
            try:
                scan.merge(_measure_document(
                    app, int(document["id"]), str(document["path"] or name),
                    so_indexes.get(label, empty), rooms), label)
            except Exception as error:  # noqa: BLE001 — документ пользователя
                problems.append((CABLE_LOG, MARK_ERROR, str(document["path"] or name),
                                 reason_of(error)))
        written = write_workbook(out_dir / "КЖ_Оборудование.xlsx",
                                 _sheets(scan, so_indexes, rooms))
        if written.startswith("НЕ ЗАПИСАН"):
            print(written)
            return 1
        print("Книга замера:", written)
    finally:
        app.close()
    print_summary(_summary(scan, so_indexes), problems,
                  len(kzh_documents) - len(problems), len(kzh_documents), out_dir)
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())

