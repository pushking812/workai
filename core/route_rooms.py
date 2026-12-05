"""Помещения в тексте трассы КЖ: код рядом с «пом.» → запись справочника.

Трасса в журнале — свободный текст: «X1.01.11 пом. 8г (Натяжная)», «пом. -1.16.1»,
«пом. 4 в лотке – … – пом. 8в». Помещение ищется по коду после «пом.», здание —
по коду среди всех зданий справочника (решение владельца 03.12): один кандидат —
«найдено», несколько — «неоднозначно» (выбор не делаем, такие строки разбираются
отдельно), ни одного — «не найдено»; если «пом.» в тексте нет — «кода нет».

Модуль только читает справочник (`reference_store.read_rooms`) и ничего не
пишет: ни в БД, ни в книги. `Mention` и `Endpoint` — заготовка для будущей
таблицы `КЖ_Трассы_Атрибуты` (`docs/backlog.md`) и колонок
Здание/Этаж/Помещение: исходный текст, код и `uid` уже есть, способ
(`алгоритм`/`ИИ`/`вручную`) добавит тот, кто будет писать таблицу.

Разбор текста (05.12):

1. знак номера в коде снимается, в том числе через пробел: «помещение № 454а»;
2. слово после «пом.» кодом не считается — упоминания нет, текст остаётся
   «кода нет» («пом. коридор», «по помещению» — регулярка цепляет «ещению»);
3. составной код режется по `- – — /`, берутся только части с точкой, которые
   есть в справочнике: «1.16.4-1.2.1» — два помещения, «1/1-1.16.8» — код
   `1.16.8`; «СТП-24» помещением «24» не становится;
4. код, отличающийся от кода справочника только буквенным остатком, —
   «неоднозначно» с кандидатами: «1.4.2» при `1.4.2а`/`1.4.2б`, «3.13.10в» при
   `3.13.10`; остаток из цифр не берётся, иначе «5.16.4» «нашёл» бы `5.16.40`;
5. известный алиас из `ALIASES` (решения владельца 05.12) — код ищется по коду
   справочника: опечатки (`0.16.4` → `0.16.7`), разрывы записи (`3.13.` →
   `3.13.4`, `0 16 22` → `0.16.22`), `ЛК2/3` → `2/3`. Точное совпадение всегда
   в приоритете: алиас проверяется только после него.

Этап строительства (`core.etap`): документ ищет помещение своего этапа. Метка
этапа есть только у помещений, где планировка зависит от этапа (Э3/Э4/Э5
Здания ЕДЦМ, решение владельца 05.12); помещения без метки общие. Помещение
чужого этапа кандидатом не считается — «не найдено», а не «найдено не то».

Чего модуль намеренно не делает: не снимает у кодов справочника суффикс повтора
`(#2)`, не отбрасывает ведущие нули и не угадывает здание по словам («ЕДЦМ»).
Такие случаи попадают в «не найдено»/«неоднозначно» и видны в замере
`scripts/route_rooms_check.py` — решение по ним за владельцем.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any, Iterable

from core import reference_store

# Статусы упоминания и сводный статус текста трассы.
FOUND = "найдено"
AMBIGUOUS = "неоднозначно"
MISSING = "не найдено"
NO_CODE = "кода нет"
STATUSES = (FOUND, AMBIGUOUS, MISSING, NO_CODE)

# «пом.», «пом», «помещ.», «помещение» + код до пробела, запятой, точки с запятой
# или скобки. Код может начинаться с минуса («пом. -1.16.1») и со знака номера
# («помещение № 454а», «Пом.№ 458в»). Граница слова не даёт поймать «помощь»
# и подобное.
_PREFIX = re.compile(
    r"\bпом(?:ещ(?:ение|ения|ении)?)?\s*\.?\s*(?P<code>№?\s*[^\s,;()]+)",
    re.IGNORECASE)
# Знак номера в коде: «№458в» и «№ 458в» — в справочнике номера без него.
_NUMBER_SIGN = re.compile(r"^№\s*")
# Разделители составного кода: «1.16.4-1.2.1», «1/1-1.16.8», «1.2.1/1.2.2».
_COMPOSITE = re.compile(r"[-–—/]")
# Префикс «пом.» бывает в самих кодах справочника (так записаны помещения ФСТ).
_CODE_PREFIX = re.compile(
    r"^пом(?:ещ(?:ение|ения|ении)?)?\.?\s*", re.IGNORECASE)
# Хвостовая пунктуация кода в тексте: «пом. 4.» или «пом. 4,».
_CODE_TAIL = ".,;:"

# Алиасы кодов: как записано в трассе -> код справочника (решения владельца 05.12,
# разбор остатка «не найдено»). Ключи сравниваются по `key()` — регистр и пробелы
# не важны; значения — коды, которые есть в справочнике. Таблица живёт в коде, а
# не в JSON: это разовые решения по документам, версионируются вместе с
# алгоритмом (`КЖ-ПОМ` в `core/versions.py`).
ALIASES: dict[str, str] = {
    # Опечатки в журнале, верный код — из ряда справочника.
    "0.16.27": "0.16.1",    # ЭП: ряда 0.16.27 нет, 0.16.1 — Электрощитовая
    "315б": "351б",         # ДС1: в участке той же строки «Помещение № 351б»
    "3.12.2": "3.13.2",     # Э3: Кабинет начальника ДС
    "3.12.4": "3.13.4",     # Э3: Кабинет главного инженера ДС
    "0.15.25": "0.16.25",   # ЭП: серии 0.15 нет, ближайший 0.16.25 (Кроссовая)
    "0.16.4": "0.16.7",     # ЭП: водомерный узел и насосная пожаротушения
    "2.10.23": "2.10.3",    # Э2: рядом в строке 2.10.2
    "2.16.19": "2.16.9",    # Э2: соседи по строке 2.16.15 и 2.16.9
    "5.16.4": "5.16.5",     # Э5: холодильные машины (ХМ1–ХМ3)
    "5.16.52": "5.16.25",   # Э5: «Гр.9 (аварийное освещение)»
    # Разрывы и сокращения в записи кода.
    "3.13": "3.13.4",       # «пом. 3.13. 4»: регулярка берёт «3.13.»
    "0": "0.16.22",         # «пом. 0 16 22»: код через пробелы вместо точек
    "лк2/3": "2/3",         # «помещение ЛК2/3»: лестничная клетка Э2
}


@dataclass(frozen=True)
class Room:
    """Помещение справочника: коды здания и этажа, код помещения и его `uid`."""

    building: str
    floor: str
    code: str
    name: str = ""
    uid: str = ""
    stage: str = ""

    @property
    def label(self) -> str:
        """Подпись кандидата для отчёта: «ЗДЦ / Э1 / 1.4.5»."""
        return " / ".join(part for part in (self.building, self.floor, self.code) if part)


@dataclass(frozen=True)
class Mention:
    """Одно упоминание помещения в тексте: как написано, код и что нашлось."""

    text: str
    code: str
    status: str
    candidates: tuple[Room, ...] = ()

    @property
    def room(self) -> Room | None:
        """Помещение, когда кандидат единственный; иначе `None`."""
        return self.candidates[0] if self.status == FOUND and self.candidates else None


@dataclass(frozen=True)
class Endpoint:
    """Текст трассы (начало, конец или участок) и его сводный статус."""

    text: str
    mentions: tuple[Mention, ...] = ()
    status: str = NO_CODE

    @property
    def rooms(self) -> tuple[Room, ...]:
        """Найденные помещения без повторов, в порядке упоминаний."""
        found: list[Room] = []
        seen: set[tuple[str, str, str]] = set()
        for mention in self.mentions:
            room = mention.room
            if room is None:
                continue
            key = (room.building, room.floor, room.code)
            if key not in seen:
                seen.add(key)
                found.append(room)
        return tuple(found)


def key(code: Any) -> str:
    """Ключ сравнения кодов: регистр и пробелы не важны, «пом.» у кода снимается.

    То же правило, что у кодов справочника в БД (без учёта регистра и пробелов),
    плюс префикс «пом.» из кодов ФСТ.
    """
    text = _CODE_PREFIX.sub("", " ".join(str(code or "").split()))
    return "".join(text.split()).casefold()


def alias(code: Any) -> str:
    """Код справочника по коду из текста: известный алиас или код как есть.

    Только `ALIASES` (решения владельца, разбор остатка 05.12): незнакомый код
    возвращается без изменений, догадок нет.
    """
    text = "" if code is None else str(code)
    return ALIASES.get(key(text), text)


def _clean_code(value: str) -> str:
    """Код из текста без знака номера и хвостовой пунктуации.

    Пусто — это не код: после «пом.» бывают обычные слова («пом. коридор»,
    «по помещению» — кодом цепляется «ещению»), у них нет цифр.
    """
    code = _NUMBER_SIGN.sub("", value.strip())
    code = code.strip().strip(_CODE_TAIL).strip()
    return code if any(char.isdigit() for char in code) else ""


def _status(candidates: tuple[Room, ...]) -> str:
    """Статус по кандидатам: пусто — «не найдено», один — «найдено»."""
    if not candidates:
        return MISSING
    distinct = {(room.building, room.floor, room.code) for room in candidates}
    return FOUND if len(distinct) == 1 else AMBIGUOUS


def status_of(mentions: Iterable[Mention]) -> str:
    """Сводный статус текста: «найдено», если найдено хоть одно упоминание.

    Дальше по старшинству «неоднозначно» и «не найдено»; пустой список
    упоминаний — «кода нет».
    """
    statuses = [mention.status for mention in mentions]
    if not statuses:
        return NO_CODE
    if FOUND in statuses:
        return FOUND
    if AMBIGUOUS in statuses:
        return AMBIGUOUS
    return MISSING


class RoomIndex:
    """Справочник, разложенный по ключам кодов помещений (только чтение).

    `stage` — этап строительства документа (`core.etap`): помещения с другой
    меткой в поиск не попадают, помещения без метки — общие и подходят любому
    этапу. Без этапа (`stage=""`) ищутся все помещения, как раньше.
    """

    def __init__(self, rooms: Iterable[Room] = (), stage: str = "") -> None:
        self.rooms: tuple[Room, ...] = tuple(rooms)
        self.stage = str(stage or "")
        self._by_key: dict[str, list[Room]] = {}
        for room in self.rooms:
            self._by_key.setdefault(key(room.code), []).append(room)

    @classmethod
    def from_connection(cls, connection: Any, stage: str = "") -> "RoomIndex":
        """Индекс по справочнику `data/reference.db`; seed и запись не запускаются."""
        return cls(
            (Room(item["building"], item["floor"], item["code"],
                  item.get("name") or "", item.get("uid") or "",
                  item.get("stage") or "")
             for item in reference_store.read_rooms(connection)),
            stage=stage,
        )

    def allowed(self, room: Room) -> bool:
        """Помещение подходит документу: своя метка этапа или помещение общее."""
        return not self.stage or not room.stage or room.stage == self.stage

    def candidates(self, code: Any) -> tuple[Room, ...]:
        """Все помещения справочника с таким кодом (по всем зданиям своего этапа)."""
        return tuple(room for room in self._by_key.get(key(code), ())
                     if self.allowed(room))

    def parts(self, code: Any) -> tuple[str, ...]:
        """Части составного кода, которые есть в справочнике.

        «1.16.4-1.2.1» — диапазон помещений, «1/1-1.16.8» — пометка листа и код.
        Берутся только части с точкой, совпавшие со справочником, поэтому
        «СТП-24» не превращается в помещение «24». Код с минусом этажа
        («-1.16.4») не режется: минус там часть самого кода. Части проверяются
        с учётом алиасов — «5.16.4-1.2.1» даёт `5.16.5` и `1.2.1`.
        """
        text = _clean_code(str(code or ""))
        if not text or text.startswith("-"):
            return ()
        found: list[str] = []
        for part in _COMPOSITE.split(text):
            part = alias(_clean_code(part))
            if part and "." in part and part not in found and self.candidates(part):
                found.append(part)
        return tuple(found)

    def _suffix_candidates(self, code: Any) -> tuple[Room, ...]:
        """Помещения, отличающиеся от кода только буквенным остатком.

        «пом. 1.4.2», когда в справочнике `1.4.2а` и `1.4.2б`, и обратный случай
        «3.13.10в» при `3.13.10`. Остаток из цифр не берётся: иначе «5.16.4»
        «нашёл» бы `5.16.40`.
        """
        folded = key(code)
        if not folded or "." not in folded:
            return ()
        rooms: list[Room] = []
        for candidate, items in self._by_key.items():
            if candidate == folded:
                continue
            if candidate.startswith(folded):
                tail = candidate[len(folded):]
            elif folded.startswith(candidate):
                tail = folded[len(candidate):]
            else:
                continue
            if tail and not any(char.isdigit() for char in tail):
                rooms.extend(room for room in items if self.allowed(room))
        return tuple(rooms)

    def resolve(self, text: Any) -> tuple[Mention, ...]:
        """Все упоминания «пом. <код>» в тексте с их статусами.

        Порядок: точный код → известный алиас (`ALIASES`) → части составного
        кода → соседи по буквенному остатку («неоднозначно») → «не найдено».
        Код упоминания — как в тексте; помещение в кандидатах — из справочника,
        поэтому у алиаса видно и написание журнала, и верный код.
        """
        raw = "" if text is None else str(text)
        mentions: list[Mention] = []
        for match in _PREFIX.finditer(raw):
            code = _clean_code(match.group("code"))
            if not code:
                continue
            span = raw[match.start():match.end()].strip()
            candidates = self.candidates(code)
            if candidates:
                mentions.append(Mention(span, code, _status(candidates), candidates))
                continue
            lookup = alias(code)
            candidates = self.candidates(lookup)
            if candidates:
                mentions.append(Mention(span, code, _status(candidates), candidates))
                continue
            parts = self.parts(lookup)
            if parts:
                for part in parts:
                    hit = self.candidates(part)
                    mentions.append(Mention(span, part, _status(hit), hit))
                continue
            near = self._suffix_candidates(lookup)
            if near:
                mentions.append(Mention(span, code, AMBIGUOUS, near))
                continue
            mentions.append(Mention(span, code, MISSING, ()))
        return tuple(mentions)

    def endpoint(self, text: Any) -> Endpoint:
        """Текст трассы целиком: упоминания и сводный статус."""
        raw = "" if text is None else str(text)
        mentions = self.resolve(raw)
        return Endpoint(raw, mentions, status_of(mentions))
