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
# или скобки. Код может начинаться с минуса («пом. -1.16.1»). Граница слова не
# даёт поймать «помощь» и подобное.
_PREFIX = re.compile(
    r"\bпом(?:ещ(?:ение|ения|ении)?)?\s*\.?\s*(?P<code>[^\s,;()]+)", re.IGNORECASE)
# Префикс «пом.» бывает в самих кодах справочника (так записаны помещения ФСТ).
_CODE_PREFIX = re.compile(
    r"^пом(?:ещ(?:ение|ения|ении)?)?\.?\s*", re.IGNORECASE)
# Хвостовая пунктуация кода в тексте: «пом. 4.» или «пом. 4,».
_CODE_TAIL = ".,;:"


@dataclass(frozen=True)
class Room:
    """Помещение справочника: коды здания и этажа, код помещения и его `uid`."""

    building: str
    floor: str
    code: str
    name: str = ""
    uid: str = ""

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


def _clean_code(value: str) -> str:
    """Код из текста без хвостовой пунктуации; пусто — код не распознан."""
    code = value.strip().strip(_CODE_TAIL).strip()
    return code if any(char.isalnum() for char in code) else ""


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
    """Справочник, разложенный по ключам кодов помещений (только чтение)."""

    def __init__(self, rooms: Iterable[Room] = ()) -> None:
        self.rooms: tuple[Room, ...] = tuple(rooms)
        self._by_key: dict[str, list[Room]] = {}
        for room in self.rooms:
            self._by_key.setdefault(key(room.code), []).append(room)

    @classmethod
    def from_connection(cls, connection: Any) -> "RoomIndex":
        """Индекс по справочнику `data/reference.db`; seed и запись не запускаются."""
        return cls(
            Room(item["building"], item["floor"], item["code"],
                 item.get("name") or "", item.get("uid") or "")
            for item in reference_store.read_rooms(connection)
        )

    def candidates(self, code: Any) -> tuple[Room, ...]:
        """Все помещения справочника с таким кодом (по всем зданиям)."""
        return tuple(self._by_key.get(key(code), ()))

    def resolve(self, text: Any) -> tuple[Mention, ...]:
        """Все упоминания «пом. <код>» в тексте с их статусами."""
        raw = "" if text is None else str(text)
        mentions: list[Mention] = []
        for match in _PREFIX.finditer(raw):
            code = _clean_code(match.group("code"))
            if not code:
                continue
            candidates = self.candidates(code)
            mentions.append(Mention(raw[match.start():match.end()].strip(), code,
                                    _status(candidates), candidates))
        return tuple(mentions)

    def endpoint(self, text: Any) -> Endpoint:
        """Текст трассы целиком: упоминания и сводный статус."""
        raw = "" if text is None else str(text)
        mentions = self.resolve(raw)
        return Endpoint(raw, mentions, status_of(mentions))
