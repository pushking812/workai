"""Версии алгоритмов и шаблонов (этап 8 переработки, ТЗ п. 10).

У частного алгоритма (ВОР, СО, ВОР+СО, КЖ, СВОР) свой строковый идентификатор
(`ALGORITHM_VERSIONS`), у шаблона Power Query — маркер версии `TemplateVersion`
в самой книге (имя в `xl/workbook.xml`, поэтому копия шаблона несёт версию, с
которой собрана). Версии пишутся в `reports` и сверяются при сборке книг:
шаблон без маркера или с другой версией останавливает генерацию с текстом,
что именно разошлось.
"""

from __future__ import annotations

from typing import Any, Mapping

from core import workbook
from core.doc_types import CABLE_LOG, SPEC, SVOR, VOR
from core.kit_rows import ROOM_TYPE

# Отчёт «связь ВОР и СО»: своего типа документа у него нет.
VOR_SO = "ВОР+СО"
# Отчёт «связь кабельного журнала со спецификацией» — тоже без своего типа документа.
CABLE_SO = "КЖ+СО"

# Версия шаблонов PQ. Поднимается вручную, когда меняются запросы или структура
# шаблона; в книги её проставляет `scripts/set_template_version.py`.
TEMPLATE_VERSION = "1"
# Имя книги с маркером версии шаблона (латиницей — как `ExternalData_N`).
TEMPLATE_VERSION_NAME = "TemplateVersion"

# Идентификаторы частных алгоритмов (ТЗ п. 10.1). У КЖ книга собирается Python
# (`core.kit_report` + `core.kzh`), шаблона PQ нет; СВОР — ещё без алгоритма.
ALGORITHM_VERSIONS: dict[str, str] = {
    VOR: "3",   # сводная: пункт, разделы уровнями, исходный порядок, итоги
    SPEC: "5",  # строки-продолжения наименования (АПТ) дописываются к пункту, разделом не становятся (в. 5); `Раздел`: серия заголовков подряд вкладывается через « | » (в. 4); сводная: комплект и пункты уровнями, `Пункт`, исходный порядок
    VOR_SO: "15",  # СО: строки-продолжения наименования дописываются к пункту (`so_table._continuations`, в. 15); `Раздел` СО: серия заголовков подряд вкладывается через « | » (в. 14); `Ошибки`: причина группового сдвига — сравнение с СО предыдущего изменения (`sheets._shift_cause`, в. 13); работы без ссылки на СО (демонтаж, измерения, земляные работы, погрузка, пробивка) — справочно, словарь `sheets.WORK_WITHOUT_SO` (в. 12); групповой сдвиг продлевается назад на пункты, совпавшие случайно (1 шт. = 1 шт.), знак сдвига — по ссылке ВОР; `Ошибки`: групповой сдвиг ссылок (ВОР п. n = СО п. n+d) одной записью, жаргон «NППРДСО» убран из свёрнутого текста; «дубль номера в ВОР»: пояснение с названиями строк и ссылкой на СО; сводная: комплект -> раздел -> пункты с колонкой `Пункт`; `Ошибки`: подсказка пары по марке, однотипные замечания свёрнуты, колонка `Важность`, одна запись на пункт СО, справочные одной записью на тип, объёмы у «проверить вручную»; лист `Сводка` (паспорт и «Заключение»)
    CABLE_LOG: "9",  # `Сводная`: несколько журналов в комплекте — уровень на журнал (наименование из штампа), в объединённой книге — уровень на комплект; `Метаданные`: штамп документа целиком (в. 9); трасса — подколонки шапки склеиваются в одну роль (`join_roles`)
    CABLE_SO: "10",  # СО: строки-продолжения наименования дописываются к пункту (в. 10); `СО_Раздел`: серия заголовков подряд вкладывается через « | » (в. 9); КЖ-СО: бухты и упаковки СО в метры, режим «марка»; патч-корды — статус «патч-корд, шт.»
    ROOM_TYPE: "4",  # КЖ-ПОМ: помещения ищутся по этапу документа (Э3/Э4/Э5 Здания ЕДЦМ)
    SVOR: "1",
}

# Вид книги отчёта: собрана с нуля на Python (`core.kit_report`), шаблона PQ нет.
# Пишется в `reports.template_version` вместо версии шаблона: по ней видно, что
# книга не копия шаблона, а старые копии пересобираются при следующей генерации.
PYTHON_BOOK = "python"


class VersionError(Exception):
    """Версия шаблона не совпала с ожидаемой: сборка книги останавливается."""


def algorithm_version(report_type: str | None) -> str | None:
    """Версия частного алгоритма по типу отчёта; None — такого типа в реестре нет."""
    return ALGORITHM_VERSIONS.get(report_type or "")


def template_version(path: str) -> str | None:
    """Маркер версии шаблона в книге; None — маркера нет."""
    return workbook.get_defined_name(path, TEMPLATE_VERSION_NAME)


def stamp_template(path: str, version: str | None = None) -> bool:
    """Ставит маркер версии в книгу; True, если файл изменился."""
    return workbook.set_defined_name(path, TEMPLATE_VERSION_NAME, version or TEMPLATE_VERSION)


def check_template(path: str, kind: str, expected: str | None = None) -> dict[str, Any]:
    """Состояние версии шаблона: `ok` / `missing` / `mismatch` и текст для пользователя."""
    expected = expected or TEMPLATE_VERSION
    actual = template_version(path)
    state: dict[str, Any] = {"kind": kind, "path": path, "expected": expected, "actual": actual}
    if actual is None:
        return {**state, "status": "missing",
                "message": f"шаблон {kind} ({path}): нет маркера версии — "
                           f"прогоните scripts/set_template_version.py"}
    if actual != expected:
        return {**state, "status": "mismatch",
                "message": f"шаблон {kind} ({path}): версия {actual}, ожидается {expected} — "
                           f"обновите шаблон или поднимите версию в core/versions.py"}
    return {**state, "status": "ok", "message": ""}


def require_templates(specs: Mapping[str, str], expected: str | None = None) -> dict[str, str]:
    """Версии шаблонов перед сборкой книг: `{вид книги: версия}`, иначе `VersionError`.

    `specs` — вид книги (ВОР, СО, ВОР+СО) -> путь шаблона.
    """
    versions: dict[str, str] = {}
    problems: list[str] = []
    for kind, path in specs.items():
        state = check_template(path, kind, expected)
        if state["status"] != "ok":
            problems.append(str(state["message"]))
            continue
        versions[str(kind)] = str(state["actual"])
    if problems:
        raise VersionError("сборка остановлена — " + "; ".join(problems))
    return versions
