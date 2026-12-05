"""Охват трасс КЖ помещениями справочника: что находится, что нет. Только чтение.

Использование (из корня проекта):

    python -m scripts.route_rooms_check [--db data/app.db] [--ref data/reference.db]
                                        [--out data/exports/probes]

Берутся документы типа КЖ со статусом `PROCESSED` и их сохранённые строки
(`document_tables`/`document_rows`): колонки «Трасса|Начало», «Трасса|Конец» и
«УчастокТрассыКаб». Коды помещений ищет `core.route_rooms` с этапом документа
(`core.etap`): помещения чужого этапа не берутся; справочник читается
из `data/reference.db` (только чтение, без seed).

Результат — `Трассы_Помещения.xlsx` в папке `--out`: «Итоги» (по колонке и
статусу), «Строки» (оба конца / один / ни одного), «Документы», «Ненайденные»,
«Неоднозначные», «Без кода» (образцы текстов без «пом.» — материал для словаря и
ИИ). В БД и книги ничего не пишется. Код выхода 1 — БД или справочник не
открылись либо у документа ошибка чтения.
"""

from __future__ import annotations

import argparse
import collections
import sqlite3
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from core import database, documents_store, etap, kzh, route_rooms  # noqa: E402
from core.doc_types import CABLE_LOG  # noqa: E402
from core.statuses import FileStatus  # noqa: E402
from scripts.report_utils import (  # noqa: E402
    MARK_ERROR, Progress, print_plan, print_summary, reason_of, write_workbook,
)

# Колонки трассы и их подписи в отчёте; «Участок» — промежуточные точки трассы.
COLUMNS = (
    (kzh.KZH_ORDER[1], "Начало"),
    (kzh.KZH_ORDER[2], "Конец"),
    (kzh.KZH_ORDER[3], "Участок"),
)
LABELS = tuple(label for _, label in COLUMNS)
ENDPOINTS = ("Начало", "Конец")
STATUS_ORDER = (route_rooms.FOUND, route_rooms.AMBIGUOUS, route_rooms.MISSING)
# Сколько примеров текста хранить на код и сколько строк «Без кода» показывать.
EXAMPLES = 3
NO_CODE_LIMIT = 50


def _percent(part: int, total: int) -> float:
    """Доля в процентах с одним знаком; пустой знаменатель — 0."""
    return round(100.0 * part / total, 1) if total else 0.0


def _connect_ro(path: str) -> sqlite3.Connection:
    """Соединение только для чтения: книги и БД скрипт не меняет."""
    connection = sqlite3.connect("file:%s?mode=ro" % Path(path).as_posix(), uri=True)
    connection.row_factory = sqlite3.Row
    return connection


class Scan:
    """Накопитель замера по всем документам (статусы, строки, коды, примеры)."""

    def __init__(self) -> None:
        self.rows = 0
        self.columns: dict[str, collections.Counter] = {
            label: collections.Counter() for label in LABELS}
        self.both = 0
        self.one = 0
        self.none = 0
        self.no_code = 0
        self.documents: list[list] = []
        self.missing: dict[str, dict] = {}
        self.ambiguous: dict[str, dict] = {}
        self.no_code_texts: collections.Counter = collections.Counter()

    def merge(self, stats: dict, document: str) -> None:
        """Добавляет замер одного документа и строку листа «Документы»."""
        self.rows += stats["rows"]
        for label, counter in stats["columns"].items():
            self.columns[label].update(counter)
        self.both += stats["both"]
        self.one += stats["one"]
        self.none += stats["none"]
        self.no_code += stats["no_code"]
        self.no_code_texts.update(stats["no_code_texts"])
        for code, item in stats["missing"].items():
            target = self.missing.setdefault(code, {"n": 0, "docs": set(), "texts": []})
            target["n"] += item["n"]
            target["docs"].add(document)
            for text in item["texts"]:
                if len(target["texts"]) < EXAMPLES and text not in target["texts"]:
                    target["texts"].append(text)
        for code, item in stats["ambiguous"].items():
            target = self.ambiguous.setdefault(code, {"n": 0, "docs": set(), "labels": set()})
            target["n"] += item["n"]
            target["docs"].add(document)
            target["labels"] |= item["labels"]
        rows = stats["rows"]
        self.documents.append([
            document, rows,
            _percent(stats["columns"]["Начало"][route_rooms.FOUND], rows),
            _percent(stats["columns"]["Конец"][route_rooms.FOUND], rows),
            _percent(stats["columns"]["Участок"][route_rooms.FOUND], rows),
            stats["both"], stats["no_code"],
        ])


def _documents(connection: sqlite3.Connection) -> list[sqlite3.Row]:
    """Документы КЖ, по которым уже сохранены данные (`PROCESSED`)."""
    return list(connection.execute(
        "SELECT id, doc_code, filename, path FROM files WHERE doc_type = ? AND status = ?"
        " ORDER BY id", (CABLE_LOG, FileStatus.PROCESSED.value)))


def _data_rows(connection: sqlite3.Connection, file_id: int):
    """Непустые строки документа: канонические значения, как их видит книга КЖ."""
    for table in documents_store.load_tables(connection, file_id):
        for row in documents_store.load_rows(connection, table["id"]):
            canonical = row.get("canonical") or {}
            values = [canonical.get(name) for name, _ in COLUMNS]
            if row.get("is_empty") or not any(str(value or "").strip() for value in values):
                continue
            yield canonical


def _measure_document(connection: sqlite3.Connection, index: route_rooms.RoomIndex,
                      file_id: int) -> dict:
    """Статусы упоминаний и строк по одному документу КЖ."""
    stats = {
        "rows": 0,
        "columns": {label: collections.Counter() for label in LABELS},
        "both": 0, "one": 0, "none": 0, "no_code": 0,
        "missing": {}, "ambiguous": {},
        "no_code_texts": collections.Counter(),
    }
    for canonical in _data_rows(connection, file_id):
        stats["rows"] += 1
        endpoints = {}
        for name, label in COLUMNS:
            text = canonical.get(name)
            endpoint = index.endpoint(text)
            stats["columns"][label].update(
                mention.status for mention in endpoint.mentions)
            if label in ENDPOINTS:
                endpoints[label] = endpoint
                if endpoint.status == route_rooms.NO_CODE:
                    stats["no_code_texts"][str(text or "").strip()] += 1
            for mention in endpoint.mentions:
                if mention.status == route_rooms.MISSING:
                    item = stats["missing"].setdefault(mention.code, {"n": 0, "texts": []})
                    item["n"] += 1
                    if len(item["texts"]) < EXAMPLES and str(text) not in item["texts"]:
                        item["texts"].append(str(text))
                elif mention.status == route_rooms.AMBIGUOUS:
                    item = stats["ambiguous"].setdefault(
                        mention.code, {"n": 0, "labels": set()})
                    item["n"] += 1
                    item["labels"].update(room.label for room in mention.candidates)
        found = sum(1 for endpoint in endpoints.values()
                    if endpoint.status == route_rooms.FOUND)
        if found == len(ENDPOINTS):
            stats["both"] += 1
        elif found:
            stats["one"] += 1
        else:
            stats["none"] += 1
            if all(endpoint.status == route_rooms.NO_CODE for endpoint in endpoints.values()):
                stats["no_code"] += 1
    return stats


def _sheets(scan: Scan) -> list[dict]:
    """Листы книги замера: итоги, строки, документы, коды и тексты без «пом.»."""
    totals = []
    for label in LABELS:
        counter = scan.columns[label]
        total = sum(counter.values())
        for status in STATUS_ORDER:
            totals.append([label, status, counter[status],
                           _percent(counter[status], total)])
        totals.append([label, "всего «пом.»", total, 100.0 if total else 0.0])
    rows = [
        ["Строк в КЖ", scan.rows, 100.0],
        ["Оба конца найдены", scan.both, _percent(scan.both, scan.rows)],
        ["Один конец найден", scan.one, _percent(scan.one, scan.rows)],
        ["Ни один конец не найден", scan.none, _percent(scan.none, scan.rows)],
        ["Без «пом.» в начале и конце", scan.no_code, _percent(scan.no_code, scan.rows)],
    ]
    missing = sorted(scan.missing.items(), key=lambda item: (-item[1]["n"], item[0]))
    ambiguous = sorted(scan.ambiguous.items(), key=lambda item: (-item[1]["n"], item[0]))
    return [
        {"title": "Итоги", "header": ["Колонка", "Статус", "Упоминаний", "Доля, %"],
         "rows": totals, "freeze": "A2", "widths": {1: 12, 2: 18, 3: 12, 4: 10}},
        {"title": "Строки", "header": ["Показатель", "Строк", "Доля, %"],
         "rows": rows, "freeze": "A2", "widths": {1: 30, 2: 10, 3: 10}},
        {"title": "Документы",
         "header": ["Документ", "Строк", "Начало, %", "Конец, %", "Участок, %",
                    "Оба конца", "Без «пом.»"],
         "rows": scan.documents, "freeze": "A2",
         "widths": {1: 95, 2: 8, 3: 10, 4: 10, 5: 10, 6: 10, 7: 10}},
        {"title": "Ненайденные", "header": ["Код", "Встреч", "Документов", "Пример текста"],
         "rows": [[code, item["n"], len(item["docs"]), " | ".join(item["texts"])]
                  for code, item in missing],
         "freeze": "A2", "widths": {1: 16, 2: 10, 3: 12, 4: 110}},
        {"title": "Неоднозначные",
         "header": ["Код", "Встреч", "Документов", "Кандидаты"],
         "rows": [[code, item["n"], len(item["docs"]), "; ".join(sorted(item["labels"]))]
                  for code, item in ambiguous],
         "freeze": "A2", "widths": {1: 16, 2: 10, 3: 12, 4: 80}},
        {"title": "Без кода", "header": ["Текст", "Встреч"],
         "rows": [[text, count]
                  for text, count in scan.no_code_texts.most_common(NO_CODE_LIMIT)],
         "freeze": "A2", "widths": {1: 120, 2: 10}},
    ]


def _top_line(title: str, items: dict[str, dict]) -> str:
    """Строка итога: сколько кодов и пять самых частых."""
    top = sorted(items.items(), key=lambda item: (-item[1]["n"], item[0]))[:5]
    tail = ", ".join("%s — %d" % (code, item["n"]) for code, item in top)
    return "%s: %d%s" % (title, len(items), ("; топ: " + tail) if tail else "")


def _summary(scan: Scan) -> list[str]:
    """Итоговые строки в консоль."""
    lines = []
    for label in LABELS:
        counter = scan.columns[label]
        total = sum(counter.values())
        lines.append("%s: «пом.» %d, найдено %d (%.1f%%), неоднозначно %d, не найдено %d" % (
            label, total, counter[route_rooms.FOUND],
            _percent(counter[route_rooms.FOUND], total),
            counter[route_rooms.AMBIGUOUS], counter[route_rooms.MISSING]))
    lines.append("Строк: %d, оба конца найдены %d (%.1f%%), без «пом.» %d (%.1f%%)" % (
        scan.rows, scan.both, _percent(scan.both, scan.rows),
        scan.no_code, _percent(scan.no_code, scan.rows)))
    lines.append(_top_line("Ненайденные коды", scan.missing))
    lines.append(_top_line("Неоднозначные коды", scan.ambiguous))
    return lines


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--db", default=str(ROOT / "data" / "app.db"), help="файл БД документов")
    parser.add_argument("--ref", default="", help="справочник (по умолчанию рядом с БД)")
    parser.add_argument("--out", default="data/exports/probes", help="папка результата")
    args = parser.parse_args(argv)
    out_dir = Path(args.out)
    ref_path = args.ref or database.reference_db_path(args.db)

    for path, title in ((args.db, "БД документов"), (ref_path, "справочник")):
        if not Path(path).is_file():
            print("нет файла — %s: %s" % (title, path))
            return 1

    app = _connect_ro(args.db)
    ref = _connect_ro(ref_path)
    try:
        index = route_rooms.RoomIndex.from_connection(ref)
        if not index.rooms:
            print("справочник пуст:", ref_path)
            return 1
        # Помещения ищутся по этапу документа (Э3/Э4/Э5 Здания ЕДЦМ): индекс
        # на каждый этап строится один раз.
        indexes: dict[str, route_rooms.RoomIndex] = {"": index}

        def index_for(stage: str) -> route_rooms.RoomIndex:
            if stage not in indexes:
                indexes[stage] = route_rooms.RoomIndex.from_connection(ref, stage=stage)
            return indexes[stage]

        documents = _documents(app)
        if not documents:
            print("в БД нет документов %s со статусом %s" % (
                CABLE_LOG, FileStatus.PROCESSED.value))
            return 0
        print_plan("Документы КЖ", [(args.db, len(documents))], out_dir)
        print("Справочник: %s | помещений: %d" % (ref_path, len(index.rooms)))
        scan = Scan()
        progress = Progress(len(documents))
        problems: list[tuple[str, str, str, str]] = []
        for number, document in enumerate(documents, 1):
            name = document["filename"] or document["path"]
            progress.step(CABLE_LOG, number, len(documents), name)
            try:
                scan.merge(_measure_document(
                    app, index_for(etap.from_code(document["doc_code"])),
                    int(document["id"])),
                    str(document["path"] or name))
            except Exception as error:  # noqa: BLE001 — документ пользователя
                problems.append((CABLE_LOG, MARK_ERROR, str(document["path"] or name),
                                 reason_of(error)))
        written = write_workbook(out_dir / "Трассы_Помещения.xlsx", _sheets(scan))
        if written.startswith("НЕ ЗАПИСАН"):
            print(written)
            return 1
        print("Книга замера:", written)
    finally:
        ref.close()
        app.close()
    print_summary(_summary(scan), problems, len(documents) - len(problems),
                  len(documents), out_dir)
    return 1 if problems else 0


if __name__ == "__main__":
    sys.exit(main())

