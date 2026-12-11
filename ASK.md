# ASK.md — постоянная память проекта workai

Коротко: назначение, карта, команды, инварианты, состояние; детали — в профильных файлах. Лимит — 8 000 (предел 10 000).

## Проект
БД строительных документов (ВОР, СО, СВОР, КЖ) на Python + SQLite; окно на PyWebView. Поток: `.docx` → разбор → данные в БД → книги отчётов Excel. ТЗ — `ТЗ на переработку workai.md`, план — `docs/rework.md`, `docs/rework_plan.md`: этапы 1–8, 10, 11 сделаны; этап 9 — КЖ готов, СВОР отложен (`apply_mapping` тоже).

## Карта каталогов
- `ui/` → `api/webview_api.py` (мост окна) → `api/controller.py` (сценарии) → `core/` (алгоритмы).
- `core/` — разбор, БД, книги отчётов; `core/parsers/` — DOCX, шапки, штамп; `core/pq_model/` — Python-эталон ВОР+СО.
- `scripts/` — единственный путь к Excel и Power Query (`pq_refresh_check.ps1`, `pq_eval.ps1`, `pq_sync.py`, `run_kit_check.py`, `verify_kits.py`).
- `PQ/` — шаблоны и запросы `.pq`; `РД/` — исходные документы и эталоны; `data/` — БД и книги (`РД/`, `data/` вне git).

## Команды
- Окно: `python main.py` из venv `%TEMP%\workai_venv`.
- Полный прогон: `$env:PYTHONUTF8=1; & $env:TEMP\workai_venv\Scripts\python.exe -m pytest -q` (~3 мин).
- Точечно: тот же вызов с `tests/test_<имя>.py`; правки только в `ui/` — `node --check ui/js/app.js` и `tests/test_ui_contract.py`.
- Что чем покрыто и когда нужен полный прогон — `tests/README.md`.

## Инварианты
- Данные документа только в БД (`document_tables`/`document_rows`), CSV нет.
- Книги и запросы — только через `scripts/`; книги правим как zip или `pq_sync.py`, не openpyxl; свой COM-код не пишем.
- Продукт отчётов — Python (`core/kit_report.py`); стенд PQ заморожен, но эталон при сверке таблиц — вывод PQ; расхождение допустимо только с записью «прав PQ / прав Python».
- Готовность книги: `template_version = "python"` + `algorithm_version` по типу (`core/versions.py`): ВОР `3`, СО `5`, ВОР+СО `15`, КЖ `8`, КЖ+СО `10`, КЖ-ПОМ `4`.
- Книги комплекта — `data/reports/kits/<шифр>_Изм<N>_<дата>/<тип>_<штамп>.xlsx`; объединённые — `data/reports/_merged/`; листы `Метаданные | Данные | Сводная | Ошибки` (+профильные у ВОР+СО, КЖ+СО, КЖ-ПОМ).
- Комплект = шифр + номер изменения из пути + папка; дата комплекта — мода дат штампов документов папки (`documents_store.refresh_kit_date(s)`); при равенстве берётся поздняя.
- Схему БД меняем пересборкой (`core/database.py`; миграций нет — `init_db` отклоняет файл с чужим `user_version` и просит пересобрать); справочник помещений — отдельная `data/reference.db` (через `ATTACH` как `app`).
- Настройки: `settings.json` (git) — пути от корня клона, типы, алиасы, флаги, `ui.*`; ключи AI и `viewer_geometry` — `%APPDATA%\workai\state.json` (`WORKAI_STATE_DIR`). Ключи, документные БД (`data/app.db`, `data/backup/`, `data/_pq_work/`) и документы в репозиторий не попадают; справочник `data/reference.db` — в git.

## Состояние на 12.12.2026
- 12.12: `data/reference.db` (12 зданий / 36 этажей / 683 помещения, 143 КБ) добавлен в git. Исключение `!data/reference.db` стояло с `866bf70`, но самого файла в репозитории не было: на свежем клоне справочник был пустым (сид `spravochniki.xlsx` тоже вне git) и `КЖ-ПОМ` не собирался. Правило — `docs/rooms.md` §2.

- 11.12 (СО в. 5, `ВОР+СО` в. 15, КЖ+СО в. 10): строки-продолжения наименования СО (АПТ: строчная буква, знак «Ø»/«(», параметр «Q=», код в первом слове — сразу под пунктом) дописываются к пункту и разделом не становятся (`so_table._continuations`, `docs/pq_parity.md`); разбор DOCX не менялся (`merge_wrapped_names` пропускает таблицы АПТ). Книги пересобирает владелец.
- 11.12 (СО в. 4, `ВОР+СО` в. 14, КЖ+СО в. 9): `Раздел` СО — серия заголовков подряд вкладывается через « | », одиночный после данных начинает путь заново (вариант A, `docs/pq_parity.md`); `РазделНПП` — номер на каждый уровень, «-» у безномерного, номер по строкам N.1/N.2 (`_number_from_rows`); `Данные` ВОР+СО — плюс `СО_ТипМаркаОбозначение`, `СО_КодПродукции`, `СО_Поставщик` (`link_table.BOOK_COLUMNS`, эталон 34 колонки не тронут).
- 06.12 (`ВОР+СО` в. 12): словарь «работа без ссылки» (демонтаж, измерения, грунт, погрузка, пробивка) — отдельный тип на `Ошибки` с важностью «справочно», одна запись на документ, строка в `Сводке`; подсказка по марке важнее словаря.
- 06.12 (`ВОР+СО` в. 13): причина группового сдвига — сравнение с СО предыдущего изменения (`sheets._shift_cause`, `documents_store.previous_revision_files`): половина и больше совпавших названий — «ссылки остались с прошлой редакции», иначе по строкам ВОР — «в СО вставили/удалили пункт», сомнительные — нейтрально; замер ЭО1 Изм1 — «вставили». Golden: `test_golden` уходит в `skip` на эталоне из продуктовых книг, эталон `РД/_golden/20261205_173408` (АПС Изм1, ЭС1 Изм1) — `test_golden_compare` 12 passed (`docs/backlog.md`).
- 06.12: этапы 1–8 ТЗ закрыты (baseline, `AGENTS.md`, архитектура, матрица тестов, покрытие 89 %, `stamp_parser` → `text.py`/`doc_codes.py`/`filename_dates.py`, мёртвый код). Мёртвые таблицы удалены из `data/app.db` (бэкап `data/backup/app_before_legacy_drop_20261206_135604.db`), `column_rules` живёт; миграции убраны — `init_db` создаёт v12 и отклоняет чужой `user_version` (`tests/test_db_version.py`, `docs/ARCHITECTURE.md` §5). Этап 5 — 23 теста окна/CLI, код не менялся (controller 86 %, webview_api 80 %).
- 06.12: в git добавлены документы 5 комплектов `РД/` (ЭС1, СКС Р-1/Р-2, ЭК, АПТ; 33 файла, 12,7 МБ), остальной `РД/` вне git; эталон из query-книг — за владельцем.
- БД v12; справочник в `data/reference.db`; `ref_rooms.stage` — этап помещения (Э3–Э5 2-й очереди — «2», `core/etap.py`), окно этап не показывает.
- КЖ: трассы, коды позиций `#2`/`#3`, повторы обозначений на `Ошибки`; КЖ+СО — ключ «марка без сечения» (HF ≠ FRHF), бухты СО в метры; КЖ-ПОМ — помещения по этапу документа.
- Трассы КЖ ↔ справочник: `core/route_rooms.py` (алиасы, актуальная редакция — старший номер изменения), остаток 0.
- ВОР+СО: замечания свёрнуты 1575 → 437, лист `Сводка`, колонка `Важность`.
- Открытые пункты — `docs/backlog.md`; новые задачи — только по «да». Следующий шаг: пересборка книг `ВОР+СО` в. 15 и эталона golden — владелец.

## Тесты
- 12.12 (правка только `.gitignore`/docs): 22 passed (`test_reference_db`, `test_rooms_book`, `test_reference_store`). Полный 06.12 (после `ВОР+СО` в. 13): **925 passed, 6 skipped, 0 failed**, 116 с; покрытие 89 %; пропуски — golden по версии, нет эталонов АПТ/СВОР; профильные прогоны — `tests/README.md`.

## Куда идти (задача → начальные файлы)

| Тип задачи | Начальные файлы |
|---|---|
| GUI/API | `ui/index.html`, `ui/js/app.js`, `api/webview_api.py`, `api/controller.py` |
| DOCX, штамп, шапки, тип | `core/documents_import.py`, `core/doc_converter.py`, `core/doc_types.py`, `core/parsers/*` |
| БД, комплекты, книги отчётов | `core/database.py`, `core/documents_store.py`, `core/kits.py`, `core/kit_report.py`, `core/report_book.py`, `core/pivot.py` |
| ВОР+СО, КЖ+СО, КЖ-ПОМ | `core/so_allocation.py`, `core/name_link.py`, `core/pq_model/*`, `core/kzh.py`, `core/cable_link.py`, `core/rooms_book.py` (+ `docs/vor_so.md`, `docs/kzh.md`) |
| Справочник, трассы, этап, PQ | `core/reference_store.py`, `core/route_rooms.py`, `core/etap.py`, `core/query_builder.py`, `scripts/pq_sync.py` (+ `docs/rooms.md`, `docs/pq_parity.md`) |
| Тесты и проверки | `tests/README.md` + тесты подсистемы |

Карта для AI — `AGENTS.md` (область → модуль → тест); этот файл держит состояние и маршруты по подсистемам.

## Профильные документы
- План и итог переработки: `docs/rework.md`, `docs/rework_plan.md`, `docs/refactoring_report.md`; открытые задачи и причины замечаний — `docs/backlog.md`, `docs/error_reasons.md`.
- Подсистемы: `docs/rooms.md`, `docs/kzh.md`, `docs/vor_so.md`, `docs/pq_parity.md`, `docs/header_roles.md`; память/контекст — `docs/ai-token-context.md`.
- Тесты: `tests/README.md`, baseline — `docs/testing_baseline.md`, матрица — `docs/test_matrix.md`, архитектура — `docs/ARCHITECTURE.md`, скрипты — `scripts/README.md`.