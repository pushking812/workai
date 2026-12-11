# ASK.md — постоянная память проекта workai

Коротко: назначение, карта, команды, инварианты, состояние. Детали — в профильных файлах (см. «Куда идти»). Лимит файла — 8 000 знаков, предел — 10 000.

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
- Настройки: `settings.json` (git) — пути от корня клона, типы, алиасы, флаги, `ui.*`; ключи AI и `viewer_geometry` — `%APPDATA%\workai\state.json` (`WORKAI_STATE_DIR`). Ключи, рабочие БД и документы в репозиторий не попадают.

## Состояние на 11.12.2026
- 11.12 (СО в. 5, `ВОР+СО` в. 15, КЖ+СО в. 10): строки-продолжения наименования СО (АПТ: строчная буква, знак «Ø»/«(», параметр «Q=», код в первом слове — сразу под пунктом) дописываются к пункту и разделом не становятся (`so_table._continuations`, `docs/pq_parity.md`); разбор DOCX не менялся (`merge_wrapped_names` пропускает таблицы АПТ по порогу нумерации). Книги пересобирает владелец.
- 11.12 (СО в. 4, `ВОР+СО` в. 14, КЖ+СО в. 9): `Раздел` СО — серия заголовков подряд вкладывается через « | », одиночный после данных начинает путь заново (вариант A, `docs/pq_parity.md`); `РазделНПП` — номер на каждый уровень, «-» у безномерного, номер по строкам N.1/N.2 (`_number_from_rows`); `Данные` ВОР+СО — плюс `СО_ТипМаркаОбозначение`, `СО_КодПродукции`, `СО_Поставщик` (`link_table.BOOK_COLUMNS`, эталон 34 колонки не тронут). Книги пересобирает владелец.
- 06.12 (`ВОР+СО` в. 12): словарь «работа без ссылки» (демонтаж, измерения, грунт, погрузка, пробивка) — отдельный тип на `Ошибки` с важностью «справочно», одна запись на документ, строка в `Сводке`; подсказка по марке важнее словаря. Книги пересобирает владелец.
- 06.12 (`ВОР+СО` в. 13): причина группового сдвига — сравнение с СО предыдущего изменения (`sheets._shift_cause`, `documents_store.previous_revision_files`): половина и больше совпавших названий — «ссылки остались с прошлой редакции», иначе по строкам ВОР — «в СО вставили/удалили пункт», сомнительные — нейтрально; замер ЭО1 Изм1 — «вставили». Книги пересобирает владелец.
- 06.12 (golden закрыт): `test_golden` уходит в `skip` на эталоне из продуктовых книг (признак — нет листов стенда), расхождение данных по-прежнему падает. Разбор падений: продукты из снимка `данные.db` совпали с эталоном (6 книг, 0 отличий, `data/_logs/golden_product_check.py`). Детали — `docs/backlog.md`.
- 06.12: этап 5 закрыт — 23 теста окна/CLI (`test_controller_edits`, `test_webview_api_dialogs`, `test_exports`), код не менялся; controller 86 %, webview_api 80 %.
- 06.12: этапы 6 и 8 закрыты — `stamp_parser.py` разделён (`text.py`, `doc_codes.py`, `filename_dates.py`), итог — `docs/refactoring_report.md`; golden — решение владельца.
- 06.12: этапы 1–8 ТЗ закрыты (baseline, `AGENTS.md`, архитектура, матрица тестов, покрытие, `stamp_parser`, мёртвый код; итог — `docs/refactoring_report.md`). Мёртвые таблицы удалены из `data/app.db` (бэкап `data/backup/app_before_legacy_drop_20261206_135604.db`); `column_rules` живёт (окно «Роли столбцов…»); эталон из query-книг — за владельцем.
- 06.12: в git добавлены документы 5 комплектов `РД/` (ЭС1, СКС Р-1/Р-2, ЭК, АПТ; 33 файла, 12,7 МБ, `git add -f`); остальной `РД/` вне git.
- 06.12: миграции убраны (`core/database.py`, вариант B): `init_db` создаёт схему v12, чужой `user_version` отклоняет (`tests/test_db_version.py`); `docs/ARCHITECTURE.md` §5.
- 06.12 (golden): эталон `РД/_golden/20261205_173408` — продуктовые книги (АПС Изм1, ЭС1 Изм1), `test_golden_compare` 12 passed; эталон из query-книг — за владельцем.
- БД v12; справочник вынесен в `data/reference.db`; `ref_rooms.stage` — этап помещения (Э3/Э4/Э5 2-й очереди — «2»), `core/etap.py`; окно этап не показывает.
- КЖ: трассы, коды позиций `#2`/`#3`, повторы обозначений на `Ошибки`; КЖ+СО — ключ «марка без сечения» (HF ≠ FRHF), бухты СО в метры; КЖ-ПОМ — помещения по этапу документа.
- Трассы КЖ ↔ справочник: `core/route_rooms.py` (алиасы, актуальная редакция — старший номер изменения); остаток по актуальным редакциям 0.
- Помещения: 683 записи (2 очереди), конфликтов «один код — разные помещения» нет.
- ВОР+СО: замечания свёрнуты 1575 → 437, лист `Сводка`, колонка `Важность`.
- Открытые пункты и закрытые решения — `docs/backlog.md`; новые задачи начинаю только по «да». Следующий шаг: пересборка книг `ВОР+СО` в. 13 и эталона golden — владелец.

## Тесты
- 06.12.2026 (полный набор, после `ВОР+СО` в. 13): **925 passed, 6 skipped, 0 failed**; 116 с без coverage. Покрытие `core/`+`api/` — 89 %. Пропуски: golden по версии (эталон собран при в. 12), нет эталонов АПТ/СВОР, старый golden 29.11.
- 06.12 профильные: 153 (чистка `app.db`), 197+1 skip (схема), `test_sheets` 35, golden compare 12; шаг 4 — 106 passed (`test_sheets*`, `test_kit_report`, `test_versions`, `test_vor_so_errors_sheet`, `test_pq_model`).

## Куда идти (задача → начальные файлы)

| Тип задачи | Начальные файлы |
|---|---|
| GUI/API | `ui/index.html`, `ui/js/app.js`, `api/webview_api.py`, `api/controller.py` |
| DOCX, штамп, шапки | `core/documents_import.py`, `core/doc_converter.py`, `core/doc_types.py`, `core/parsers/*` |
| БД, комплекты, отчёты в дереве | `core/database.py`, `core/documents_store.py`, `core/kits.py` |
| Книги отчётов | `core/kit_report.py`, `core/kit_rows.py`, `core/report_book.py`, `core/report_merge.py`, `core/pivot.py` |
| ВОР+СО | `core/so_allocation.py`, `core/name_link.py`, `core/pq_model/*`, `docs/vor_so.md` |
| КЖ, КЖ+СО, КЖ-ПОМ | `core/kzh.py`, `core/cable_link.py`, `core/rooms_book.py`, `docs/kzh.md` |
| Справочник, трассы, этап | `core/reference_store.py`, `core/reference_exchange.py`, `core/route_rooms.py`, `core/etap.py`, `docs/rooms.md` |
| Power Query и шаблоны | `PQ/…`, `core/query_builder.py`, `scripts/pq_sync.py`, `docs/pq_parity.md` |
| Тесты и проверки | `tests/README.md` + тесты подсистемы |

Карта для AI — `AGENTS.md` (область → модуль → тест); этот файл держит состояние и маршруты по подсистемам.

## Профильные документы
- План и ход переработки: `docs/rework.md`, `docs/rework_plan.md`.
- Итог рефакторинга по ТЗ: `docs/refactoring_report.md`.
- Открытые задачи и решения: `docs/backlog.md`; причины замечаний — `docs/error_reasons.md`.
- Подсистемы: `docs/rooms.md`, `docs/kzh.md`, `docs/vor_so.md`, `docs/pq_parity.md`, `docs/header_roles.md`.
- Тесты: `tests/README.md`; baseline и покрытие — `docs/testing_baseline.md`; матрица «поведение → тест» — `docs/test_matrix.md`; архитектура и границы — `docs/ARCHITECTURE.md`; скрипты: `scripts/README.md`.
- Память и контекст: `docs/ai-token-context.md` (ТЗ по сокращению постоянного контекста).