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
- Готовность книги: `template_version = "python"` + `algorithm_version` по типу (`core/versions.py`): ВОР/СО `3`, ВОР+СО `11`, КЖ `8`, КЖ+СО `8`, КЖ-ПОМ `4`.
- Книги комплекта — `data/reports/kits/<шифр>_Изм<N>_<дата>/<тип>_<штамп>.xlsx`; объединённые — `data/reports/_merged/`; листы `Метаданные | Данные | Сводная | Ошибки` (+профильные у ВОР+СО, КЖ+СО, КЖ-ПОМ).
- Комплект = шифр + номер изменения из пути + папка; дата комплекта — мода дат штампов документов папки (`documents_store.refresh_kit_date(s)`); при равенстве берётся поздняя.
- Схему БД меняем пересборкой (`core/database.py`; миграций нет — `init_db` отклоняет файл с чужим `user_version` и просит пересобрать); справочник помещений — отдельная `data/reference.db` (через `ATTACH` как `app`).
- Настройки: `settings.json` (git) — пути от корня клона, типы, алиасы, флаги, `ui.*`; ключи AI и `viewer_geometry` — `%APPDATA%\workai\state.json` (`WORKAI_STATE_DIR`). Ключи, рабочие БД и документы в репозиторий не попадают.

## Состояние на 06.12.2026
- 06.12: этап 5 закрыт — 23 теста окна и CLI (`test_controller_edits`, `test_webview_api_dialogs`, `test_exports`), программный код не менялся; покрытие `api/controller.py` 86 %, `api/webview_api.py` 80 %, `core/exports.py` 100 %.
- 06.12: этап 6 закрыт — `stamp_parser.py` разделён: `text.py` (`clean_text`), `doc_codes.py` (шифр: `parse_doc_code`, проверки), `filename_dates.py` (даты и номер изменения из имени файла); публичный импорт через `stamp_parser` сохранён, поведение прежнее. Остался этап 8 (итоговая сверка и отчёт); golden — решение владельца.
- 06.12: этапы 1–4 `docs/REFACTORING_TZ.md` закрыты — baseline (`docs/testing_baseline.md`), карта `AGENTS.md`, архитектура (`docs/ARCHITECTURE.md`), матрица (`docs/test_matrix.md`). Этап 7 закрыт: ruff F401/F841 = 0, тест `test_init_has_no_legacy_tables`, три скрипта в `scripts/README.md`; мёртвые таблицы (`header_synonyms`, `synonym_raw`, `ignored_headers`, `user_roles`) удалены из рабочей `data/app.db` 06.12 с бэкапом `data/backup/app_before_legacy_drop_20261206_135604.db` (`column_rules` живёт: создаётся лениво, окно «Роли столбцов…»). Остались 5 (пробелы), 6 (крупные модули), 8 (итог). Экспликации — без `pdfplumber`; golden — в бэклоге, пересборка за владельцем.
- 06.12: в git добавлены исходные документы 5 комплектов `РД/` — ЭС1 (3 редакции), СКС `Р-1`, СКС `Р-2`, ЭК, АПТ: 33 файла известных типов (ВОР, СО, КЖ), 12,7 МБ (`git add -f`, остальной `РД/` вне git); список — `data/_logs/rd_pick.py` (вне git).
- 06.12: миграции убраны (`core/database.py` — вариант B): нет `migrate_v9`/`migrate_v10`, `SCHEMA_V9–V11_VERSION`, `REFERENCE_DB_PATH` и ALTER-блоков; `files.kit_id` теперь в DDL; `init_db` создаёт схему v12 и отклоняет чужой `user_version` (0 без таблиц = новый файл) с текстом про пересборку. Тесты: `tests/test_db_version.py` (5), `test_migrate_v9.py` и `test_init_adds_schema_hash_to_old_files_table` удалены; документы — `ARCHITECTURE.md` §5, `test_matrix`, `tests/README`.
- 06.12 (golden): эталон `РД/_golden/20261205_173408` собран из **продуктовых** книг (АПС Изм1, ЭС1 Изм1). `test_golden_compare` 12 passed; `test_golden` 2 failed — он ждёт эталон из query-книг (`run_kit_check build` → `golden_collect --folder data/_pq_work/<метка>/books`). Собрать/удалить/skip-защита — решение владельца.
- БД v12; справочник вынесен в `data/reference.db`; `ref_rooms.stage` — этап помещения (Э3/Э4/Э5 2-й очереди — «2»), `core/etap.py`; окно этап не показывает.
- КЖ: трассы, коды позиций `#2`/`#3`, повторы обозначений на `Ошибки`; КЖ+СО — ключ «марка без сечения» (HF ≠ FRHF), бухты СО в метры; КЖ-ПОМ — помещения по этапу документа.
- Трассы КЖ ↔ справочник: `core/route_rooms.py` (алиасы, актуальная редакция — старший номер изменения); остаток по актуальным редакциям 0.
- Помещения: 683 записи (2 очереди), конфликтов «один код — разные помещения» нет.
- ВОР+СО: замечания свёрнуты 1575 → 437, лист `Сводка`, колонка `Важность`.
- Открытые пункты и закрытые решения — `docs/backlog.md`; новые задачи начинаю только по «да».

## Тесты
- 06.12.2026 (полный набор, 107 файлов, после этапов 5–6): **915 passed, 3 skipped, 2 failed** — те же два `test_golden` на эталоне из продуктовых книг (решение владельца); 139 с под coverage (111–114 с без). Покрытие `core/`+`api/` — 89 %, не исполнено 1 142 оператора. Пропуски: нет эталонов АПТ и СВОР ЭС2, старый эталон golden 29.11.
- 06.12 профильные прогоны по ходу правок: 153 passed (чистка `app.db`), 197 passed + 1 skipped (схема и миграции убраны), golden: compare 12 passed, `test_golden` 2 failed / 2 passed / 1 skipped.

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
- Открытые задачи и решения: `docs/backlog.md`; причины замечаний — `docs/error_reasons.md`.
- Подсистемы: `docs/rooms.md`, `docs/kzh.md`, `docs/vor_so.md`, `docs/pq_parity.md`, `docs/header_roles.md`.
- Тесты: `tests/README.md`; baseline и покрытие — `docs/testing_baseline.md`; матрица «поведение → тест» — `docs/test_matrix.md`; архитектура и границы — `docs/ARCHITECTURE.md`; скрипты: `scripts/README.md`.
- Память и контекст: `docs/ai-token-context.md` (ТЗ по сокращению постоянного контекста).