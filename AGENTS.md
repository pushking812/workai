# AGENTS.md — карта проекта workai (для AI-агента)

Этап 2 `docs/REFACTORING_TZ.md`: короткая навигация, чтобы типовую задачу можно было решить до чтения всего каталога. Память сессии и режимы — `ASK.md` и `.clinerules`; подробности модулей здесь не дублируются, только ссылки.

## 1. Назначение

БД строительных документов (ВОР, СО, СВОР, КЖ) на Python + SQLite, окно на PyWebView. Поток: `.docx` → разбор → данные в БД (`document_tables` / `document_rows`) → книги отчётов Excel по комплектам. Книги собирает Python (`core/kit_report.py`); Power Query — замороженный стенд и эталон сверки, не продукт.

## 2. Порядок чтения для типовой задачи

1. `ASK.md` — состояние, команды, маршруты «задача → файлы» (читать первым в каждой сессии).
2. `docs/ARCHITECTURE.md` — слои, модули, границы, что нельзя менять.
3. `docs/test_matrix.md` — связь «поведение → тест» по областям.
4. Профильный документ задачи (`docs/kzh.md`, `docs/vor_so.md`, `docs/rooms.md`, `docs/pq_parity.md`, `docs/error_reasons.md`, `docs/header_roles.md`) и тест подсистемы.

Файлы читать по одному (длинные — частями по 120–150 строк); определения искать поиском, а не чтением каталогов целиком.

## 3. Каталоги

| Каталог | Ответственность | Чего там быть не должно |
|---|---|---|
| `ui/` | разметка, стили, JS-вызовы API | расчётов, работы с БД и книгами |
| `api/` | мост JS → Python (`webview_api.py`) и сценарии окна (`controller.py`) | алгоритмов разбора и сборки книг |
| `core/` | алгоритмы: разбор, БД, книги, связи | путей к UI, состояния окна |
| `core/parsers/` | DOCX, шапки, штамп, нумерация | работы с БД |
| `core/pq_model/` | Python-эталон таблиц PQ (ВОР+СО) | чтения книг/Excel |
| `scripts/` | CLI, единственный путь к Excel и шаблонам PQ | бизнес-правил в обход `core/` |
| `PQ/` | шаблоны и запросы `.pq` (стенд заморожен) | генерации данных на Python |
| `tests/` | проверки поведения | доступа к рабочим БД и книгам (только tmp) |
| `РД/`, `data/` | документы, БД, книги (вне git; `data/reference.db` — в git) | кода |

## 4. Точка входа и скрипты

- Окно: `python main.py` (из venv `%TEMP%\workai_venv`).
- Консольный разбор папки: `python main.py ВОР --db data/app.db` → логика в `scripts/process_folder.py` (`main.py:1-8`).
- Excel и Power Query — только через `scripts/`: команды и параметры в `scripts/README.md`. Частые: `pq_refresh_check.ps1`, `pq_eval.ps1`, `pq_sync.py export/import`, `run_kit_check.py`, `verify_kits.py`, `golden_collect.py`, `compare_allocation.py`.

## 5. Команды тестов

- Полный прогон (~2,5–3 мин): `$env:PYTHONUTF8=1; & $env:TEMP\workai_venv\Scripts\python.exe -m pytest -q`; без venv — системный Python 3.11, те же команды.
- Один файл: тот же вызов с `tests/test_kzh.py`.
- Правки только в `ui/`: `node --check ui/js/app.js` и `tests/test_ui_contract.py` (секунды), полный прогон не нужен.
- Когда какой прогон — `tests/README.md` §«Какой прогон когда». Baseline 06.12 (после этапов 5–8): 915 passed, 3 skipped, 2 failed (известные `test_golden`); покрытие `core/`+`api/` 89 %; пропуски и пробелы — `docs/testing_baseline.md`.

## 6. Область задачи → модуль → тест → детали

| Область | Модуль | Основной тест | Детали |
|---|---|---|---|
| DOCX, шапки, продолжение таблиц | `core/parsers/docx_parser.py`, `header_profiles.py` | `test_docx_parser.py`, `test_header_profiles.py` | `docs/header_roles.md` |
| Штамп, номер и дата изменения | `core/parsers/stamp_parser.py`, `filename_dates.py`, `doc_codes.py` | `test_stamp_parser.py`, `test_stamp_dates.py` | `docs/header_roles.md` |
| Тип документа | `core/doc_types.py`, `core/type_probe.py` | `test_doc_types.py`, `test_type_probe.py` | — |
| БД, схема, комплекты | `core/database.py`, `core/documents_store.py`, `core/kits.py` | `test_schemas_db.py`, `test_kits.py` | `docs/ARCHITECTURE.md` |
| Импорт документа в БД | `core/documents_import.py`, `core/doc_converter.py` | `test_store_tables.py`, `test_doc_converter.py` | `docs/rework.md` |
| Книги отчётов, сводная, объединённые | `core/kit_report.py`, `core/pivot.py`, `core/report_merge.py`, `core/workbook.py` | `test_kit_report.py`, `test_pivot.py`, `test_merge_reports.py` | `docs/rework_plan.md` |
| ВОР+СО, распределение СО, паритет PQ | `core/so_allocation.py`, `core/name_link.py`, `core/pq_model/*` | `test_so_allocation.py`, `test_pq_model.py`, `test_sheets.py` | `docs/vor_so.md`, `docs/pq_parity.md` |
| КЖ | `core/kzh.py` | `test_kzh.py` | `docs/kzh.md` |
| КЖ+СО | `core/cable_link.py`, `core/cable_docs.py` | `test_cable_link.py` | `docs/kzh.md` |
| КЖ-ПОМ, трассы, этап | `core/rooms_book.py`, `core/route_rooms.py`, `core/etap.py` | `test_route_rooms.py`, `test_rooms_book.py`, `test_etap.py` | `docs/rooms.md` |
| СВОР (консоль, в GUI не включён) | `core/svor.py`, `core/svor_link.py`, `core/svor_chain.py` | `test_svor_link.py`, `test_svor_chain.py` | `docs/backlog.md` |
| Окно и API | `api/webview_api.py`, `api/controller.py`, `ui/js/app.js` | `test_controller.py`, `test_webview_api.py`, `test_ui_contract.py`, `test_controller_edits.py`, `test_webview_api_dialogs.py` | `docs/ARCHITECTURE.md` |
| Настройки | `core/config.py` | `test_config.py`, `test_settings_layers.py` | `settings.json` |
| AI-клиент | `core/ai_client.py` | `test_ai_client.py` | `docs/error_reasons.md` |
| Версии книг | `core/versions.py` | `test_versions.py` | `docs/ARCHITECTURE.md` |
| Шаблоны и запросы PQ | `core/query_builder.py`, `PQ/*` | `test_vor_so_template.py`, `test_query_builder.py` | `docs/pq_parity.md` |

## 7. Правила внесения изменений

1. Логика — в `core/`, тексты и вид — в `ui/`; JS не считает и не читает файлы.
2. Данные документа — только в БД (`document_tables`/`document_rows`); отчёт строится из БД, не из файлов.
3. Книги и запросы — только через `scripts/`; правка книги как zip (`core/workbook.py`) или `pq_sync.py`, не openpyxl и не свой COM.
4. При сверке таблиц эталон — вывод PQ; расхождение допустимо только с записью «прав PQ / прав Python».
5. Версии книг обязательны: `template_version = "python"` и `algorithm_version` по типу (`core/versions.py`: ВОР `3`, СО `5`, ВОР+СО `15`, КЖ `8`, КЖ+СО `10`, КЖ-ПОМ `4`). Меняются вместе с составом/данными книги.
6. Схема БД меняется пересборкой (`core/database.py`); справочник — отдельный `data/reference.db` (main), `app.db` подключён как схема `app`, SQL квалифицирован.
7. Сначала тест на текущее поведение, потом правка; после backend-правки — полный `pytest` перед коммитом.

## 8. Запрещённые области (только по отдельному «да»)

- `PQ/` — шаблоны и `.pq` (стенд заморожен, правка через `pq_sync.py`).
- `core/database.py` — схема и миграции (риск для рабочих БД).
- `core/pq_model/*` — имена колонок и порядок эталона (паритет с PQ).
- `ui/index.html`, `ui/js/app.js` — вид окна, подписи, порядок кнопок.
- `settings.json` — состав полей (пишется окном, конфликтует в git).
- Рабочие `data/app.db` и его бэкапы/копии (`data/backup/*.db`, `data/_pq_work/*.db`), книги `data/reports/**`, документы `РД/` — не править и не коммитить. Наоборот, `data/reference.db` (справочник) git отслеживает: после правок в окне «Помещения…» файл коммитится.
- Исторические документы и архивные результаты не удалять без проверки ссылок.

## 9. Правила коммитов

- Малые коммиты с одной проверяемой целью; сообщение по-русски в формате «Область: что сделано» (как в `git log`), для этапов ТЗ — с пометкой `(этап N REFACTORING_TZ)`.
- В коммит не попадают `data/` (кроме справочника `data/reference.db`), документные `*.db`, книги, ключи AI и временные файлы (`.gitignore`).
- Перед коммитом обновить `ASK.md` (состояние и одна сводка тестов, ≤8 000 знаков).
