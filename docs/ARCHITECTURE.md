# Архитектура workai: слои, модули, границы

Карта для правок: где искать код задачи, что чем можно менять и какие границы нельзя пересекать. Детали подсистем — в профильных документах (см. конец файла).

## Слои и поток данных

```
ui/index.html + ui/js/app.js        окно (PyWebView), без бизнес-логики
        │  api().X()
        ▼
api/webview_api.py                  мост JS → Python: тонкие обёртки, без логики
        ▼
api/controller.py                   сценарии окна: комплекты, отчёты, очередь, настройки
        ▼
core/*                              алгоритмы: разбор, БД, книги, связи
        ▼
data/app.db (SQLite) + data/reference.db      книги: data/reports/**
```

Рядом: `scripts/*` — CLI и единственный путь к Excel/Power Query; `main.py` — точка входа (окно или `scripts/process_folder.py`).

## Каталоги

| Каталог | Ответственность | Чего там быть не должно |
|---|---|---|
| `ui/` | разметка, стили, JS-вызовы API | расчётов, работы с БД и книгами |
| `api/` | мост и сценарии окна | алгоритмов разбора и сборки книг |
| `core/` | алгоритмы и доступ к данным | путей к UI, состояния окна |
| `core/parsers/` | DOCX, шапки, штамп, нумерация | работы с БД |
| `core/pq_model/` | Python-эталон таблиц PQ | чтения книг/Excel |
| `scripts/` | CLI, Excel и шаблоны PQ | бизнес-правил в обход `core/` |
| `PQ/` | шаблоны и запросы `.pq` (стенд заморожен) | генерации данных на Python |
| `tests/` | проверки поведения | доступа к рабочим БД и книгам (tmp) |
| `РД/`, `data/` | документы, БД, книги (вне git) | кода |

## Модули по слоям

**Окно и сценарии.** `api/webview_api.py` (мост), `api/controller.py` (сценарии: «Сформировать отчеты», «Объединить отчеты», очередь, настройки), `api/viewer.py` + `core/preview.py` (просмотр docx/xlsx, флаг `use_viewer` выключен).

**Разбор документа.** `core/parsers/docx_parser.py` (таблицы, шапка), `header_profiles.py` (профили шапок, отбрасывание колонок), `stamp_parser.py` (таблица штампа), `doc_codes.py` (шифр документа), `filename_dates.py` (даты и номер изменения из имени файла), `text.py` (очистка текста ячейки), `numbering_fix.py` (автонумерация Word на копии), `cable_positions.py` (позиции в строке КЖ), `cells.py` (признаки ячеек); `core/doc_converter.py` (`.doc` → `.docx` через Word), `core/doc_types.py` (реестр типов), `core/documents_import.py` (разбор → БД).

**Хранение.** `core/database.py` (схема и подключение), `core/documents_store.py` (данные документа, отчёты, связи), `core/reference_store.py` (справочник помещений), `core/reference_exchange.py` (обмен xlsx), `core/reference.py` (старый справочник `spravochniki.xlsx`), `core/kits.py`, `core/statuses.py`, `core/hasher.py`.

**Книги отчётов.** `core/kit_rows.py` (строки и имена книг), `core/kit_report.py` (сборка по типам), `core/report_book.py` (листы `Метаданные`/`Данные`/`Ошибки`), `core/report_merge.py` (объединённые), `core/pivot.py` (сводная без Excel), `core/workbook.py` (правка книги как zip), `core/versions.py` (версии алгоритмов и шаблона), `core/query_builder.py` (стенд PQ, книги шаблонов).

**Подсистемы книг.** `core/kzh.py` (КЖ), `core/cable_link.py` (+`core/cable_docs.py`) — КЖ+СО, `core/rooms_book.py` — КЖ-ПОМ, `core/so_allocation.py` + `core/name_link.py` + `core/pq_model/*` — ВОР+СО и паритет с PQ.

**Справочник и трассы.** `core/route_rooms.py` (помещения в тексте трассы, алиасы), `core/etap.py` (этап из шифра), `core/rooms_pdf.py` + `core/rooms_ai.py` (PDF-экспликации), `core/type_probe.py`.

**Поиск и очереди.** `core/search/scanner.py`, `manager.py`, `registrar.py`, `tasks.py`; `core/ai_client.py` (Ask API и DeepSeek), `core/config.py` (настройки), `core/header_dictionary.py`/`header_roles.py`/`column_rules.py` (роли столбцов), `core/numbers.py`, `core/exports.py`.

**СВОР (консольный, в GUI не включён).** `core/svor.py`, `core/svor_link.py`, `core/svor_chain.py`, отчёт `scripts/make_links_report.py`.

## Внешние зависимости

`pywebview` (окно), `openpyxl`, `python-docx` + `docx2python` + `lxml` (разбор), `rapidfuzz` (сопоставление), `pywin32` (COM: Word для `.doc`, Excel для пересчёта книг), `pdfplumber` и RapidOCR — для PDF-экспликаций (в окружении и `requirements.txt` отсутствуют).

## Границы, которые нельзя пересекать

1. **Данные документа — только в БД** (`document_tables`/`document_rows`), CSV убран. Отчёт строится из БД, а не из файлов.
2. **Книги и запросы — только через `scripts/`**: правка книг как zip (`core/workbook.py`) или `scripts/pq_sync.py`; openpyxl и свой COM-код для книг с запросами не используются.
3. **Стенд Power Query заморожен.** При сверке таблиц эталон — вывод PQ; расхождение фиксируется записью «прав PQ / прав Python».
4. **Версии книг обязательны:** `template_version = "python"` и `algorithm_version` по типу; меняются в `core/versions.py` вместе с составом/данными книги, иначе готовые книги считаются устаревшими.
5. **Схема БД меняется пересборкой** (`core/database.py`): миграций нет, `init_db` отклоняет файл чужой схемы по `PRAGMA user_version` и просит пересобрать; справочник — отдельный файл `data/reference.db` (main), `app.db` подключён как схема `app`; SQL квалифицирован.
6. **Логика — в `core/`, тексты и вид — в `ui/`**; JS не считает и не читает файлы.
7. **Маршруты и лимиты памяти** — `.clinerules`, `ASK.md` (≤8 000 знаков).

## Что менять только по отдельному решению

- `PQ/` — шаблоны и `.pq` (стенд заморожен, правка через `pq_sync.py`).
- `core/database.py` — схема и версия (`init_db`), риск для рабочих БД.
- `core/pq_model/*` — имена колонок и порядок эталона (паритет с PQ).
- `ui/index.html` + `ui/js/app.js` — вид окна и тексты (проверка `tests/test_ui_contract.py`).
- `settings.json` — состав полей (пишется окном, конфликтует в git).

## Где детали

`docs/rework.md`, `docs/rework_plan.md` — план переработки; `docs/backlog.md` — открытые задачи и решения; `docs/rooms.md`, `docs/kzh.md`, `docs/vor_so.md`, `docs/pq_parity.md`, `docs/error_reasons.md`, `docs/header_roles.md` — подсистемы; `tests/README.md` и `docs/testing_baseline.md` — тесты и покрытие; `scripts/README.md` — команды скриптов.

## Известные ограничения

- PDF-экспликации (`core/rooms_pdf.py`) практически без покрытия: `pdfplumber`/OCR не установлены (решение 06.12 — в бэклог, не актуально).
- Golden: `test_golden_compare` работает на эталоне из продуктовых книг `data/reports/kits` (06.12, 12 passed). `test_golden` сверяет **query-книги** стенда (`СписокВОР`…, `scripts/run_kit_check.py build`) — для него нужен отдельный эталон; старый `20261129_011057` устарел по версиям (`docs/backlog.md`).
- У `scripts/make_reconcile.py` и `reconcile_to_xlsx.py` тестов нет; DAX-меры и GUI проверяются вручную.
- Мёртвые таблицы старой схемы (`header_synonyms`, `ignored_headers`, `synonym_raw`, `user_roles`) удалены из рабочей `data/app.db` 06.12 (бэкап `data/backup/app_before_legacy_drop_20261206_135604.db`); `column_rules` — живая таблица, создаётся лениво и пуста, пока правила не менялись. Модуль-заготовка `apply_mapping` удалён в коммите `1321264`.
