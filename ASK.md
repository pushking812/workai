# ASK.md — заметки проекта workai

## Правила работы
- Правила — в `.clinerules`; здесь проектные решения и статус (<12 000 знаков). Ответ заканчивать «Итог: …».

## Проект
- Структурирование БД строительных документов (ВОР, СО, СВОР, КЖ): Python, SQLite `data/app.db`, GUI на PyWebView (`ui/` → `api/webview_api.py` → `api/controller.py`).
- ТЗ: `ТЗ на db gui *.md`, `ТЗ на переработку workai.md`; план — `docs/rework.md`, `docs/rework_plan.md` (сделаны 1–8, 10, 11; этап 9 — КЖ).
- Эталонные docx — в `РД/`; данные документа — только в БД (`document_tables`/`document_rows`), CSV убран. Отложено: `apply_mapping`, СВОР, этапы 5–6 старого ТЗ.

## Настройки (29.11, словарь 30.11)
- **Два слоя:** `settings.json` в корне — в git (`root`, `kits`, типы, алиасы, флаги, `ui.sort`/`ui.expanded`); `%APPDATA%\workai\state.json` (`WORKAI_STATE_DIR`) — `ai_api_key`, `viewer_geometry`.
- **Словарь заголовков — `dictionary.json` в корне (в git, 30.11):** синонимы и игнор вместо таблиц `header_synonyms`/`user_roles`/`ignored_headers`/`synonym_raw`. `core/header_dictionary.py` — файл + кэш по mtime (`WORKAI_DICTIONARY` переопределяет путь); базовый набор из `core.database` дополняет файл при загрузке, удалённые ключи копятся в `removed` и не возвращаются; пересборка `data/app.db` словарь не трогает.
- `root`/`directories` пишутся относительно корня клона (`РД\…`), наружу `load_config` отдаёт абсолютные; миграция `data/config.json` — разовая. Риски: параллельные правки `settings.json`/`dictionary.json` на двух ПК конфликтуют; `ui.expanded` меняет tracked-файл при клике.

## Переработка
- **Код отчётов:** стенд — `core/query_builder.py` + `PQ/` + `data/queries`; продукт — `core/kit_report.py`; общее — `core/kit_rows.py` (группы, версии, `SUPPORTED_TYPES`), `core/report_book.py` (листы, шапка, ru_RU), `core/pivot.py`, `report_merge.py`. Паритет с PQ — `docs/pq_parity.md`.
- **Книги:** `data/reports/kits/<шифр>_Изм<N>_<дата>/<тип>_<штамп>.xlsx`; листы `Метаданные | Данные | Сводная | Ошибки` (+ `Пересечение | Только_в_СО | Только_в_ВОР` у ВОР+СО); `Метаданные.Документ` — `files.path`; объединённые — `data/reports/_merged/<тип>_<штамп>.xlsx`, 4 листа + `Источник`, у `КЖ+СО` ещё `Итоговая | Пересечение | Только_в_СО | Только_в_КЖ`.
- **Сводная:** уровни по пути `Раздел` (`summaryBelow=false`), «Итог по разделу …»/«Общий итог», `STYLE_PLAN`; порядок — как в документе, номер — `Пункт`; шапки ВОР/СО `Пункт | Названия строк | Сумма…`, КЖ `Названия строк | Длина, м | Строк`, `КЖ+СО … | КЖ, м | СО, м | Разница, м | Пар`; комплект СО («… в составе:») — уровень с объёмом, пункты ниже, без итога.
- **КЖ:** `core/kzh.py`, `KZH_SYNONYMS`, `KZH_DROPPED` (только БД и `▦`); подколонки трассы склеиваются ` / ` (`join_roles`), раздел тянется вниз по всем колонкам; сводная — раздел → тип кабеля → марка и жильность; позиции — `core/parsers/cable_positions.py`, `Код позиции` (`#2`, `#3`) в книгах КЖ и `КЖ+СО`, повторы обозначений — на `Ошибки`; продолжение журнала без шапки получает `keep`/`hierarchical` первой; `docs/kzh.md`.
- **`КЖ+СО`:** `core/cable_link.py` (плоская связь, пары, `SHEETS`, `LINK_COLUMNS`; ключ марки — вся марка без сечения, `normalize_mark` HF ≠ FRHF; пустое «Тип…» — `mark_from_name`); листы `Метаданные | Данные | Итоговая | Сводная | Пересечение | Только_в_СО | Только_в_КЖ | Ошибки`; `Данные` — строка КЖ × строка СО (`СО_*`, `Статус | Режим | КлючСО`); статусы: `объёмы совпали | в КЖ больше | в СО больше | марка отличается | только в КЖ | только в СО`; `algorithm_version` `КЖ+СО` = 6.
- **БД v12:** `kits` (`UNIQUE(code, revision, folder)`; `kit_date` — мода дат штампов папки), `document_tables`, `document_rows`, `reports`, `report_sources`, `links`, `resolutions`, `files.kit_id`; статусы `SAVED/PROCESSED/PROCESSING/ERROR/HIDDEN`; «Сохранить» → `documents_import.store_document`; `▦` — `core/document_report.py`; кэш `data/converted` (`prune_cache`). Смену схемы переносим пересборкой БД: `CREATE TABLE IF NOT EXISTS` старую таблицу не пересоздаёт, поэтому ключ `kits` на старых БД виден по `sqlite_master`.
- **Окно:** шифр → `Изм.N` → `Комплект от <дата>` → `Документы` + `Отчеты`; удаление «только отчёт»/«с данными»; «Сформировать отчеты» — сохранение → книги → БД → `PROCESSED` (готовые и СВОР пропускаются); `btn-kit` запрещён (`test_ui_contract`), локаль `ru_RU`; «ⓘ» у версии в нескольких файлах; форсирование (`config.force_update`): `build_reports(force=True)` + автоочистка либо `process_selected(force=True)` → `SAVED`.
- **Комплект = папка (29.11):** ключ — шифр + номер изменения из пути + папка; дата документа в ключ не входит, дата комплекта — мода дат изменения документов папки (при равенстве — поздняя). `documents_store.refresh_kit_date(s)`, `kit_rows.collect_groups` (`version_rows`/`ДатаИзм` — дата комплекта).
- **Готовность:** `template_version = "python"`, `algorithm_version` из `versions.ALGORITHM_VERSIONS` (ВОР/СО `3`, КЖ `8`, `ВОР+СО` `3`, `КЖ+СО` `6`) — книга прежней версии пересобирается; `drop_stale_reports` (`chk-drop-stale`); тесты пишут книги только в tmp (`tests/conftest.py`).
- **Прочее:** `header_roles`/`column_rules` (`docs/header_roles.md`), `core/transformer/fuzzy_matcher.py` берёт словарь из файла (без `connection`); «Типы документов…» → `core/type_probe.py`; Excel: `ExternalData_N` сверяется с `ref` (`0x800A03EC`).

## Power Query
- Шаблоны `PQ/…` (`.xlsx` в `.gitignore`), запросы `.pq` рядом; правка книг — zip и `pq_sync.py import/export`.
- `ДанныеДокументов` — источник запросов вместо CSV (`scripts/make_data_sheet.py`); пустая строка 2 обязательна (`0x800A03EC`, `test_data_sheet`).
- Excel 2016: нет `Text.Middle`/`BeforeDelimiter`/`BetweenDelimiters`/`Text.Start`/`Table.Schema`, `Csv.Document` с `QuoteStyle`, 5-арг. `Table.AddIndexColumn`; ВОР+СО читает `ФайлBinary` из книг ВОР и СО (сначала обновить ВОР и СО, включить «игнорировать уровни конфиденциальности»); ключи и режимы — `docs/vor_so.md`, эталоны `core/so_allocation.py`, `core/name_link.py`.
- Стенд: `pq_eval.ps1`/`dump_stand.ps1` — только относительные `-Out`/`-Stand` (COM иногда `0x800A03EC`); пересохранение шаблона стирает стиль даты строки 2 у `Пересечение`/`Только_*` (`test_template_dates`); сверка итогов — `scripts/make_reconcile.py`.

## Штамп и разбор
- Штамп: `core/parsers/stamp_parser.py` (full/short/unknown); номер и дата изменения — из графы «Изм.», расхождения с именем файла — в `discrepancies`. Типы — `core/doc_types.py` (`С`→`СО`, «Кабельный журнал»→`КЖ`); `.doc` → `.docx` через Word.
- Шапки: `core/parsers/header_profiles.py` (профили `cable_basic/section/pipes`, `generic`): «Проложен», пустые колонки и колонки-группы отбрасываются по шапке. `merge_wrapped_names` клеит строку-перенос вместе со свободными колонками до `expand_ditto`; вложенные таблицы — `flatten_nested_tables`, `wrap_line_breaks`; продолжение без шапки — `parse_table(..., like=первая)` берёт `all_headers`/`keep`/`hierarchical`; автонумерация — `scripts/docx_fix_numbering.py`; поиск — `core/search/` (`docs/stage*.md`).
- Правки 25–29.11: `clean_cell_text`, `merge_wrapped_names`, `drop_itemless_rows`, `move_position_text`, `_split_name_number`, `stage_codes` наследуются; `core.preview` рисует вложенную таблицу.

## Помещения и просмотр
- «Помещения…»: `core/reference_store.py` (обмен `core/reference_exchange.py`), PDF-экспликации → `data/exports/Помещения.xlsx`, `docs/rooms.md`.
- `use_viewer` (выключен): документ, `▦` и отчёт в `ui/viewer.html` (`core/preview.py`, лимиты 1000×60 и 400 тыс. знаков); вложенная таблица ячейки — `_cell_html`.

## Состояние тестов
- Полный прогон 30.11 (словарь в `dictionary.json`): **744 passed, 21 failed, 14 skipped за 34 с** (`pytest -q --ignore=tests/test_rooms_to_excel.py`; без `--ignore` нет `pdfplumber`). Все 21 падения — шаблоны PQ в этой копии (`test_query_builder` 5, `test_header_decisions` 2, `test_ready_books` 3, `test_so_template` 2, `test_vor_so_build` 3, `test_vor_so_errors_sheet` 2, `test_spec_in_name` 1, `test_template_dates` 2, `test_query_kits` 1); нужен `scripts/set_template_version.py` и пересохранение шаблонов. `ruff` не установлен.
- 30.11 точечно зелёные: `test_dictionary_file` (7), `test_header_synonyms`, `test_synonyms_v4…v12`, `test_exact_match`, `test_fuzzy_match`, `test_kzh` (27), `test_header_roles`, `test_store_tables`, `test_merge_reports`+`test_report_sections` (22), `test_documents_store`, `test_migrate_v9`, `test_ui_contract`, `test_webview_api`.
- 29.11 эталон (до пересборки БД): 765 passed / 3 skipped за 5:23; `verify_kits` 356/**1**, `check_merged` 5/0.
- Запуск — `python -m pytest -q tests/…`; тесты СДС/КЖ читают `РД/`, книги пишут только в tmp.

## Открытые задачи
- **БД пересобрана 30.11:** пользователь удалил `data/app.db` и прогнал поиск — 236 файлов, 99 комплектов, `kits` с ключом `UNIQUE(code, revision, folder)`; прежняя ошибка `UNIQUE constraint failed: kits.code, kits.revision, kits.kit_date` была из-за старой таблицы `kits` (БД до v11, миграции нет). Книги в `data/reports` (1713 `.xlsx`) в новой БД не отражены — при необходимости «Сформировать отчеты» + `python -m scripts.merge_all_reports`.
- **Эталоны 29.11:** 233 файла `PROCESSED`, 98 комплектов, 239 таблиц, 28 340 строк, 356 книг (СО 98, КЖ 86 — версия 8, `КЖ+СО` 86, ВОР/`ВОР+СО` по 43), `КЖ-СО` 90; пересборка 79 КЖ — 309 книг, `verify_kits` 356/**1** (пустой `Данные` у `ВОР+СО` АПТ Изм1). Запуск объединённых — `python -m scripts.merge_all_reports [--type] [--code] [--dry-run]` (в БД не пишет).
- **Статусы `КЖ+СО` (30.11):** закрыто — формулировки C, версия 6; книги не пересобраны: пользователю «Сформировать отчеты», затем `scripts.merge_all_reports --type КЖ+СО`, проверка `verify_kits`/`check_merged`.
- **Дальний бэклог:** АПТ Изм1 — две редакции СО (rev5.2/rev5.2.1): скрыть лишнюю и пересобрать книги.
- **Отложено:** объединённые книги пишут на `Ошибки` только `document_errors` (повторы обозначений КЖ — только в книгах комплектов); `make_reconcile`/`reconcile_totals` читают старые книги PQ; `assign_positions` при ролях «в книгу» без `Документ` не заполняет код.
- **Golden 29.11:** `РД/_golden/20261129_011057` (стенд, комплект 142, схема v10), `test_golden` 3 passed; пересохранение 11 док КЖ — 2 911 строк, `dropped` 41, бэкап `app_20261129_before_reparse11.db`.

## Рабочая копия
- В `origin/main` 29.11: `295dd4b`, `35da697`; объединённые книги — `2cfabaa`; подколонки трассы — `21773f9`; пересохранение 11 док — `b5fc4e3`; `0990c90` (массовые пересборки — по указанию); связь КЖ–СО и «комплект = папка» — `ed78dad`, `24ef9f6`; настройки — `9020f5f`. `data/` вне git; `settings.json` перезаписывает окно (`ui.expanded`).
- **Словарь в файле (30.11, не закоммичено):** `dictionary.json` (29 имён / 89 синонимов, включая восстановленные `апnпп→NПП`, `колвостризм1→КолВо`), `core/header_dictionary.py` (файл, кэш, `removed`), `fuzzy_matcher.py`/`documents_import.py` (без `connection`), `header_roles.py`, `query_builder.py`, `api/controller.py`, `core/database.py` (убраны `header_synonyms`, `add_synonym`, `seed_dictionary`, `get_canonical_for_synonym`, `migrate_synonyms_v*`, `SYNONYMS_*`), `scripts/probe_headers.py`, 12 тестовых файлов, `docs/header_roles.md`, `docs/kzh.md`, `docs/rework_plan.md`; также не закоммичены статусы `КЖ+СО` (`cable_link`, `kit_report`, `versions`, `docs/kzh.md`, 4 теста).
