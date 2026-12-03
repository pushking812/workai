# ASK.md — заметки проекта workai

## Правила работы
- Правила — в `.clinerules`; здесь решения и статус (<12 000 знаков). Ответ — «Итог: …».

## Проект
- БД строительных документов (ВОР, СО, СВОР, КЖ): Python, SQLite `data/app.db`, GUI PyWebView (`ui/` → `api/webview_api.py` → `api/controller.py`); ТЗ — `ТЗ на переработку workai.md`.
- План — `docs/rework.md`, `docs/rework_plan.md`: сделаны 1–8, 10, 11; этап 9 — КЖ сделан, СВОР отложен (01.12).
- Эталоны docx — `РД/`; данные документа — только в БД (`document_tables`/`document_rows`), CSV убран; отложено `apply_mapping`, СВОР, этапы 5–6 ТЗ.

## Настройки
- **Два слоя:** `settings.json` в корне (git: `root`, `kits`, типы, алиасы, флаги, `ui.sort`/`ui.expanded`); `%APPDATA%\workai\state.json` (`WORKAI_STATE_DIR`): `ai_api_key`, `deepseek_api_key`, `viewer_geometry`.
- **AI (01.12):** `core/ai_client.py` — провайдеры `ask` (Ask API, принимает файлы) и `deepseek` (OpenAI-совместимый: `ai_base_url`, `ai_model`, `ai_reasoning`); ключи `ASK_API_KEY`/`DEEPSEEK_API_KEY`; у DeepSeek API только `deepseek-flash`/`deepseek-v4-pro` (Cline CLI реально шлёт `deepseek-flash`, «V4.1 Flash 1017» — подпись каталога, `…-1017` даёт 400); помещения зовут `ask_api`.
- **Словарь — `dictionary.json` (git, 30.11):** 29 имён / 89 синонимов вместо таблиц БД; `core/header_dictionary.py` (файл, кэш по mtime, `removed`, `WORKAI_DICTIONARY`); из `core/database.py` убраны `seed_dictionary`/`migrate_synonyms_v*`.
- `root`/`directories` — относительно корня клона (`РД\…`), `load_config` отдаёт абсолютные. Риски: правки `settings.json`/`dictionary.json` на двух ПК конфликтуют; `ui.expanded` пишется в tracked-файл.

## Переработка
- **Код отчётов:** стенд — `core/query_builder.py` + `PQ/` + `data/queries`; продукт — `core/kit_report.py`; общее — `core/kit_rows.py`, `core/report_book.py`, `core/pivot.py`, `report_merge.py`; паритет — `docs/pq_parity.md`.
- **Книги:** `data/reports/kits/<шифр>_Изм<N>_<дата>/<тип>_<штамп>.xlsx`; листы `Метаданные | Данные | Сводная | Ошибки` (+листы диагностики у ВОР+СО); `Метаданные.Документ` — `files.path`; объединённые — `data/reports/_merged/<тип>_<штамп>.xlsx` (+`Источник`; у `КЖ+СО` — `Итоговая`).
- **`Ошибки` объединённых книг (01.12):** шапка книги комплекта типа + `Источник`; ВОР/СО — замечания документов, КЖ — + повторы обозначений, `ВОР+СО` — 12 колонок `sheets.ERROR_COLUMNS`, `КЖ+СО` — `cable_link.error_rows`; пусто — шапка + «Замечаний нет».
- **Сводная:** уровни по `Раздел` (`summaryBelow=false`), «Итог по разделу …»/«Общий итог»; порядок и `Пункт` — как в документе; шапки: ВОР/СО `Пункт | Названия строк | Сумма…`, КЖ `Названия строк | Длина, м | Строк`, `КЖ+СО` — КЖ/СО/разница/пар; комплект СО («… в составе:») — уровень с объёмом, пункты ниже, без итога.
- **КЖ:** `core/kzh.py`; подколонки трассы клеятся ` / ` (`join_roles`), раздел тянется вниз; сводная — раздел → тип кабеля → марка и жильность; позиции — `core/parsers/cable_positions.py`, `Код позиции` (`#2`, `#3`), повторы — на `Ошибки`; продолжение без шапки берёт `keep`/`hierarchical`.
- **`КЖ+СО`:** `core/cable_link.py` (плоская связь, пары, `SHEETS`, `LINK_COLUMNS`; ключ — вся марка без сечения, HF ≠ FRHF; пустое «Тип…» — `mark_from_name`); листы `Метаданные | Данные | Итоговая | Сводная | Пересечение | Только_в_СО | Только_в_КЖ | Ошибки`; `Данные` — строка КЖ × строка СО (`СО_*`, `Статус | Режим | КлючСО`); в. 7 (03.12): бухты/упаковки СО → метры по «(500 м)» из наименования (`so_meters`), без сечения, марка из `КодПродукции`, режим связи «марка»; в. 8: патч-корд КЖ без пары — статус «патч-корд, шт.» (не «только в КЖ», не на `Ошибки`).
- **БД v12:** `kits` (`UNIQUE(code, revision, folder)`, `kit_date` — мода дат штампов), `document_tables`, `document_rows`, `reports`, `report_sources`, `links`, `resolutions`, `files.kit_id`; статусы `SAVED/PROCESSED/PROCESSING/ERROR/HIDDEN`; «Сохранить» → `documents_import.store_document`; `▦` — `core/document_report.py`; схему меняем пересборкой БД.
- **Окно:** шифр → `Изм.N` → `Комплект от <дата>` → `Документы` + `Отчеты`; «Сформировать отчеты» — сохранение → книги → БД → `PROCESSED` (готовые пропускаются); force: `build_reports(force=True)` + автоочистка либо `process_selected(force=True)`.
- **Комплект = папка:** ключ — шифр + номер изменения из пути + папка; дата комплекта — мода дат изменения документов папки (при равенстве — поздняя); `documents_store.refresh_kit_date(s)`.
- **Готовность:** `template_version = "python"`, `algorithm_version` из `versions.ALGORITHM_VERSIONS` (ВОР/СО `3`, КЖ `8`, `ВОР+СО` `4`, `КЖ+СО` `8`); `drop_stale_reports` (`chk-drop-stale`); тесты пишут книги в tmp.
- **Подсказка пары по марке (03.12, `ВОР+СО` в. 4):** на `Ошибки` у «нет ссылки на СО» в `Пояснение` — «Возможная пара в СО по марке и сечению: п. N …» (`name_link.mark_hints`, `sheets._no_so`); связи и суммы не меняются; правило только в Python, в `.pq` его нет.
- **Ссылки ВОР:** `core/pq_model/references.py` — спецификация по «.СО» и короткой «.С» (`spec_position`), зеркало `.pq`; меняются `NППРДСО`/`ЛистыРД`, данные не пересохраняются.
- **Прочее:** `header_roles`/`column_rules`; «Типы документов…» → `core/type_probe.py`.

## Power Query
- Шаблоны `PQ/…` (`.xlsx` в `.gitignore`), запросы `.pq` рядом; правка — zip и `pq_sync.py import/export`; источник данных — лист `ДанныеДокументов`, пустая строка 2 обязательна (`test_data_sheet`).
- Excel 2016: нет `Text.Middle`/`BeforeDelimiter`/`BetweenDelimiters`/`Text.Start`/`Table.Schema`, `Csv.Document` с `QuoteStyle`, 5-арг. `Table.AddIndexColumn`; ВОР+СО читает `ФайлBinary` из книг ВОР и СО (сначала обновить их); ключи — `docs/vor_so.md`, `core/so_allocation.py`, `core/name_link.py`.
- Стенд: `pq_eval.ps1`/`dump_stand.ps1` — только относительные `-Out`/`-Stand`; пересохранение шаблона стирает стиль даты строки 2.
- **Решение 01.12: стенд заморожен, ремонт A сделан.** Продукт — Python (`core/kit_report.py`); догон (B) и полный паритет (C) не делаем. В шаблоны ВОР/СО добавлены `fnReadTable`/`fnSpecFromName`/`ДанныеДокументы`, лист `ДанныеДокументов`, `refreshOnLoad`; `шаблон ВОР+СО.xlsx` собран `make_vor_so_template.py`; `ФайлBinary` ВОР — 18 колонок. Было 770 passed, 3 failed.

## Штамп и разбор
- Штамп: `core/parsers/stamp_parser.py` (full/short/unknown); номер и дата изменения — из графы «Изм.», расхождения с именем файла — в `discrepancies`; типы — `core/doc_types.py`; `.doc` → `.docx` через Word.
- Шапки: `core/parsers/header_profiles.py` (`cable_basic/section/pipes`, `generic`): пустые колонки и колонки-группы отбрасываются по шапке; `merge_wrapped_names` клеит строку-перенос до `expand_ditto`; продолжение без шапки — `parse_table(..., like=первая)`.

## Помещения и просмотр
- «Помещения…»: `core/reference_store.py` (обмен `core/reference_exchange.py`), PDF-экспликации → `data/exports/Помещения.xlsx`, `docs/rooms.md`.
- `use_viewer` (выключен): `ui/viewer.html` + `core/preview.py` (1000×60, 400 тыс. знаков).

## Состояние тестов
- Полный прогон 01.12 (после AI-провайдеров): **784 passed, 10 skipped, 0 failed за 112 с** (`pytest -q --ignore=tests/test_rooms_to_excel.py`); `ruff` нет.
- **Проверки 01.12:** `ВОР+СО` АПТ Изм1 — 172 строки (88 с одной СО), Сводная 347; АПСЦ Изм1 — 157; `СО` СКД Изм1 — «Общий итог».

## Открытые задачи
- Активной задачи нет; пункты с пометкой «бэклог / не напоминать» сам не поднимаю.
- **Тесты стенда — закрыто 01.12:** порядок колонок `.pq` — отдельный тест; `test_vor_and_so_stored_date_type` → `skip` при типе `ФайлBinary[3]` ≠ 7 (тип пишет редактор PQ); `test_drop_data_model_keeps_queries` — синтетическая книга.
- **`КЖ+СО` в. 6 — закрыто 30.11:** 87 книг, `_merged/КЖ+СО_20261130_192746.xlsx` — 27 312 строк.
- **Замечания 30.11 по ЕСТ-ПМ-80825-Р — закрыто 01.12:** ссылки ВОР пишутся коротко `…-АПТ.С поз.N.` — добавлена короткая запись (`references.spec_position` + `.pq`), `ВОР+СО` даёт 172 строки (при одной СО — 88). АПСЦ/СКД Изм1: канонизация `'АП№ п/п'`→`NПП`, `'Кол-во ст. Р (Изм. 1)'`→`КолВо` не применилась при сохранении; документы 147/149/197 разобраны заново.
- **АПТ Изм1 — бэклог 01.12, не напоминать:** две редакции СО (16/17, данные идентичны) → 136 «дубль в СО», `СуммаСО` ×2; варианты A/B/C — `docs/backlog.md`.
- **БД пересобрана 30.11:** 236 файлов `PROCESSED`, 99 комплектов; `kits` — `UNIQUE(code, revision, folder)`.
- **Отложено:** `assign_positions` без `Документ` не заполняет код; `make_reconcile` читает старые книги PQ; **СВОР — бэклог 01.12, не напоминать.**
- **Golden 29.11:** `РД/_golden/20261129_011057` (комплект 142, схема v10); 11 док КЖ — 2 911 строк.

## Рабочая копия
- Коммиты: `b9c0942` (память), `1321264` (словарь), `da8cb9f` (статусы `КЖ+СО`); остальное 29.11 — в `git log`. `data/` вне git; `settings.json` перезаписывает окно (`ui.expanded`).
- 01.12 `0e7e9cd`: ссылки «.С» (`references.py` + оба `.pq`), ремонт стенда PQ (шаблоны ВОР/СО/ВОР+СО, `make_vor_so_template.py`), `docs/pq_parity.md`, +3 теста; `.pq` синхронизированы в шаблон ВОР (`pq_sync.py import`, `.xlsx` вне git); `TEMPLATE_VERSION` не поднимали — иначе разойдётся эталон `РД/_golden`.
- 01.12 `a208f0b`: тесты стенда закрыты (`test_template_dates.py`, `test_pivot.py`), `docs/backlog.md` (СВОР С0–С5, АПТ Изм1), `docs/pq_parity.md`; прогон 773 passed, 10 skipped.
- 01.12 `77970d0`: `Ошибки` объединённых книг по типу (`report_merge`, `cable_link`), +4 теста; 777 passed.
- 01.12 (не закоммичено): AI-провайдеры — `core/ai_client.py` (`ask` + `deepseek` через OpenAI-совместимый `/chat/completions`, `reasoning_effort`), `core/config.py` (`ai_provider`, `ai_base_url`, `ai_reasoning`, `deepseek_api_key` в машинном слое), `settings.json` — `deepseek`/`deepseek-flash`/`medium` (то же, что реально исполняет Cline CLI); ключ DeepSeek из Cline CLI перенесён в `state.json`; помещения зовут `ask_api` (PDF); +7 тестов, 784 passed.


