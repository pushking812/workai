# ASK.md — заметки проекта workai

## Правила работы
- Правила — в `.clinerules`; здесь решения и статус (<12 000 знаков). Ответ — «Итог: …».

## Проект
- БД строительных документов (ВОР, СО, СВОР, КЖ): Python, SQLite `data/app.db`, GUI PyWebView (`ui/` → `api/webview_api.py` → `api/controller.py`); ТЗ — `ТЗ на переработку workai.md`.
- План — `docs/rework.md`, `docs/rework_plan.md`: сделаны 1–8, 10, 11; этап 9 — КЖ.
- Эталоны docx — `РД/`; данные документа — только в БД (`document_tables`/`document_rows`), CSV убран; отложено `apply_mapping`, СВОР, этапы 5–6 ТЗ.

## Настройки
- **Два слоя:** `settings.json` в корне (git: `root`, `kits`, типы, алиасы, флаги, `ui.sort`/`ui.expanded`); `%APPDATA%\workai\state.json` (`WORKAI_STATE_DIR`): `ai_api_key`, `viewer_geometry`.
- **Словарь — `dictionary.json` (git, 30.11):** 29 имён / 89 синонимов вместо таблиц БД; `core/header_dictionary.py` (файл, кэш по mtime, `removed`, `WORKAI_DICTIONARY`); из `core/database.py` убраны `seed_dictionary`/`migrate_synonyms_v*`.
- `root`/`directories` — относительно корня клона (`РД\…`), `load_config` отдаёт абсолютные. Риски: правки `settings.json`/`dictionary.json` на двух ПК конфликтуют; `ui.expanded` пишется в tracked-файл.

## Переработка
- **Код отчётов:** стенд — `core/query_builder.py` + `PQ/` + `data/queries`; продукт — `core/kit_report.py`; общее — `core/kit_rows.py`, `core/report_book.py`, `core/pivot.py`, `report_merge.py`; паритет — `docs/pq_parity.md`.
- **Книги:** `data/reports/kits/<шифр>_Изм<N>_<дата>/<тип>_<штамп>.xlsx`; листы `Метаданные | Данные | Сводная | Ошибки` (+листы диагностики у ВОР+СО); `Метаданные.Документ` — `files.path`; объединённые — `data/reports/_merged/<тип>_<штамп>.xlsx` (+`Источник`; у `КЖ+СО` — `Итоговая`).
- **Сводная:** уровни по `Раздел` (`summaryBelow=false`), «Итог по разделу …»/«Общий итог»; порядок и `Пункт` — как в документе; шапки: ВОР/СО `Пункт | Названия строк | Сумма…`, КЖ `Названия строк | Длина, м | Строк`, `КЖ+СО` — КЖ/СО/разница/пар; комплект СО («… в составе:») — уровень с объёмом, пункты ниже, без итога.
- **КЖ:** `core/kzh.py`; подколонки трассы клеятся ` / ` (`join_roles`), раздел тянется вниз; сводная — раздел → тип кабеля → марка и жильность; позиции — `core/parsers/cable_positions.py`, `Код позиции` (`#2`, `#3`), повторы — на `Ошибки`; продолжение без шапки берёт `keep`/`hierarchical`.
- **`КЖ+СО`:** `core/cable_link.py` (плоская связь, пары, `SHEETS`, `LINK_COLUMNS`; ключ — вся марка без сечения, HF ≠ FRHF; пустое «Тип…» — `mark_from_name`); листы `Метаданные | Данные | Итоговая | Сводная | Пересечение | Только_в_СО | Только_в_КЖ | Ошибки`; `Данные` — строка КЖ × строка СО (`СО_*`, `Статус | Режим | КлючСО`); статусы «совпало / больше в КЖ / больше в СО / марка отличается / только в одной»; в. 6.
- **БД v12:** `kits` (`UNIQUE(code, revision, folder)`, `kit_date` — мода дат штампов), `document_tables`, `document_rows`, `reports`, `report_sources`, `links`, `resolutions`, `files.kit_id`; статусы `SAVED/PROCESSED/PROCESSING/ERROR/HIDDEN`; «Сохранить» → `documents_import.store_document`; `▦` — `core/document_report.py`; схему меняем пересборкой БД.
- **Окно:** шифр → `Изм.N` → `Комплект от <дата>` → `Документы` + `Отчеты`; «Сформировать отчеты» — сохранение → книги → БД → `PROCESSED` (готовые пропускаются); force: `build_reports(force=True)` + автоочистка либо `process_selected(force=True)`.
- **Комплект = папка:** ключ — шифр + номер изменения из пути + папка; дата комплекта — мода дат изменения документов папки (при равенстве — поздняя); `documents_store.refresh_kit_date(s)`.
- **Готовность:** `template_version = "python"`, `algorithm_version` из `versions.ALGORITHM_VERSIONS` (ВОР/СО `3`, КЖ `8`, `ВОР+СО` `3`, `КЖ+СО` `6`); `drop_stale_reports` (`chk-drop-stale`); тесты пишут книги в tmp.
- **Ссылки ВОР:** `core/pq_model/references.py` — спецификация по «.СО» и короткой «.С» (`spec_position`), зеркало `.pq`; меняются `NППРДСО`/`ЛистыРД`, данные не пересохраняются.
- **Прочее:** `header_roles`/`column_rules`; «Типы документов…» → `core/type_probe.py`.

## Power Query
- Шаблоны `PQ/…` (`.xlsx` в `.gitignore`), запросы `.pq` рядом; правка — zip и `pq_sync.py import/export`; источник данных — лист `ДанныеДокументов`, пустая строка 2 обязательна (`test_data_sheet`).
- Excel 2016: нет `Text.Middle`/`BeforeDelimiter`/`BetweenDelimiters`/`Text.Start`/`Table.Schema`, `Csv.Document` с `QuoteStyle`, 5-арг. `Table.AddIndexColumn`; ВОР+СО читает `ФайлBinary` из книг ВОР и СО (сначала обновить их); ключи — `docs/vor_so.md`, `core/so_allocation.py`, `core/name_link.py`.
- Стенд: `pq_eval.ps1`/`dump_stand.ps1` — только относительные `-Out`/`-Stand`; пересохранение шаблона стирает стиль даты строки 2.
- **Решение 01.12: стенд заморожен, ремонт A сделан.** Продукт — Python (`core/kit_report.py`); догон Python (B) и полный паритет с КЖ/КЖ+СО/СВОР/сводной (C) не делаем. Сделано: в шаблоны ВОР/СО добавлены `fnReadTable`/`fnSpecFromName`/`ДанныеДокументы`, лист `ДанныеДокументов`, `refreshOnLoad`; `PQ/ВОР+СО/шаблон ВОР+СО.xlsx` собран `make_vor_so_template.py` (шапки общими строками, `xr3:uid`, стиль даты `numFmtId=14`); таблица `ФайлBinary` книги ВОР догнана до 18 колонок. Грабли: `scripts/*.ps1` — через `pwsh` (PS 5.1 не читает UTF-8 без BOM); `fill_table(..., rows=[])` портит книгу.

## Штамп и разбор
- Штамп: `core/parsers/stamp_parser.py` (full/short/unknown); номер и дата изменения — из графы «Изм.», расхождения с именем файла — в `discrepancies`; типы — `core/doc_types.py`; `.doc` → `.docx` через Word.
- Шапки: `core/parsers/header_profiles.py` (`cable_basic/section/pipes`, `generic`): пустые колонки и колонки-группы отбрасываются по шапке; `merge_wrapped_names` клеит строку-перенос до `expand_ditto`; продолжение без шапки — `parse_table(..., like=первая)`.

## Помещения и просмотр
- «Помещения…»: `core/reference_store.py` (обмен `core/reference_exchange.py`), PDF-экспликации → `data/exports/Помещения.xlsx`, `docs/rooms.md`.
- `use_viewer` (выключен): `ui/viewer.html` + `core/preview.py` (1000×60, 400 тыс. знаков).

## Состояние тестов
- Полный прогон 01.12: **770 passed, 3 failed, 8 skipped за 35 с** (`pytest -q --ignore=tests/test_rooms_to_excel.py`); остались 3 — нужен ручной шаг в Excel: `test_vor_and_so_stored_date_type[ВОР/СО]` (типы столбцов пишет редактор PQ) и `test_pivot::…drop_data_model…` (модель и сводная в шаблоне); skip-заглушек нет; `ruff` нет.
- Проверки 01.12 после пересборки: `ВОР+СО` АПТ Изм1 — 172 строки связи, Сводная 347; `ВОР+СО` АПСЦ Изм1 — 157; `СО` СКД Изм1 — сводная с «Общий итог». Тесты СДС/КЖ читают `РД/`.

## Открытые задачи
- **`КЖ+СО` в. 6 — закрыто 30.11:** 87 книг (`algorithm_version` 6), `_merged/КЖ+СО_20261130_192746.xlsx` — 27 312 строк.
- **Замечания 30.11 по ЕСТ-ПМ-80825-Р — закрыто 01.12:** АПТ Изм1 — ссылки ВОР записаны коротко `…-АПТ.С поз.N.`, а правило знало только `.СО`; добавлена короткая запись (`references.spec_position` + `.pq`), `ВОР+СО` даёт 172 строки связи. АПСЦ Изм1 и СКД Изм1 — устаревшая канонизация в БД: `'АП№ п/п'` → `NПП` и `'Кол-во ст. Р (Изм. 1)'` → `КолВо` не применились при сохранении, хотя синонимы в `dictionary.json` есть; документы 147/149/197 разобраны заново.
- **Осталось по АПТ Изм1 (бэклог):** две редакции СО (файлы 16 и 17, обе `PROCESSED`) дают 136 статусов «дубль в СО»; выбрать актуальную, скрыть вторую, пересобрать книги.
- **БД пересобрана 30.11:** 236 файлов `PROCESSED`, 99 комплектов; `kits` — `UNIQUE(code, revision, folder)`.
- **Эталон 29.11 (до пересборки БД):** 233 `PROCESSED`, 98 комплектов, 356 книг. Объединённые — `scripts/merge_all_reports`, проверка — `scripts/check_merged`.
- **Отложено:** объединённые книги пишут на `Ошибки` только `document_errors`; `assign_positions` без `Документ` не заполняет код; `make_reconcile` читает старые книги PQ.
- **Golden 29.11:** `РД/_golden/20261129_011057` (комплект 142, схема v10); 11 док КЖ — 2 911 строк, `dropped` 41.

## Рабочая копия
- Коммиты: `b9c0942` (память), `1321264` (словарь), `da8cb9f` (статусы `КЖ+СО`); остальное 29.11 — в `git log` (`295dd4b`…`9020f5f`). `data/` вне git; `settings.json` перезаписывает окно (`ui.expanded`).
- 01.12 `0e7e9cd`: ссылки «.С» (`references.py` + оба `.pq`), ремонт стенда PQ (шаблоны ВОР/СО/ВОР+СО, `make_vor_so_template.py`), `docs/pq_parity.md`, +3 теста; `.pq` синхронизированы в шаблон ВОР (`pq_sync.py import`, `.xlsx` вне git); `TEMPLATE_VERSION` не поднимали — иначе разойдётся эталон `РД/_golden`.


