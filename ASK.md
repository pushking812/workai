# ASK.md — заметки проекта workai

## Правила работы
- Правила — в `.clinerules`; здесь проектные решения и статус (<12 000 знаков). Ответ заканчивать «Итог: …».

## Проект
- Структурирование БД строительных документов (ВОР, СО, СВОР, КЖ): Python, SQLite `data/app.db`, GUI на PyWebView (`ui/` → `api/webview_api.py` → `api/controller.py`).
- ТЗ: `ТЗ на db gui *.md` (этапы 1–6), `ТЗ на переработку workai.md`; план — `docs/rework.md`, `docs/rework_plan.md` (сделаны 1–8, 10, 11, этап 9 — КЖ).
- Эталонные docx — в `РД/`; данные документа — только в БД (`document_tables`/`document_rows`), CSV убран.
- Отложено: `apply_mapping`, СВОР, этапы 5–6 старого ТЗ.

## Переработка
- **Код отчётов:** стенд — `core/query_builder.py` + `PQ/` + `data/queries`; продукт — `core/kit_report.py`; общее — `core/kit_rows.py` (группы, версии, `SUPPORTED_TYPES`), `core/report_book.py` (листы, шапка, ru_RU, `apply_section_levels`), `core/pivot.py`, `report_merge.py`. Паритет с PQ — `docs/pq_parity.md` (8 комплектов — 0 расхождений, закрыто).
- **Книги:** `data/reports/kits/<шифр>_Изм<N>_<дата>/<тип>_<штамп>.xlsx`; листы `Метаданные | Данные | Сводная | Ошибки` (+ `Пересечение | Только_в_СО | Только_в_ВОР` у ВОР+СО); `Данные` — `ДанныеОтчета` значениями, источники ВОР+СО — только ВОР и СО; `Метаданные.Документ` — путь `files.path`; объединённые — те же листы + `Источник`/`ДанныеОбъединённые`, книги в `data/reports/_merged/`, в дерево не попадают.
- **Сводная:** разделы уровнями по пути `Раздел` (`summaryBelow=false`), «Итог по разделу …»/«Общий итог», `STYLE_PLAN`; порядок — как в документе, номер — `Пункт` (`NПП`); шапки: ВОР/СО `Пункт | Названия строк | Сумма…`, КЖ `Названия строк | Длина, м | Строк`, `КЖ+СО` `… | КЖ, м | СО, м | Разница, м | Пар`; комплект СО («… в составе:») — уровень с объёмом, пункты ниже, без итога; в объединённой — сначала комплект, потом раздел.
- **КЖ:** `core/kzh.py`, роли `KZH_SYNONYMS` v9, `KZH_DROPPED` — только в БД и `▦`; строка-раздел идёт в `Раздел` и тянется вниз; сводная — раздел → тип кабеля → марка и жильность; `docs/kzh.md`.
- **`КЖ+СО`:** `core/cable_link.py` (плоская связь, пары, `SHEETS`, `LINK_COLUMNS`); листы `Метаданные | Данные | Итоговая | Сводная | Пересечение | Только_в_СО | Только_в_КЖ | Ошибки`; `Данные` — строка КЖ × строка СО (`СО_*`, `Статус | Режим | КлючСО`); итог связи — `links` (`КЖ-СО`).
- **БД v10:** `kits`, `document_tables`, `document_rows`, `reports`, `report_sources`, `links`, `resolutions`, `files.kit_id` (`core/documents_store.py`); статусы `SAVED/PROCESSED/PROCESSING/ERROR/HIDDEN`; «Сохранить» → `documents_import.store_document`; `▦` — `core/document_report.py` (3 листа, `data/reports/<шифр>/`); кэш `data/converted` (`prune_cache`).
- **Окно:** шифр → `Изм.N` → `Комплект от <дата>` → `Документы` + `Отчеты`; удаление «только отчёт»/«с данными», фильтр не сохраняется; «Сформировать отчеты» — сохранение → книги → БД → `PROCESSED` (готовые и СВОР пропускаются); `btn-kit` запрещён (`test_ui_contract`), локаль `ru_RU`; форсирование (`config.force_update`): `build_reports(force=True)` + автоочистка либо `process_selected(force=True)` → `SAVED`; параметр `Controller` — и в `api/controller.py` (`test_bridge_passes_*`).
- **Готовность:** `template_version = "python"`, `algorithm_version` из `versions.ALGORITHM_VERSIONS` (ВОР `3`, СО `3`, КЖ `5`, `ВОР+СО` `3`, `КЖ+СО` `3`) — книга прежней версии пересобирается без force; `drop_stale_reports` (`chk-drop-stale`); тесты пишут книги только в tmp (`tests/conftest.py`).
- **Прочее:** `core/header_roles.py` + `core/column_rules` (`docs/header_roles.md`); «Типы документов…» → `core/type_probe.py` (кэш `data/type_probe.json`); Excel: `ExternalData_N` сверяется с `ref`, рассинхрон → «лечение» (`0x800A03EC`).

## Power Query
- Шаблоны `PQ/…` (`.xlsx` в `.gitignore`), запросы `.pq` рядом; правка книг — zip и `pq_sync.py import/export`.
- `ДанныеДокументов` — источник запросов вместо CSV (`scripts/make_data_sheet.py` после пересборки); пустая строка 2 обязательна (`0x800A03EC`, `test_data_sheet`).
- Excel 2016: нет `Text.Middle`/`BeforeDelimiter`/`BetweenDelimiters`/`Text.Start`/`Table.Schema`, `Csv.Document` с `QuoteStyle`, 5-арг. `Table.AddIndexColumn`.
- ВОР+СО читает `ФайлBinary` из книг ВОР и СО (`Параметры`): сначала обновить ВОР и СО, включить «игнорировать уровни конфиденциальности». Ключи и режимы — `docs/vor_so.md`, эталоны `core/so_allocation.py`, `core/name_link.py`.
- Стенд: `pq_eval.ps1`/`dump_stand.ps1` — только относительные `-Out`/`-Stand` (COM иногда 0x800A03EC); пересохранение шаблона стирает стиль даты строки 2 у `Пересечение`/`Только_*` (`test_template_dates`); сверка итогов — `scripts/make_reconcile.py`.

## Штамп и разбор
- Штамп: `core/parsers/stamp_parser.py` (full/short/unknown); номер и дата изменения — из графы «Изм.», расхождения с именем файла — в `discrepancies`. Типы — `core/doc_types.py` (`С`→`СО`, «Кабельный журнал»→`КЖ`); `.doc` → `.docx` через Word.
- Шапки: `core/parsers/header_profiles.py` (профили `cable_basic/section/pipes`, `generic`): «Проложен», пустые колонки и колонки-группы отбрасываются по шапке. `merge_wrapped_names` клеит строку-перенос вместе со свободными колонками («Поставщик», тип, код) до `expand_ditto`. Автонумерация — `scripts/docx_fix_numbering.py`; поиск — `core/search/` (`docs/stage1.md`, `stage2_4.md`, `stage3.md`).
- **Правки разбора 25.11:** `clean_cell_text` снимает разметку ссылок docx2python (`<a href=…>текст</a>` → текст); `merge_wrapped_names` клеит к пункту и строку только с «Поставщиком»/«Примечанием» при пустом наименовании (`_is_value_continuation`; итоги и `- // -` не клеятся). Затронуты 16 документов СО.

## Помещения и просмотр
- «Помещения…»: `core/reference_store.py` (обмен `core/reference_exchange.py`), PDF-экспликации → `data/exports/Помещения.xlsx` (`scripts/rooms_to_excel.py`), `docs/rooms.md`.
- `use_viewer` (выключен): документ, `▦` и отчёт в `ui/viewer.html` (`core/preview.py`: docx, xlsx `read_only/data_only`, даты `DD.MM.YYYY`, `.doc` через Word; лимиты 1000×60 и 400 тыс. знаков), геометрия `viewer_geometry`.

## Состояние тестов
- Текущий прогон 2026-11-25 (правки разбора): `test_docx_parser`/`test_number_clean`/`test_header_profiles` — **60 прошли**; СО-набор (`test_pq_model`, `test_so_template`, `test_store_tables`, `test_sheets`, `test_link_table`, `test_kit_report`, `test_vor_so_build`) — **72 прошли, 5 упали** (`test_so_template` 2, `test_vor_so_build` 3).
- Базовая линия (не от кода): шаблоны `PQ/` без маркера версии (`scripts/set_template_version.py`), стендовые тесты, `test_rooms_to_excel` (нет `pdfplumber`); прогон 24.11 по всем — 648 / 21 / 17 пропущены.
- Тесты 25.11 (5 шт.): ссылки без разметки; перенос клеится только в «Поставщике»/«Примечании»; на 101 документе СО меняется только id 10850 (171 → 169), чистка ссылок — 15 файлов.
- Запуск — `$env:PYTHONUTF8=1; python -m pytest -q tests/…`; тесты СДС/КЖ читают `РД/` (нет файла — `skip`), Excel/Word подменяются.

## Открытые задачи
- **Данные СО после правок разбора 25.11:** переразбор не нужен — очистить документы и пересобрать (уходят `href` и обрывок «ООО «Пожарная», id 10850); затронуты 16: 10850, 10875, 10877, 10884, 10887, 10901, 10918, 10920, 10933, 10948, 10973, 10976, 10979, 11038, 11043, 11070.
- **Книги прежних версий:** ВОР/СО < 3, КЖ < 5, `ВОР+СО`/`КЖ+СО` < 3 — пересоберутся при следующем «Сформировать отчеты».
- **КЖ:** строки-разделы проверены синтетическим тестом (в `data/app.db` журнал без разделов) — посмотреть книгу с «КЛ-6кВ» и сводную; 2 заголовка без роли (`Трасса|Конец|Шкаф`, `Трасса|Конец|Порт`) у файла 10306 (комплект 356); в сводной `КЖ+СО` открыт вопрос про имена «Нет в СО»/«Нет в КЖ».
- **Ручная проверка в окне:** метаданные с путём, сводные ВОР/СО/КЖ (порядок, `Пункт`, итоги), СО — комплект уровнем, объединённые — разделы, `КЖ+СО` — сводная с итогами; `▦` и Excel без ремонта; сечение и `КлючСО` нормализованные (`3x2.5`).
- **Отложено (этап G):** отчёт о расхождениях — `make_reconcile`/`reconcile_totals` читают старые книги PQ (`ФайлBinary`), у новых — `Данные`/`Сводная`. Бэклог — СВОР (`core/svor*`).
- **Следующий шаг:** пересборка документов СО после правок разбора, ручная проверка окна и книг, затем этап G.

