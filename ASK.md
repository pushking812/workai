# ASK.md — заметки проекта workai

## Правила работы
- Правила — в `.clinerules`; здесь проектные решения и статус (<12 000 знаков). Ответ заканчивать «Итог: …».

## Проект
- Структурирование БД строительных документов (ВОР, СО, СВОР, КЖ): Python, SQLite `data/app.db`, GUI на PyWebView (`ui/` → `api/webview_api.py` → `api/controller.py`).
- ТЗ: `ТЗ на db gui *.md` (этапы 1–6) и `ТЗ на переработку workai.md`; разбор и план — `docs/rework.md`, `docs/rework_plan.md` (сделаны 1–8, 10, 11 и этап 9 — КЖ).
- Эталонные docx — в `РД/`; данные документа живут только в БД (`document_tables`/`document_rows`), CSV из пайплайна убран.
- Отложено: `apply_mapping`, СВОР, этапы 5–6 старого ТЗ.

## Переработка
- **Паритет Python ↔ PQ** (`docs/pq_parity.md`): `scripts/pq_vs_python.py`, `pq_eval.ps1`, `run_kit_check.py`, `core/pq_model/`; 8 комплектов — 0 расхождений (закрыто).
- **СО: `РазделНПП`** — прав Python (`so_table._split_section_number`), PQ его не выставляет: 4 файла (9904, 9928, 10040, 10052).
- **Стенд / продукт:** стенд — `core/query_builder.py` + `PQ/` + `data/queries`; продукт — `core/kit_report.py` (openpyxl с нуля); общее — `core/kit_rows.py` (группы, версии, `SUPPORTED_TYPES`), `core/report_book.py` (листы, шапка, форматы ru_RU).
- **Одиночные отчёты (этап 11):** `data/reports/kits/<шифр>_Изм<N>_<дата>/<тип>_<штамп>.xlsx`; листы `Метаданные | Данные | Сводная | Ошибки` (+ `Пересечение | Только_в_СО | Только_в_ВОР` у ВОР+СО); `Данные` — вывод модели, таблица `ДанныеОтчета`, даты и числа значениями; источники ВОР+СО — только ВОР и СО.
- **Сводная с разделами** (`core.pivot.build_sections`/`write_sections`): `Названия строк | СуммаВОР` (`СуммаСО` у СО, `Длина, м | Строк` у КЖ), уровни по пути `Раздел`, «Итог по разделу …» после раздела и «Общий итог», стиль `STYLE_PLAN`; у объединённых ВОР/СО — прежняя плоская сводная.
- **КЖ (этап 9):** `core/kzh.py`; `Данные` = `Документ | Таблица | Строка | Раздел` + 7 ключей `KZH_ORDER`; строка-раздел («КЛ-6кВ») идёт в колонку `Раздел` и тянется вниз, лист получает структуру; роли `database.KZH_SYNONYMS` v9, `KZH_DROPPED` — только в БД и `▦`; сводная — раздел → тип кабеля → марка и жильность; подробно `docs/kzh.md`. Остаток — СВОР (бэклог).
- **«Роли столбцов…»:** `core/header_roles.py` (столбцы без роли, справочник, отброшенные, «Состав книги» — `core/column_rules`); `docs/header_roles.md`.
- **Готовность отчёта:** `template_version = "python"`, `algorithm_version` из `versions.ALGORITHM_VERSIONS` (ВОР `2`, СО `2`, КЖ `4`, `ВОР+СО` `2`, `КЖ+СО` `2`) — книга прежней версии пересобирается без force.
- **`КЖ+СО`** (`kit_rows.CABLE_LINKED_TYPE`): `cable_link.sheet` отдаёт плоскую связь и пары; листы `Метаданные | Данные | Итоговая | Сводная | Пересечение | Только_в_СО | Только_в_КЖ | Ошибки`; `Данные` — строка КЖ × строка СО (справа `СО_*`, в конце `Статус | Режим | КлючСО`), `Итоговая` — пары с суммами (`LINK_COLUMNS`), отладочные — выборки по статусу (`cable_link.SHEETS`); итог связи — `links` (`КЖ-СО`).
- **Уровни разделов:** `report_book.apply_section_levels` по колонке `Раздел` (уровень = глубина пути), `summaryBelow=false`; `test_report_sections`.
- **Автоочистка отчётов:** `drop_stale_reports` (`chk-drop-stale`), `build_reports(drop_stale=...)`.
- **Тесты пишут книги только в tmp** (`tests/conftest.py`, autouse `reports_in_tmp`).
- **Объединённые отчёты** (`report_merge.py`): те же листы + `Источник`, таблица `ДанныеОбъединённые`; сводная — `core/pivot.py`, у КЖ своя.
- **SQLite v10:** `kits`, `document_tables`, `document_rows`, `reports`, `report_sources`, `links`, `resolutions`, `files.kit_id`; `core/documents_store.py`; статусы `SAVED/PROCESSED/PROCESSING/ERROR/HIDDEN`.
- **«Сохранить»** → `documents_import.store_document`; `▦` — `core/document_report.py` (3 листа, `data/reports/<шифр>/`); кэш `data/converted` (`doc_converter.py`, `prune_cache`; 436 файлов / 156 МБ).
- **Дерево:** шифр → `Изм.N` → `Комплект от <дата>` → `Документы` + `Отчеты`; удаление «только отчёт»/«с данными»; фильтр не сохраняется.
- **«Сформировать отчеты»:** сохранение → книги в `data/reports/kits/…` → записи в БД → `PROCESSED`; готовые и СВОР пропускаются. «Объединить» — книга на тип в `data/reports/_merged/`, в дерево не попадает.
- **Кнопки:** «Сформировать отчеты», «Объединить отчеты»; `btn-kit` запрещён (`test_ui_contract`); локаль `ru_RU`, `excel_postprocess` не вводим.
- **Форсирование** (`config.force_update`): лёгкий — `build_reports(force=True)` + автоочистка; тяжёлый — `process_selected(force=True)` (отчёты и данные удаляются, статус `SAVED`).
- Новый параметр `Controller` — и в обёртку `api/controller.py` (`test_bridge_passes_*`).
- Excel: имя внешнего диапазона (`ExternalData_N`) сверяется с `ref` таблицы, рассинхрон → «лечение» (`0x800A03EC`).
- **«Типы документов…»**: «Типы в базе» — `core/type_probe.py` (кэш `data/type_probe.json`); КЖ + алиасы «Каб. журнал», «Кабельный журнал» → 35 док. (14 КЖ).

## Power Query
- Шаблоны `PQ/…` (`.xlsx` в `.gitignore`), запросы `.pq` рядом; правка книг — zip и `pq_sync.py import/export`.
- `ДанныеДокументов` — источник запросов вместо CSV (`scripts/make_data_sheet.py` после пересборки); пустая строка 2 обязательна (`0x800A03EC`, `test_data_sheet`).
- Excel 2016: нет `Text.Middle`/`BeforeDelimiter`/`BetweenDelimiters`/`Text.Start`/`Table.Schema`, `Csv.Document` с `QuoteStyle`, 5-арг. `Table.AddIndexColumn`.
- ВОР+СО читает `ФайлBinary` из книг ВОР и СО (`Параметры`): сначала обновить ВОР и СО, включить «игнорировать уровни конфиденциальности». Ключи и режимы — `docs/vor_so.md`, эталоны `core/so_allocation.py`, `core/name_link.py`.
- Стенд: `pq_eval.ps1`/`dump_stand.ps1` — только относительные `-Out`/`-Stand`, COM иногда падает 0x800A03EC. Пересохранение шаблона стирает стиль даты строки 2 у `Пересечение`/`Только_*` (`test_template_dates`); сверка итогов — `scripts/make_reconcile.py`.

## Штамп и разбор
- Штамп: `core/parsers/stamp_parser.py` (full/short/unknown); номер и дата изменения — из графы «Изм.», расхождения с именем файла — в `discrepancies`. Типы — `core/doc_types.py` (`С`→`СО`, «Кабельный журнал»→`КЖ`); `.doc` → `.docx` через Word.
- Шапки: `core/parsers/header_profiles.py` (профили `cable_basic/section/pipes`, `generic`): «Проложен», пустые колонки и колонки-группы отбрасываются по шапке. Автонумерация — `scripts/docx_fix_numbering.py`; поиск — `core/search/` (`docs/stage1.md`, `stage2_4.md`, `stage3.md`).

## Помещения и справочник
- `core/reference_store.py` (окно «Помещения…», обмен `core/reference_exchange.py`); PDF-экспликации → `data/exports/Помещения.xlsx` (`scripts/rooms_to_excel.py`); подробно `docs/rooms.md`.

## Встроенный просмотр
- `use_viewer` (по умолчанию выключен): документ, `▦` и отчёт в `ui/viewer.html` справа (`core/preview.py`: docx, xlsx `read_only/data_only`, даты `DD.MM.YYYY`, `.doc` через Word; лимиты 1000×60 и 400 тыс. знаков); геометрия — `viewer_geometry`.

## Состояние тестов
- Полный прогон 2026-11-24 (после сводных с разделами и плоской связи `КЖ+СО`), пачками по 10–12 файлов, без `test_rooms_to_excel` (нет `pdfplumber`): **645 прошли, 21 упал, 14 пропущены**. Падения — базовая линия: шаблоны PQ без маркера версии (`set_template_version.py`), `refreshOnLoad` и стендовые (`test_query_builder`, `test_ready_books`, `test_vor_so_build`, `test_header_decisions`, `test_so_template`, `test_template_dates`, `test_vor_so_errors_sheet`, `test_query_kits`, `test_spec_in_name`).
- 24.11 перед коммитом затронутые модули (`test_pivot`, `test_cable_link`, `test_kzh`, `test_kit_report`, `test_merge_reports`, `test_report_sections`): **67 прошли, 2 пропущены**.
- Новые тесты: `test_sections_tree_with_levels_subtotals_and_total`, `test_sections_without_sections_put_items_on_top`, `test_sections_empty_records_keep_header_only`, `test_pivot_groups_tree_by_section_and_mark`, `test_sheet_expands_pairs_and_splits_debug_rows`, `test_kzh_book_rows_follow_sections`.
- Запуск — `$env:PYTHONUTF8=1; python -m pytest -q tests/…`; тесты СДС/КЖ читают `РД/` (нет файла — `skip`), Excel/Word подменяются.

## Открытые задачи
- **Книги прежних версий:** ВОР/СО < 2, КЖ < 4, `КЖ+СО` < 2 пересоберутся при следующем «Сформировать отчеты».
- **Строки-разделы КЖ:** в `data/app.db` журнал без разделов — проверено синтетическим тестом; при ручной проверке посмотреть книгу с «КЛ-6кВ» и сводную по разделам.
- **Сводная `КЖ+СО`:** в своём виде (марка → сечение, без разделов и итогов) — привести к общему стилю, если скажут. Открыт вопрос, нужны ли имена «Нет в СО»/«Нет в КЖ».
- **КЖ в БД:** переразбор по v9 (24.11): «Обозначение» — 92/92, «Участок» — 28/28, `dropped_json` заполнен. Открыто: 2 заголовка без роли (`Трасса|Конец|Шкаф`, `Трасса|Конец|Порт`) у файла id 10306 (комплект 356).
- **Остаток этапа 9:** только СВОР (`core/svor*`) — бэклог.
- **Ручная проверка в окне:** дерево, ссылки, `▦`, «Сформировать/Объединить отчеты», форсирование, бейдж «Обработан», Excel без ремонта, встроенный просмотр, окна настроек; книги ВОР/СО — структура по разделам и сводная с итогами, КЖ — `Раздел` и новая `Сводная`, `КЖ+СО` — `Данные`/`Итоговая`/`Пересечение`/`Только_*`.
- **Отложено (этап G):** отчёт о расхождениях на одном комплекте — `make_reconcile`/`reconcile_totals` читают старые книги PQ (лист `ФайлBinary`), у новых — `Данные`/`Сводная`.
- **Следующий шаг:** ручное тестирование окна, затем этап G. В `КЖ+СО` сечение и `КлючСО` нормализованные (`3x2.5`).
