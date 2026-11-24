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
- **Сводная с разделами** (`core.pivot.build_sections`/`sheet_rows_sections`/`write_sections`): разделы уровнями по пути `Раздел`, «Итог по разделу …» и «Общий итог», стиль `STYLE_PLAN`; порядок пунктов — как в документе (без сортировки), номер позиции — колонкой `Пункт` (`NПП`). Шапки: ВОР/СО — `Пункт | Названия строк | СуммаВОР|СуммаСО`, КЖ — `Названия строк | Длина, м | Строк`, `КЖ+СО` — `Названия строк | КЖ, м | СО, м | Разница, м | Пар`. У СО комплект («… в составе:») — уровень: своя строка с объёмом, пункты ниже (без итога комплекта); в объединённой книге сначала комплект, потом раздел.
- **КЖ (этап 9):** `core/kzh.py`; `Данные` = `Документ | Таблица | Строка | Раздел` + 7 ключей `KZH_ORDER`; строка-раздел («КЛ-6кВ») идёт в колонку `Раздел` и тянется вниз, лист получает структуру; роли `database.KZH_SYNONYMS` v9, `KZH_DROPPED` — только в БД и `▦`; сводная — раздел → тип кабеля → марка и жильность; подробно `docs/kzh.md`. Остаток — СВОР (бэклог).
- **«Роли столбцов…»:** `core/header_roles.py` (столбцы без роли, справочник, отброшенные, «Состав книги» — `core/column_rules`); `docs/header_roles.md`.
- **Готовность отчёта:** `template_version = "python"`, `algorithm_version` из `versions.ALGORITHM_VERSIONS` (ВОР `3`, СО `3`, КЖ `5`, `ВОР+СО` `3`, `КЖ+СО` `3`) — книга прежней версии пересобирается без force.
- **`Метаданные`:** в колонке `Документ` — полный путь (`files.path`), а не имя файла (книги комплекта и объединённые).
- **`КЖ+СО`** (`kit_rows.CABLE_LINKED_TYPE`): `cable_link.sheet` отдаёт плоскую связь и пары; листы `Метаданные | Данные | Итоговая | Сводная | Пересечение | Только_в_СО | Только_в_КЖ | Ошибки`; `Данные` — строка КЖ × строка СО (справа `СО_*`, в конце `Статус | Режим | КлючСО`), `Итоговая` — пары с суммами (`LINK_COLUMNS`), отладочные — выборки по статусу (`cable_link.SHEETS`), `Сводная` — в общем стиле, «Итог по марке …» и «Общий итог»; итог связи — `links` (`КЖ-СО`).
- **Уровни разделов:** `report_book.apply_section_levels` по колонке `Раздел` (уровень = глубина пути), `summaryBelow=false`; `test_report_sections`.
- **Автоочистка отчётов:** `drop_stale_reports` (`chk-drop-stale`), `build_reports(drop_stale=...)`.
- **Тесты пишут книги только в tmp** (`tests/conftest.py`, autouse `reports_in_tmp`).
- **Объединённые отчёты** (`report_merge.py`): те же листы + `Источник`, таблица `ДанныеОбъединённые`; сводная ВОР/СО — как у книг комплекта (`Пункт | Названия строк | Сумма…`, комплект → раздел → пункты), у КЖ своя.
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
- Шапки: `core/parsers/header_profiles.py` (профили `cable_basic/section/pipes`, `generic`): «Проложен», пустые колонки и колонки-группы отбрасываются по шапке. `merge_wrapped_names` клеит строку-перенос вместе со свободными колонками («Поставщик», тип, код) до `expand_ditto` — прав Python, `docs/pq_parity.md`. Автонумерация — `scripts/docx_fix_numbering.py`; поиск — `core/search/` (`docs/stage1.md`, `stage2_4.md`, `stage3.md`).

## Помещения и справочник
- `core/reference_store.py` (окно «Помещения…», обмен `core/reference_exchange.py`); PDF-экспликации → `data/exports/Помещения.xlsx` (`scripts/rooms_to_excel.py`); подробно `docs/rooms.md`.

## Встроенный просмотр
- `use_viewer` (по умолчанию выключен): документ, `▦` и отчёт в `ui/viewer.html` справа (`core/preview.py`: docx, xlsx `read_only/data_only`, даты `DD.MM.YYYY`, `.doc` через Word; лимиты 1000×60 и 400 тыс. знаков); геометрия — `viewer_geometry`.

## Состояние тестов
- Прогон 2026-11-24 после правок сводных и разбора (порядок, `Пункт`, комплект уровнем, сводная `КЖ+СО`, склейка «Поставщика»), пачками по 10–12 файлов, без `test_rooms_to_excel` (нет `pdfplumber`): **648 прошли, 21 упал, 17 пропущены**. Падения — базовая линия (шаблоны PQ без маркера версии, стендовые): `test_query_builder` 3, `test_query_kits` 1, `test_spec_in_name` 1, `test_so_template` 2, `test_template_dates` 2, `test_header_decisions` 1, `test_vor_so_build` 3, `test_vor_so_errors_sheet` 2, `test_ready_books` 3, прочие стендовые.
- Новые тесты 24.11: `test_sections_keep_document_order_and_number_column`, `test_sections_kit_row_is_level_with_its_amount`, `test_merged_vor_pivot_keeps_kit_sections_and_numbers`, `test_so_book_pivot_has_kit_level_and_numbers`, `test_wrapped_supplier_is_merged_with_name`; обновлены `test_pivot_groups_tree_by_section_and_mark`, `test_merged_vor_uses_model_rows_and_pivot`, `test_link_book_sources_are_vor_and_so_only`, `test_kit_book_links_kzh_with_so`, `test_merged_cable_link_book_has_pairs_and_pivot`.
- Запуск — `$env:PYTHONUTF8=1; python -m pytest -q tests/…`; тесты СДС/КЖ читают `РД/` (нет файла — `skip`), Excel/Word подменяются.

## Открытые задачи
- **Переразбор СО в БД:** склейка «Поставщика» появляется при разборе документа, поэтому сохранённые документы (10612, 10614, 10621) надо переразобрать — по решению пользователя сейчас не делали.
- **Книги прежних версий:** ВОР/СО < 3, КЖ < 5, `ВОР+СО`/`КЖ+СО` < 3 пересоберутся при следующем «Сформировать отчеты».
- **Строки-разделы КЖ:** в `data/app.db` журнал без разделов — проверено синтетическим тестом; при ручной проверке посмотреть книгу с «КЛ-6кВ» и сводную по разделам.
- **Сводная `КЖ+СО`:** приведена к общему стилю (итоги по маркам и «Общий итог»); открыт вопрос, нужны ли имена «Нет в СО»/«Нет в КЖ».
- **КЖ в БД:** переразбор по v9 (24.11): «Обозначение» — 92/92, «Участок» — 28/28, `dropped_json` заполнен. Открыто: 2 заголовка без роли (`Трасса|Конец|Шкаф`, `Трасса|Конец|Порт`) у файла id 10306 (комплект 356).
- **Остаток этапа 9:** только СВОР (`core/svor*`) — бэклог.
- **Ручная проверка в окне:** метаданные с полным путём, сводные ВОР/СО/КЖ (порядок пунктов, `Пункт`, итоги), СО — комплект уровнем, объединённые ВОР/СО — разделы, `КЖ+СО` — сводная с итогами; `▦` и Excel без ремонта.
- **Отложено (этап G):** отчёт о расхождениях на одном комплекте — `make_reconcile`/`reconcile_totals` читают старые книги PQ (лист `ФайлBinary`), у новых — `Данные`/`Сводная`.
- **Рабочая копия:** правки этапа 12 (16 файлов: `core/pivot.py`, `kit_report.py`, `report_merge.py`, `cable_link.py`, `kzh.py`, `parsers/header_profiles.py`, `versions.py`, тесты, доки, `ASK.md`) не закоммичены — коммит по команде; сообщение на выбор: `Отчёты: сводные в исходном порядке с пунктом и итогами, метаданные с путём, склейка поставщика СО`.
- **Следующий шаг:** ручное тестирование окна и новых книг, затем этап G. В `КЖ+СО` сечение и `КлючСО` нормализованные (`3x2.5`).
