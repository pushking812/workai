# ASK.md — заметки проекта workai

## Правила работы
- Правила взаимодействия — в `.clinerules`. Здесь только проектные решения и статус; файл держим короче 12 000 знаков.
- Тесты и запуск — в «Состоянии тестов» ниже; в чат — 1–2 строки, ответ заканчивать «Итог: …» (см. `tests/README.md`).

## Проект
- Структурирование БД строительных документов (ВОР, СО, СВОР, КЖ): Python, SQLite `data/app.db`, GUI на PyWebView (`ui/` → `api/webview_api.py` → `api/controller.py`).
- ТЗ: `ТЗ на db gui *.md` (этапы 1–6) и `ТЗ на переработку workai.md` — текущее направление. Разбор и план: `docs/rework.md`, `docs/rework_plan.md`.
- Эталонные docx — в `РД/`. CSV из пайплайна убран (2026-11-22): данные документа живут только в БД (`document_tables`/`document_rows`).
- Отложено: `apply_mapping` (`core/transformer/data_applier.py`), порядок колонок и прогон 22 файлов КЖ, шаблоны КЖ/СВОР, этапы 5–6 старого ТЗ.

## Переработка
- **Приоритет №1 — паритет Python ↔ PQ** (`docs/pq_parity.md`): вывод Python совпадает с запросами. Стенд: `scripts/pq_vs_python.py`, `pq_eval.ps1`, `run_kit_check.py`; модель `core/pq_model/`. Сверено на 8 комплектах — 0 расхождений.
- PQ читает `ДанныеДокументов`, лист `Ошибки` пишет Python; ключ — `ИдСтроки = <ИдФайла>_table_<N>|<Строка>` (сверено на АПС Изм.1, АСПЗ, КСОБ).
- Решения: **одна** кнопка «Сформировать отчеты»; «Объединить отчеты» — отдельная, тип не выбирается; кнопок «Отчет ВОР+СО» и «Сформировать комплект» нет (`btn-kit` под запретом в `test_ui_contract`); сводную считает Python (`core/pivot.py`), Excel в сборке не участвует; чек-бокс `excel_postprocess` не вводим; работа в `main`, коммиты по этапам; БД тестовая.
- Excel сверяет имя внешнего диапазона таблицы-запроса (`ExternalData_N`, `localSheetId` = номер листа) с `ref` таблицы; рассинхрон → книгу «лечат» (COM: 0x800A03EC). `workbook.fill_table` правит и таблицу, и имя.
- Схема v10: `kits`, `document_tables`, `document_rows`, `reports`, `report_sources`, `links`, `resolutions`, `files.kit_id`; `files.csv_path` нет (`migrate_v10`); доступ — `core/documents_store.py`. Статусы: `SAVED`, `PROCESSED`, `PROCESSING`, `ERROR`, `HIDDEN`; причина — `error_message`, `meta_json.mapping_unresolved`.

- «Сохранить» → `documents_import.store_document` (`.doc` через Word) → строки в БД + `schemas.mapping_json`; `_already_saved` — по `document_tables`. Отчёт по документу (`core/document_report.py`): `Метаданные`, `Данные` (A — номер строки, 1 — шапка, 2 — роли), `Ошибки`.
- Дерево: шифр → `Изм.N` → `Комплект от <дата>` → `Документы` + `Отчеты`; имя документа — ссылка (Word), `▦` — данные, отчёт — ссылка; удаление отчёта — «только отчёт» / «с данными».
- «Сформировать отчеты»: выделенные → сохранение несохранённого → книги в `data/queries/<шифр>_Изм<N>_<дата>/` → отчёты в БД (`ВОР`, `СО`, `ВОР+СО`) → `PROCESSED`; готовые и КЖ/СВОР пропускаются, книги не открываются. «Объединить отчеты» (`core/report_merge.py`): книга на тип в `data/reports/_merged/`, открывается, в дерево не попадает.
- Форсирование (`config.force_update`, подтверждение): лёгкий — `build_reports(force=True)` + `_drop_stale_reports`; тяжёлый — `process_selected(force=True)` удаляет отчёты (`delete_reports_for_file`, с книгами) и данные, статус → `SAVED`, файл читается заново.
- Новый параметр `Controller` — и в модульную обёртку в конце `api/controller.py` (стережёт `test_bridge_passes_force_through_module_wrapper`).
- **Объединённые отчёты (2026-11-22, этап 6; сводная — этап 10).** В книге `ВОР+СО` лист `Данные` — таблица связи (34 колонки + `Источник`, таблица `ДанныеОбъединённые`), `Сводная` — расчёт `core/pivot.py` (`write_openpyxl_sheet`); прежний COM-вариант `scripts/merged_pivot.ps1` остался dev-утилитой. Прочие типы — прежние 3 листа.
- **Готовые книги (2026-11-22).** Листы-результаты пишет Python (`_fill_result_sheet` → `pq_model` + `workbook.fill_table`): `ФайлBinary` в ВОР/СО, `Связь_ВОР_СО`/`Пересечение`/`Только_в_СО`/`Только_в_ВОР`/`Ошибки` и `Сводная` в ВОР+СО; `workbook.disable_refresh_on_load` снимает `refreshOnLoad`. Столбцы — из таблицы шаблона (`queryTableFieldId`): добавленные кодом Excel не открывает (0x800A03EC).

- **Версии (2026-11-22, этап 8).** `core/versions.py`: `TEMPLATE_VERSION` и `ALGORITHM_VERSIONS`; маркер `TemplateVersion` — имя книги в `xl/workbook.xml`, ставят `scripts/set_template_version.py` и сборщики. Сборка сверяет версии (`VersionError` → `QueryBuildError`), версии пишутся в `reports`.

## Открытые задачи (на следующую сессию)
- **Паритет PQ↔Python — закрыт** (2026-11-22): 8 комплектов, 0 расхождений, правила — `docs/pq_parity.md`.
- **Сеанс сводной (этап 7, отменён этапом 10):** `scripts/refresh_pivots.ps1` + `excel_refresh.refresh_pivots` обновляли кэш сводной (~10 с на комплект). Сводную теперь считает Python, COM-сеанс из сборки убран, скрипты — dev-утилиты.
- **Сводная на Python (2026-11-22, этап 10).** `core/pivot.py`: работа → материал → строка СО; `СуммаВОР` один раз в строке работы, `СуммаСО` в материалах и строках СО, `ПунктыСО` убрана (пункты — строки); группировка — Excel «Структура» (`outlineLevel`, `summaryBelow="0"`), `ШифрПроекта` — уровень строк только при нескольких шифрах; числа текстом как DAX `FORMAT`. Запись: `workbook.write_values_sheet`(+`add_style`), openpyxl для объединённой книги; `workbook.drop_data_model` снимает `pivotTables/*`, `pivotCache/*`, `xl/model/item.data`, `xl/metadata.xml` и `ThisWorkbookDataModel`, запросы PQ остаются. Проверено на АПС Изм.1: 129 строк, `СуммаСО` 17 235 и 38 материалов совпали с пивотом, Excel открывает без ремонта.
- **Golden-тесты (этап 8 и 10).** `tests/test_golden.py` параметризован по `РД/_golden/**/эталон.json`: снимок `данные.db` → tmp, книги собираются `collect_kit_rows` + `build_kit_books` (без Excel), сверяются листы Python + `Сводная`; `Пересечение` — набором строк; расхождение версий из манифеста — блокер; кэши запросов не сверяются. Пересбор: `scripts/golden_collect.py <метка> --folder data/queries --kit <комплект> --db data/app.db`; метка `20261122_170011` (старая удалена), `РД/` в `.gitignore`.
- **Следующие шаги:** КЖ/СВОР — этап 9. Риск: готовые отчёты версию не перепроверяют (`_plan_reports_ready`).
- **UI после этапа 10 (не сделано, нужен «да»):** в `ui/js/app.js` поправить текст статуса «сводная в Excel — до минуты» и убрать мёртвую ветку `result.refresh` (контроллер его не возвращает).
- **`pyOpenVBA` 6.6.0** стоит в `%TEMP%\workai_venv\Lib\site-packages` и в системном Python; COM-код — системным Python с тем же `PYTHONPATH`.
- **Этап 4 — CSV убран (2026-11-22):** данные только в `document_tables`/`document_rows` (схема v10), `files.csv_path` нет; `fnReadCsv.pq` мёртв.
- **Проверить в окне руками:** дерево `Комплект → Документы/Отчеты`, ссылки на документ и отчёт, `▦` при сужении окна, повторный «Сформировать отчеты», «Объединить отчеты», форсирование, бейдж «Обработан».
- **Старые открытые пункты** (`status.md`): окно «Помещения…», «Сенная площадь. 4 подземный этаж.pdf», `Справочник помещений.xlsx` в БД, код здания ЕДЦ/ЗДЦ, 34 строки без пары в ВОР+СО, СВОР на ЭС1/СОУЭ 2/КСОБ, СДС, `ДопФайлы\Схемы структурные`, уборка `data/_pq_work`.

## Power Query
- Шаблоны `PQ/ВОР|СО|ВОР+СО/шаблон *.xlsx` (`.xlsx` в `.gitignore`), запросы `.pq` рядом. Сборка: `make_so_template.py`, `make_vor_so_template.py`; ВОР правится через `pq_sync.py import/export` (pyOpenVBA, только `customXml/item1.xml`); книги правим как zip.
- Лист `ДанныеДокументов` — источник запросов вместо CSV (пишет Python: ключ файла, метаданные комплекта, шапки как есть); в шаблоны добавляет `scripts/make_data_sheet.py` (после пересборки шаблона — обязательно, иначе `Excel.CurrentWorkbook` упадёт). В таблице всегда есть пустая строка 2: книгу с таблицей из одной шапки Excel не открывает (`0x800A03EC`), стережёт `tests/test_data_sheet.py`.
- Стенд: сверочные книги собирать из `data/app.db`; `pq_eval.ps1`/`dump_stand.ps1` — только относительные `-Out`/`-Stand`; COM-открытие иногда падает 0x800A03EC — повторить после паузы.
- Оборванный `pq_eval` оставляет скрытый EXCEL («Excel is already running (pid N)»); `Start-ExcelSession` убирает такой экземпляр сам (`Visible=$false` и 0 книг → `Quit` + kill по pid), видимый Excel или с книгами не трогает. Листы сверяются `dump_sheet.ps1`/`dump_stand.ps1` (в `.gitignore`).
- Excel 2016: нет `Text.Middle`, `Text.BeforeDelimiter`, `Text.BetweenDelimiters`, `Text.Start`, `Table.Schema`, `Csv.Document` с `QuoteStyle`, 5-арг. `Table.AddIndexColumn`. Допустимы `Text.Split`, `Text.Range`, `Text.PositionOf`, `List.*`, `Table.Group`, `Table.UnpivotOtherColumns`.
- Книга ВОР+СО читает `ФайлBinary` из книг ВОР и СО, пути в таблице `Параметры`; сначала обновить ВОР и СО. Сводную пишет Python (этап 10). Включить «игнорировать уровни конфиденциальности».
- Связь ВОР+СО (ключи, режимы 1–7, допуск 0,5%, меры, лист `Ошибки`, правила ВОР и СО) — в `docs/vor_so.md`. Python-эталоны: `core/so_allocation.py` (сверен с `.pq` через `scripts/compare_allocation.py`, 0 расхождений), `core/name_link.py`.
- Сводная — Python (`core/pivot.py`), COM-скрипты `add_pivot.ps1`/`refresh_pivots.ps1` — dev-утилиты для книг с моделью. Пересохранение шаблона в Excel стирает стиль даты в строке 2 листов `Пересечение`/`Только_в_СО`/`Только_в_ВОР` — гонять `test_template_dates`.
- Сверка итогов — только скриптом `scripts/make_reconcile.py` (кнопки в окне нет).

## Штамп и разбор
- Штамп: `core/parsers/stamp_parser.py` (`STAMP_CELLS`, `SHIFT`, `read_table_rows`, профили full/short/unknown); номер и дата изменения — из верхней заполненной графы «Изм.» («Нов.»/«Зам.» → 0); расхождения с именем файла парсер не правит, пишет в `discrepancies`.
- Типы: `core/doc_types.py` (`С`→`СО`, «Кабельный журнал»→`КЖ`); СВОР — отдельный тип, шифры стадий в `stage_codes`. `.doc` → `.docx` через Word.
- Шапки: `core/parsers/header_profiles.py` (`parse_table`, профили `cable_basic/section/pipes`, `generic`); блок «Проложен» не выгружается; имя уровня >15 символов усекается; пустой безымянный столбец отбрасывается; сопоставление со справочником.
- Автонумерация docx: `scripts/docx_fix_numbering.py` (стиль абзаца, прямой numPr важнее, numId=0 отключает; артефакт `--` режет `LIST_MARKER_RE`).
- Тесты штампа читают документы из `РД/`: пути чинить, тесты не удалять.
- Бэкенд поиска: `core/search/`; описания — `docs/stage1.md`, `docs/stage2_4.md`, `docs/stage3.md`.

## Помещения и справочник
- Справочник зданий/этажей/помещений в `data/app.db` (`core/reference_store.py`, окно «Помещения…», импорт/экспорт — `core/reference_exchange.py`); `spravochniki.xlsx` сам не обновляется. Подробно: `docs/rooms.md`.
- Экспликации PDF → `data/exports/Помещения.xlsx` (`scripts/rooms_to_excel.py`, AI только для файлов без текста; ключ `ASK_API_KEY` или `ai_api_key` в конфиге).

## Состояние тестов
- Последний полный прогон: **576 passed, 2 skipped** (2026-11-22, 195 с; новое — `tests/test_pivot.py` (14) и переписанные тесты объединения/сборки без Excel). Пропуски — нет эталонов `АПТ` и СВОР ЭС2. Запуск: системный Python 3.11.9, `PYTHONPATH=%TEMP%\workai_venv\Lib\site-packages`; полный прогон длиннее 30 с — через `Start-Process` и опрос лога.
- Живая проверка этапа 10 (АПС Изм.1, ids 9857+9856): `Сводная` 129 строк (57 строк связи, 38 материалов), `СуммаСО` 17 235 и все материалы совпали с прежним пивотом (0 расхождений), `СуммаВОР` 9 876,0335 по работам; частей модели/пивота в книге нет, Excel открывает без ремонта, «Структура» сворачивается до работ (95 скрытых строк). Объединённая книга `ВОР+СО` — 4 листа, `Сводная` заполнена, Excel не вызывается.
- Golden (2026-11-22, этап 10): эталон пересобран — `РД/_golden/20261122_170011` (3 книги + `данные.db` + `эталон.json`); `pytest tests/test_golden.py tests/test_golden_compare.py` — 15 passed за 5 с, `Сводная` сверяется значениями.
- После правок только в `ui/`: `node --check ui/js/app.js` + `tests/test_ui_contract.py`; полный — при изменениях `core/`, `api/`, `scripts/`, схемы БД.
- Что чем покрыто — `tests/README.md`; скрипты — `scripts/README.md`; бэклог — `docs/backlog.md`.

