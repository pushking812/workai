# ASK.md — заметки проекта workai

## Правила работы
- Правила взаимодействия — в `.clinerules`. Здесь только проектные решения и статус; файл держим короче 12 000 знаков.
- Команды — PowerShell (`;` вместо `&&`). Тесты: `python -m pytest -q` системным Python с `PYTHONPATH=%TEMP%\workai_venv\Lib\site-packages`. Полный прогон — при правках `core/`, `api/`, `scripts/`, схемы БД; после правок только в `ui/` — `node --check ui/js/app.js` + `tests/test_ui_contract.py`. В чат — 1–2 строки, ответ заканчивать «Итог: …» (см. `tests/README.md`).

## Проект
- Структурирование БД строительных документов (ВОР, СО, СВОР, КЖ): Python, SQLite `data/app.db`, GUI на PyWebView (`ui/` → `api/webview_api.py` → `api/controller.py`).
- ТЗ: `ТЗ на db gui *.md` (этапы 1–6) и `ТЗ на переработку workai.md` — текущее направление. Разбор и план: `docs/rework.md`, `docs/rework_plan.md`.
- Эталонные docx — в `РД/`. CSV из пайплайна убран (2026-11-22): данные документа живут только в БД (`document_tables`/`document_rows`), книги запросов собираются из БД.
- Отложено: `apply_mapping` (`core/transformer/data_applier.py`), `generate_mapping_report`, порядок колонок и прогон 22 файлов КЖ, шаблоны КЖ и СВОР, этапы 5–6 старого ТЗ.

## Переработка
- **Приоритет №1 — паритет Python ↔ PQ** (`docs/pq_parity.md`): вывод Python совпадает с запросами PQ. Стенд: `scripts/pq_vs_python.py` (`--kind`, `--files`) + `pq_eval.ps1`/`pq_refresh_check.ps1`/`run_kit_check.py`/`pq_sync.py`; модель `core/pq_model/`. Сверено на 8 комплектах: ВОР 151, СО 241, связь 613 (34 колонки), листы 523/201/90/270 — 0 расхождений. До паритета объединённые отчёты и `Сводная` не делаем.
- Статус: паритет закрыт, PQ читает лист `ДанныеДокументов`; лист `Ошибки` пишет Python. После отказа от CSV ключ — `ИдСтроки = <ИдФайла>_table_<N>|<Строка>`; пересверено: АПС Изм.1 (34/80/57, листы 52/28/0/10), АСПЗ (27/40/39, 28/12/0/22), КСОБ (46/62) — 0 расхождений.
- Решения: **одна** кнопка «Сформировать отчеты»; «Объединить отчеты» — отдельная, тип не выбирается (группировка по типам); кнопок «Отчет ВОР+СО» и «Сформировать комплект» нет (`btn-kit` под запретом в `test_ui_contract`); сводная и модель — по чек-боксу `excel_postprocess` (COM, выкл. по умолчанию); работа в `main`, коммиты по этапам; БД тестовая (миграции без бэкфилла).
- Excel сверяет имя внешнего диапазона таблицы-запроса (`ExternalData_N`, `localSheetId` = номер листа) с `ref` таблицы; рассинхрон → книгу «лечат», удаляя `queryTables/queryTableN.xml` (COM: 0x800A03EC). `core/workbook.fill_table` правит и таблицу, и имя.
- Схема v10: `kits`, `document_tables`, `document_rows`, `reports`, `report_sources`, `links`, `resolutions`, `files.kit_id`; колонки `files.csv_path` нет (`migrate_v10` удаляет её из v9-баз); доступ — `core/documents_store.py`. Статусы: `SAVED`, `PROCESSED`, `PROCESSING`, `ERROR`, `HIDDEN`; `READY`/`NEEDS_MAPPING` удалены (причина — `error_message`, `meta_json.mapping_unresolved`).

- «Сохранить» → `core/documents_import.store_document` (`.doc` через Word) → строки в БД + `schemas.mapping_json`; `_already_saved` — по `document_tables`; CSV не пишется. Отчёт по документу (`core/document_report.py`): `Метаданные`, `Данные` (A — номер строки, 1 — оригинальная шапка, 2 — канонические роли), `Ошибки`.
- Дерево: шифр → `Изм.N` → `Комплект от <дата>` → `Документы` + `Отчеты`; имя документа — ссылка (Word), `▦` — данные документа, отчёт — ссылка; крестик и меню удаляют отчёт («только отчёт» / «с данными»).
- «Сформировать отчеты»: выделенные документы (в т.ч. из разных комплектов) → сохранить несохранённое → книги по комплектам `data/queries/<шифр>_Изм<N>_<дата>/` → отчёты в БД (`ВОР`, `СО`, `ВОР+СО`) → `PROCESSED`. Готовые отчёты и КЖ/СВОР пропускаются молча, книги не открываются, `force=True` пересобирает. «Объединить отчеты» (`core/report_merge.py`): книга на тип в `data/reports/_merged/` с листами `Метаданные`/`Данные`/`Ошибки` и колонкой `Источник`; открывается, в дерево не попадает.
- Форсирование (`config.force_update`, чек-бокс, подтверждение перед «Сохранить»/«Сформировать отчеты»): лёгкий — `build_reports(force=True)` пересобирает отчёты и удаляет устаревшие (`_drop_stale_reports`, если все источники в выделении); тяжёлый — `process_selected(force=True)` удаляет отчёты (`delete_reports_for_file`, с книгами) и данные, статус → `SAVED`, файл читается заново.
- Новый параметр `Controller` добавлять и в модульную обёртку в конце `api/controller.py` (её зовёт мост) — стережёт `test_bridge_passes_force_through_module_wrapper`. Эталоны: `golden_collect.py` → `РД/_golden/<метка>/`, сверка `golden_compare.py`; текущая метка `20261122_045816`.

## Открытые задачи (на следующую сессию)
- **Паритет PQ↔Python — закрыт** (2026-11-22): ВОР, СО, `Связь_ВОР_СО` и листы `Пересечение`/`Только_в_СО`/`Только_в_ВОР`/`Ошибки` совпали на 8 комплектах; правила сверки — в `docs/pq_parity.md`. Следующий шаг — этап 6 (или 7 как независимый), сначала план.
- **`pyOpenVBA` 6.6.0** стоит системным pip с `--target "%TEMP%\workai_venv\Lib\site-packages"` и в системный Python (в venv сломан pip и нет `pywin32_bootstrap.py`); COM-код и `make_so_template.py` — системным Python с тем же `PYTHONPATH`.
- **Этап 4 — CSV убран (2026-11-22):** данные только в `document_tables`/`document_rows`, `files.csv_path` удалена (схема v10); убраны `save_table_to_csv`, `ensure_csv`, `export_tables`, `open_csv`/`_ensure_csv`, флаги `--prune`/`--drop-db`, `tests/test_exports.py`; `core/exports.py` — только папка отчётов. Ключ: `КлючФайла` = `<ИдФайла>_table_<N>`, `ИдСтроки` = `<КлючФайла>|<Строка>`; в списке книги `ПутьФайла` → `КлючФайла`. `fnReadCsv.pq` мёртв. Эталон пересобран: `РД/_golden/20261122_045816`, старый удалён.
- **Этапы 6–9** — по `docs/rework_plan.md`: объединённые отчёты со сводной (6 — базовый вариант уже есть), чек-бокс `excel_postprocess` (7), версии алгоритмов/шаблонов и golden-тесты (8), КЖ и СВОР в новой схеме (9). Следующий шаг — этап 6 (или 7 как независимый).
- **Проверить в окне руками:** дерево `Комплект → Документы/Отчеты`, ссылки на документ и отчёт, иконка `▦` при сужении окна, повторный «Сформировать отчеты», «Объединить отчеты» (колонка `Источник`), форсирование и бейдж «Обработан».
- **Старые открытые пункты** (`status.md`): окно «Помещения…» вживую, «Сенная площадь. 4 подземный этаж.pdf», `Справочник помещений.xlsx` в БД, код здания ЕДЦ/ЗДЦ, 34 строки без пары в ВОР+СО, СВОР на ЭС1/СОУЭ 2/КСОБ, СДС (4/10 групп КЖ, 7/111 строк СВОР), `ДопФайлы\Схемы структурные`, уборка `data/_pq_work`.

## Power Query
- Шаблоны `PQ/ВОР|СО|ВОР+СО/шаблон *.xlsx` (`.xlsx` в `.gitignore`), запросы `.pq` рядом. Сборка: `scripts/make_so_template.py`, `scripts/make_vor_so_template.py`; ВОР правится через `scripts/pq_sync.py import/export` (pyOpenVBA, только `customXml/item1.xml`); книги правим как zip, не через openpyxl.
- Лист `ДанныеДокументов` — источник запросов вместо CSV (пишет Python: ключ файла, метаданные комплекта, шапки документа как есть); в шаблоны добавляет `scripts/make_data_sheet.py`, в книги — `query_builder._fill_data_sheet`. Пересобрали шаблон — прогоните `make_data_sheet.py`, иначе `Excel.CurrentWorkbook` упадёт. В таблице всегда есть строка 2 (пустая): книгу с таблицей из одной шапки Excel не открывает (`0x800A03EC`), стережёт `tests/test_data_sheet.py`.
- Стенд: сверочные книги собирать из `data/app.db` (`run_kit_check build` пишет только CSV — лист данных остаётся пустым); `pq_eval.ps1`/`dump_stand.ps1` принимают только относительные `-Out`/`-Stand`; COM-открытие книги иногда падает 0x800A03EC («Невозможно получить свойство Open класса Workbooks») — повторить после паузы.
- Оборванный `pq_eval` оставляет скрытый EXCEL («Excel is already running (pid N)») и блокирует автообновление в приложении («в системе открыт Excel»); с 2026-11-22 `Start-ExcelSession` убирает такой экземпляр сам: если через COM он `Visible = $false` и `Workbooks.Count = 0` — `Quit`, затем kill по pid из `Hwnd` (чужой скрипт может держать процесс и после `Quit`). Видимый Excel или Excel с книгами не трогается — прежний отказ. Листы книги сверяются обёртками `data/_pq_work/dump_sheet.ps1` / `dump_stand.ps1` (в `.gitignore`).
- Excel 2016: нет `Text.Middle`, `Text.BeforeDelimiter`, `Text.BetweenDelimiters`, `Text.Start`, `Table.Schema`, `Csv.Document` с `QuoteStyle`, 5-арг. `Table.AddIndexColumn`. Допустимы `Text.Split`, `Text.Range`, `Text.PositionOf`, `List.*`, `Table.Group`, `Table.UnpivotOtherColumns`.
- Книга ВОР+СО данных не обрабатывает: читает `ФайлBinary` из книг ВОР и СО, пути в таблице `Параметры`; сначала обновить и сохранить ВОР и СО. Модель и сводную пользователь добавляет в шаблоне вручную (пересборка их сотрёт). Включить «игнорировать уровни конфиденциальности».
- Связь ВОР+СО (ключи, режимы 1–7, допуск 0,5%, меры `СуммаВОР`/`СуммаСО`/`СтатусСвязи`/`СправочноСО`, лист `Ошибки`, правила ВОР и СО) — в `docs/vor_so.md`. Python-эталоны: `core/so_allocation.py` (сверен с `Связь_ВОР_СО.pq` через `scripts/compare_allocation.py`, 0 расхождений), `core/name_link.py` (связь по наименованию).
- Сводная строится через COM (`scripts/add_pivot.ps1`). Пересохранение шаблона в Excel стирает стиль даты в строке 2 листов `Пересечение`/`Только_в_СО`/`Только_в_ВОР` — после этого гонять `test_template_dates`.
- Сверка итогов — только скриптом `scripts/make_reconcile.py` (кнопки в окне нет).

## Штамп и разбор
- Штамп: `core/parsers/stamp_parser.py` (`STAMP_CELLS`, `SHIFT`, `read_table_rows`, профили full/short/unknown); номер и дата изменения — из верхней заполненной графы «Изм.» («Нов.»/«Зам.» → 0); расхождения штампа с именем файла парсер не правит, пишет в `discrepancies`.
- Типы: `core/doc_types.py` (`С`→`СО`, «Кабельный журнал»→`КЖ`); СВОР — отдельный тип, шифры стадий в `stage_codes`. `.doc` → `.docx` через Word COM.
- Шапки: `core/parsers/header_profiles.py` (`parse_table`, профили `cable_basic/section/pipes`, `generic`); блок «Проложен» не выгружается; имя уровня >15 символов усекается; пустой безымянный столбец отбрасывается; лишних колонок нет — всё сопоставляется со справочником.
- Автонумерация docx: `scripts/docx_fix_numbering.py` (стиль абзаца, прямой numPr важнее, numId=0 отключает; артефакт `--` режет `LIST_MARKER_RE`).
- Тесты штампа читают реальные документы из `РД/`: пути чинить, тесты не удалять; `vor_parsing_results.xlsx` должен быть закрыт в Excel.
- Бэкенд поиска: `core/search/`; описания — `docs/stage1.md`, `docs/stage2_4.md`, `docs/stage3.md`.

## Помещения и справочник
- Справочник зданий/этажей/помещений в `data/app.db` (`core/reference_store.py`, окно «Помещения…», `uid`, импорт/экспорт xlsx — `core/reference_exchange.py`); `spravochniki.xlsx` сам не обновляется. Подробно: `docs/rooms.md`.
- Экспликации PDF → `data/exports/Помещения.xlsx` (`scripts/rooms_to_excel.py`, AI только для файлов без текста; ключ `ASK_API_KEY` или `ai_api_key` в конфиге).
- Открыто: окно в приложении, «Сенная площадь. 4 подземный этаж.pdf», таблица `КЖ_Трассы_Атрибуты` со ссылками по `uid`.

## Состояние тестов
- Последний полный прогон: **528 passed, 2 skipped** (2026-11-22, 180 с — отказ от CSV: схема v10, ключ `ИдСтроки` на `ИдФайла`). Минус 11 тестов CSV-пайплайна (`test_exports.py` — 5, `ensure_csv`, `save_table_to_csv`, `open_csv`, `api_open_csv`, CSV-фолбэк `analyze_headers`, `_ensure_csv`), плюс `test_old_v9_db_loses_csv_path_and_keeps_rows`. Два пропуска — нет эталонов `АПТ` и СВОР ЭС2 в `test_numbering_fix.py`. Запуск: системный Python 3.11.9 с `PYTHONPATH=%TEMP%\workai_venv\Lib\site-packages` (в venv сломан `pytest.__main__`).
- После правок только в `ui/`: `node --check ui/js/app.js` + `tests/test_ui_contract.py`; полный — при изменениях `core/`, `api/`, `scripts/`, схемы БД.
- Что чем покрыто — `tests/README.md`; скрипты — `scripts/README.md`; бэклог — `docs/backlog.md`.
- Ручные проверки в окне: дерево, иконка данных, «Сформировать отчеты», «Объединить отчеты», чек-бокс форсирования; этап 7 (`excel_postprocess`) — впереди.

