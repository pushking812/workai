# ASK.md — заметки проекта workai

## Правила работы
- Правила взаимодействия — в `.clinerules`. Здесь только проектные решения и статус; файл держим короче 12 000 знаков.
- Тесты и запуск — в «Состоянии тестов» ниже; в чат — 1–2 строки, ответ заканчивать «Итог: …» (см. `tests/README.md`).

## Проект
- Структурирование БД строительных документов (ВОР, СО, СВОР, КЖ): Python, SQLite `data/app.db`, GUI на PyWebView (`ui/` → `api/webview_api.py` → `api/controller.py`).
- ТЗ: `ТЗ на db gui *.md` (этапы 1–6) и `ТЗ на переработку workai.md` — текущее направление. Разбор и план: `docs/rework.md`, `docs/rework_plan.md`.
- Эталонные docx — в `РД/`. CSV из пайплайна убран (2026-11-22): данные документа живут только в БД (`document_tables`/`document_rows`), книги запросов собираются из БД.
- Отложено: `apply_mapping` (`core/transformer/data_applier.py`), `generate_mapping_report`, порядок колонок и прогон 22 файлов КЖ, шаблоны КЖ и СВОР, этапы 5–6 старого ТЗ.

## Переработка
- **Приоритет №1 — паритет Python ↔ PQ** (`docs/pq_parity.md`): вывод Python совпадает с запросами. Стенд: `scripts/pq_vs_python.py`, `pq_eval.ps1`/`pq_refresh_check.ps1`/`run_kit_check.py`/`pq_sync.py`; модель `core/pq_model/`. Сверено на 8 комплектах (ВОР, СО, связь 34 колонки, листы) — 0 расхождений.
- Статус: паритет закрыт, PQ читает `ДанныеДокументов`, лист `Ошибки` пишет Python. Ключ после отказа от CSV — `ИдСтроки = <ИдФайла>_table_<N>|<Строка>`; пересверено: АПС Изм.1, АСПЗ, КСОБ — 0 расхождений.
- Решения: **одна** кнопка «Сформировать отчеты»; «Объединить отчеты» — отдельная, тип не выбирается; кнопок «Отчет ВОР+СО» и «Сформировать комплект» нет (`btn-kit` под запретом в `test_ui_contract`); сводную обновляет COM-сеанс при сборке (чек-бокс `excel_postprocess` не вводим); работа в `main`, коммиты по этапам; БД тестовая.
- Excel сверяет имя внешнего диапазона таблицы-запроса (`ExternalData_N`, `localSheetId` = номер листа) с `ref` таблицы; рассинхрон → книгу «лечат», удаляя `queryTables/queryTableN.xml` (COM: 0x800A03EC). `core/workbook.fill_table` правит и таблицу, и имя.
- Схема v10: `kits`, `document_tables`, `document_rows`, `reports`, `report_sources`, `links`, `resolutions`, `files.kit_id`; `files.csv_path` нет (`migrate_v10`); доступ — `core/documents_store.py`. Статусы: `SAVED`, `PROCESSED`, `PROCESSING`, `ERROR`, `HIDDEN`; причина — `error_message`, `meta_json.mapping_unresolved`.

- «Сохранить» → `core/documents_import.store_document` (`.doc` через Word) → строки в БД + `schemas.mapping_json`; `_already_saved` — по `document_tables`. Отчёт по документу (`core/document_report.py`): `Метаданные`, `Данные` (A — номер строки, 1 — оригинальная шапка, 2 — канонические роли), `Ошибки`.
- Дерево: шифр → `Изм.N` → `Комплект от <дата>` → `Документы` + `Отчеты`; имя документа — ссылка (Word), `▦` — данные, отчёт — ссылка; удаление отчёта — «только отчёт» / «с данными».
- «Сформировать отчеты»: выделенные документы → сохранить несохранённое → книги по комплектам `data/queries/<шифр>_Изм<N>_<дата>/` → отчёты в БД (`ВОР`, `СО`, `ВОР+СО`) → `PROCESSED`; готовые отчёты и КЖ/СВОР пропускаются, книги не открываются. «Объединить отчеты» (`core/report_merge.py`): книга на тип в `data/reports/_merged/` с колонкой `Источник`, открывается, в дерево не попадает.
- Форсирование (`config.force_update`, подтверждение перед «Сохранить»/«Сформировать отчеты»): лёгкий — `build_reports(force=True)` плюс `_drop_stale_reports`; тяжёлый — `process_selected(force=True)` удаляет отчёты (`delete_reports_for_file`, с книгами) и данные, статус → `SAVED`, файл читается заново.
- Новый параметр `Controller` — и в модульную обёртку в конце `api/controller.py` (стережёт `test_bridge_passes_force_through_module_wrapper`). Эталоны: `golden_collect.py` → `РД/_golden/<метка>/`, сверка `golden_compare.py` (метка `20261122_045816`).
- **Объединённые отчёты (2026-11-22, этап 6).** В книге `ВОР+СО` лист `Данные` — таблица связи (34 колонки + `Источник`, таблица `ДанныеОбъединённые`), `Сводная` строит `scripts/merged_pivot.ps1` (5 мер шаблона, компактный вид, фильтр `ШифрПроекта`); вызов — `Controller.merge_reports` + `excel_refresh.refresh_merged_pivots`, занятый Excel → `busy`. Прочие типы — прежние 3 листа. Сверено на АПС Изм.1: совпадение с книгой комплекта по ячейкам (57 строк, 4851).
- **Готовые книги (2026-11-22).** Листы-результаты пишет Python (`query_builder._fill_result_sheet` → `pq_model` + `workbook.fill_table`): `ФайлBinary` в ВОР/СО, `Связь_ВОР_СО`/`Пересечение`/`Только_в_СО`/`Только_в_ВОР`/`Ошибки` в ВОР+СО; `workbook.disable_refresh_on_load` снимает `refreshOnLoad` (запросы, соединения и `.pq` остаются). Столбцы листа берутся из таблицы шаблона — у query-таблиц в них `queryTableFieldId`, добавленные кодом столбцы Excel не открывает (0x800A03EC). При сборке `scripts/refresh_pivots.ps1` (`core/excel_refresh.refresh_pivots`) обновляет только модель и кэш сводной, query-таблицы не пересчитываются. Шаблоны `Пересечение` (8 вместо 9) и `Только_в_СО` (15 вместо 21) отстали от запросов.

## Открытые задачи (на следующую сессию)
- **Паритет PQ↔Python — закрыт** (2026-11-22): 8 комплектов, 0 расхождений, правила — `docs/pq_parity.md`.
- **Сеанс сводной (2026-11-22):** `scripts/refresh_pivots.ps1` + `excel_refresh.refresh_pivots`; `_refresh_kit_books` передаёт одну книгу `ВОР+СО` на комплект; `busy` — занятый Excel. Замеры: 33,7 с → ~10 с, сводная 4851 не меняется. Отброшено: модель из листа через COM (в Excel 2016 у `Model.ModelTables` нет `Add`) и проходной M-код (2356 против 4851). Статус в окне — «сводная в Excel — до минуты».
- **Следующие шаги:** замена сводной по умолчанию (отдельное согласование); шаблоны `Пересечение`/`Только_в_СО` прогоном запросов; этап 8 — версии и golden-тесты.
- **`pyOpenVBA` 6.6.0** стоит в `%TEMP%\workai_venv\Lib\site-packages` и в системный Python; COM-код и `make_so_template.py` — системным Python с тем же `PYTHONPATH`.
- **Этап 4 — CSV убран (2026-11-22):** данные только в `document_tables`/`document_rows` (схема v10), `files.csv_path` удалена; `fnReadCsv.pq` мёртв. Ключ: `КлючФайла` = `<ИдФайла>_table_<N>`, `ИдСтроки` = `<КлючФайла>|<Строка>`; в списке книги колонка `КлючФайла`. Подробности — `docs/rework_plan.md`, эталон `РД/_golden/20261122_045816`.
- **Этапы 8, 9** — по `docs/rework_plan.md`: версии алгоритмов/шаблонов и golden-тесты (8), КЖ и СВОР в новой схеме (9).
- **Проверить в окне руками:** дерево `Комплект → Документы/Отчеты`, ссылки на документ и отчёт, иконка `▦` при сужении окна, повторный «Сформировать отчеты», «Объединить отчеты», форсирование и бейдж «Обработан».
- **Старые открытые пункты** (`status.md`): окно «Помещения…» вживую, «Сенная площадь. 4 подземный этаж.pdf», `Справочник помещений.xlsx` в БД, код здания ЕДЦ/ЗДЦ, 34 строки без пары в ВОР+СО, СВОР на ЭС1/СОУЭ 2/КСОБ, СДС, `ДопФайлы\Схемы структурные`, уборка `data/_pq_work`.

## Power Query
- Шаблоны `PQ/ВОР|СО|ВОР+СО/шаблон *.xlsx` (`.xlsx` в `.gitignore`), запросы `.pq` рядом. Сборка: `scripts/make_so_template.py`, `scripts/make_vor_so_template.py`; ВОР правится через `scripts/pq_sync.py import/export` (pyOpenVBA, только `customXml/item1.xml`); книги правим как zip, не через openpyxl.
- Лист `ДанныеДокументов` — источник запросов вместо CSV (пишет Python: ключ файла, метаданные комплекта, шапки документа как есть); в шаблоны добавляет `scripts/make_data_sheet.py`, в книги — `query_builder._fill_data_sheet`. Пересобрали шаблон — прогоните `make_data_sheet.py`, иначе `Excel.CurrentWorkbook` упадёт. В таблице всегда есть строка 2 (пустая): книгу с таблицей из одной шапки Excel не открывает (`0x800A03EC`), стережёт `tests/test_data_sheet.py`.
- Стенд: сверочные книги собирать из `data/app.db`; `pq_eval.ps1`/`dump_stand.ps1` — только относительные `-Out`/`-Stand`; COM-открытие иногда падает 0x800A03EC — повторить после паузы.
- Оборванный `pq_eval` оставляет скрытый EXCEL («Excel is already running (pid N)») и блокирует автообновление в приложении; с 2026-11-22 `Start-ExcelSession` убирает такой экземпляр сам: `Visible = $false` и `Workbooks.Count = 0` → `Quit`, затем kill по pid из `Hwnd`. Видимый Excel или Excel с книгами не трогается — прежний отказ. Листы книги сверяются обёртками `data/_pq_work/dump_sheet.ps1` / `dump_stand.ps1` (в `.gitignore`).
- Excel 2016: нет `Text.Middle`, `Text.BeforeDelimiter`, `Text.BetweenDelimiters`, `Text.Start`, `Table.Schema`, `Csv.Document` с `QuoteStyle`, 5-арг. `Table.AddIndexColumn`. Допустимы `Text.Split`, `Text.Range`, `Text.PositionOf`, `List.*`, `Table.Group`, `Table.UnpivotOtherColumns`.
- Книга ВОР+СО данных не обрабатывает: читает `ФайлBinary` из книг ВОР и СО, пути в таблице `Параметры`; сначала обновить и сохранить ВОР и СО. Модель и сводную пользователь добавляет в шаблоне вручную (пересборка их сотрёт). Включить «игнорировать уровни конфиденциальности».
- Связь ВОР+СО (ключи, режимы 1–7, допуск 0,5%, меры, лист `Ошибки`, правила ВОР и СО) — в `docs/vor_so.md`. Python-эталоны: `core/so_allocation.py` (сверен с `.pq` через `scripts/compare_allocation.py`, 0 расхождений), `core/name_link.py`.
- Сводная строится через COM (`scripts/add_pivot.ps1`). Пересохранение шаблона в Excel стирает стиль даты в строке 2 листов `Пересечение`/`Только_в_СО`/`Только_в_ВОР` — гонять `test_template_dates`.
- Сверка итогов — только скриптом `scripts/make_reconcile.py` (кнопки в окне нет).

## Штамп и разбор
- Штамп: `core/parsers/stamp_parser.py` (`STAMP_CELLS`, `SHIFT`, `read_table_rows`, профили full/short/unknown); номер и дата изменения — из верхней заполненной графы «Изм.» («Нов.»/«Зам.» → 0); расхождения штампа с именем файла парсер не правит, пишет в `discrepancies`.
- Типы: `core/doc_types.py` (`С`→`СО`, «Кабельный журнал»→`КЖ`); СВОР — отдельный тип, шифры стадий в `stage_codes`. `.doc` → `.docx` через Word.
- Шапки: `core/parsers/header_profiles.py` (`parse_table`, профили `cable_basic/section/pipes`, `generic`); блок «Проложен» не выгружается; имя уровня >15 символов усекается; пустой безымянный столбец отбрасывается; всё сопоставляется со справочником.
- Автонумерация docx: `scripts/docx_fix_numbering.py` (стиль абзаца, прямой numPr важнее, numId=0 отключает; артефакт `--` режет `LIST_MARKER_RE`).
- Тесты штампа читают документы из `РД/`: пути чинить, тесты не удалять; `vor_parsing_results.xlsx` закрывать в Excel.
- Бэкенд поиска: `core/search/`; описания — `docs/stage1.md`, `docs/stage2_4.md`, `docs/stage3.md`.

## Помещения и справочник
- Справочник зданий/этажей/помещений в `data/app.db` (`core/reference_store.py`, окно «Помещения…», `uid`, импорт/экспорт xlsx — `core/reference_exchange.py`); `spravochniki.xlsx` сам не обновляется. Подробно: `docs/rooms.md`.
- Экспликации PDF → `data/exports/Помещения.xlsx` (`scripts/rooms_to_excel.py`, AI только для файлов без текста; ключ `ASK_API_KEY` или `ai_api_key` в конфиге).

## Состояние тестов
- Последний полный прогон: **545 passed, 2 skipped** (2026-11-22, 196 с). Новые: `test_merge_reports.py` (5) и `test_excel_refresh.py` (3 — `refresh_merged_pivots`). Пропуски — нет эталонов `АПТ` и СВОР ЭС2. Запуск: системный Python 3.11.9, `PYTHONPATH=%TEMP%\workai_venv\Lib\site-packages` (в venv сломан `pytest.__main__`).
- Живая проверка объединённой книги (АПС Изм.1): `merged_pivot.ps1` → 13–14 с, модель 57 строк, `Сводная` совпала с книгой комплекта по ячейкам (0 расхождений, 4851); повтор идемпотентен, занятый Excel — код 2.
- Живая проверка сеанса (АПС Изм.1, копия книги): `scripts\refresh_pivots.ps1` → `OK … 13,1 с`, сводная 4851 (как при полном пересчёте), `refreshOnLoad=0`, 5 queryTables/1 pivot/модель на месте, Excel не остался.
- После правок только в `ui/`: `node --check ui/js/app.js` + `tests/test_ui_contract.py`; полный — при изменениях `core/`, `api/`, `scripts/`, схемы БД. Статус окна («сводная в Excel — до минуты») проверен: `node --check` + `test_ui_contract` 4 passed.
- Что чем покрыто — `tests/README.md`; скрипты — `scripts/README.md`; бэклог — `docs/backlog.md`.

