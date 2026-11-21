# Тесты проекта

Запуск из корня проекта, из venv (`%TEMP%\workai_venv`), без ключа `-I` (с ним пакеты проекта не находятся):

    $env:PYTHONUTF8=1; & $env:TEMP\workai_venv\Scripts\python.exe -m pytest -q

Один файл: `... -m pytest -q tests/test_so_share.py`. Последний прогон (2026-11-21, этап 5): 471 прошли, 2 пропущены (нет эталонов `АПТ` и СВОР ЭС2 в `test_numbering_fix.py`); прогон шёл группами файлов из-за ограничения окна команд в 30 с.

Excel и Word тесты не запускают: обращение к ним подменяется. Часть тестов читает реальные документы из `РД/` (поиск по имени); если файла нет, тест пропускается или падает с понятным сообщением. Не удаляйте такие тесты, чините пути.

## Что чем покрыто

### Парсер документов и штамп
- `test_docx_parser.py` — таблицы DOCX, шапки, CSV, сквозной `process_folder`.
- `test_stamp_parser.py`, `test_stamp_dates.py`, `test_latest_revision.py`, `test_filename_date_rule.py` — штамп, дата выпуска, номер изменения, дата в имени файла.
- `test_header_profiles.py`, `test_continuation_headers.py`, `test_no_header_table.py`, `test_ditto.py`, `test_number_clean.py`, `test_svor_headers.py` — профили шапок, продолжение таблиц, `- // -`, очистка номеров, СВОР.
- `test_numbering_fix.py`, `test_numbering_shared_abstract.py` — автонумерация Word.
- `test_doc_types.py`, `test_type_aliases.py` — тип документа по штампу и имени.

### База, справочник заголовков, сопоставление
- `test_schemas_db.py`, `test_schema_hash.py`, `test_header_synonyms.py`, `test_synonyms_v4.py` … `test_synonyms_v7.py`, `test_header_decisions.py` — схемы, синонимы заголовков и миграции.
- `test_exact_match.py`, `test_fuzzy_match.py` — точное и нечёткое сопоставление заголовков.
- `test_hasher.py`, `test_registrar.py`, `test_exports.py`, `test_config.py` — хэши и версии, регистрация файлов, выгрузка БД в CSV, настройки.

### Поиск файлов, комплекты, задачи, интерфейс
- `test_scanner.py`, `test_scanner_lookalikes.py`, `test_folder_filters.py`, `test_search_manager.py` — поиск файлов.
- `test_kits.py`, `test_kits_cipher.py`, `test_kits_homoglyph.py`, `test_ambiguous_versions.py` — комплекты и шифры.
- `test_task_manager.py`, `test_controller.py`, `test_webview_api.py` — очередь задач, API-слой и мост PyWebView.

### Power Query и книга ВОР+СО
- `test_query_builder.py`, `test_query_kits.py`, `test_vor_so_build.py` — кнопка «Сформировать запросы» (по типам документов и режим ВОР+СО).
- `test_so_template.py`, `test_vor_so_template.py`, `test_template_dates.py` — структура шаблонов СО и ВОР+СО, формат `ДатаИзм`.
- `test_so_allocation.py` — эталонный алгоритм распределения объёма СО (`core/so_allocation.py`): допуск 0,5%, режимы связи, случаи СОУЭ 1 и 2.
- `test_so_share.py`, `test_key_without_date.py`, `test_name_match.py`, `test_shift_hint.py`, `test_so_collapse_label.py`, `test_spec_in_name.py` — тексты запросов `.pq` и правила в них: доля СО, ключ с датой и без неё, связь по наименованию, подсказка о сдвиге ссылки, метка примечания при склейке СО, позиции СО в наименовании ВОР.
- `test_excel_refresh.py` — автообновление книг (`core/excel_refresh.py`), Excel подменяется.
- `test_reconcile_report_api.py` — кнопка «Отчет ВОР+СО» (`Controller.reconcile_report`), скрипт отчёта подменяется.
- `test_reconcile_totals_empty_link.py` — `reconcile_totals.py` на книге с пустым листом `Связь_ВОР_СО` (одна пустая ячейка): суммы берутся из сводной.
- Сверка Python-эталона с запросом `Связь_ВОР_СО` на реальных комплектах делается скриптом `scripts/compare_allocation.py`, не pytest.

### Помещения, справочник, AI, СВОР и КЖ
- `test_rooms_to_excel.py` — разбор экспликаций и сводный Excel; `test_ai_client.py`, `test_ai_check_list.py` — клиент Ask API (сеть подменяется) и список на проверку.
- `test_reference_store.py` — справочник в БД: правила удаления и смены кода, дубли, `uid`, площадь. `test_reference_exchange.py` — выгрузка и загрузка xlsx, перенос экспликаций, прочерк как пусто, алиас `ЗДЦ`/`ЕДЦ`.
- `test_svor.py`, `test_svor_link.py`, `test_svor_chain.py`, `test_cable_link.py`, `test_make_links_report.py` — СВОР (статус по числам, связь с ВОР, цепочка изменений), КЖ–СО и отчёт связей.
- Последний полный прогон: 418 прошли, 2 пропущены.

### Переработка (ТЗ 2026-11-21)
- `test_document_report.py` — книга отчёта по документу. Структура листа `Данные` проверяется по шапке документа, а не по константам кода: `["Строка"] + headers` (ровно одна служебная колонка), регресс-тест «нет колонки № п/п, если номер пункта уже есть в документе (`Поз.`)», порядок значений и пустые строки, плюс тест на реальном документе из `РД/` — колонки сверяются с шапкой, которую вернул парсер.
- `test_store_tables.py` — разбор документа в БД: канонические роли заголовков, пустые строки и сомнительные `№ п/п` сохраняются, разбор без таблиц даёт ошибку, несопоставленные заголовки уходят в `meta_json.mapping_unresolved`.
- `test_document_report.py` — книга отчёта по документу: лист `Метаданные` (разделы Документ, Штамп, Комплект, Обработка, Схема шапки, Таблицы, Метаданные JSON), лист `Данные` (оригинальная и каноническая шапка, пустые строки), лист `Ошибки`; путь по шифру комплекта; без данных — ошибка с понятным сообщением.
- `test_task_manager.py` — сохранение пишет строки в БД, `ERROR` повторяется, документ с данными не сохраняется заново, комплект проставляется; ошибка одного файла не останавливает очередь.
- `test_golden_compare.py` — golden-сверка книг: значения и порядок строк, стили не влияют; сбор эталонов в `РД/_golden/`. Если эталон собран, сверяет его с книгой из `data/queries`, иначе `skip`.
- `test_migrate_v9.py` — схема БД v9: новые таблицы, миграция старой базы без потери записей, повторный запуск миграции.
- `test_documents_store.py` — комплекты в БД, сохранение и чтение таблиц/строк (пустые строки и нумерация сохраняются), отчёты с ключом `(kit_id, report_type, source_document_ids)`, связи, решения, очистка данных документа.
- `test_ui_contract.py` — договор UI ↔ бэкенд: все вызовы `api().X()` из `app.js` есть в `api/webview_api.py`, все id из `$("…")` есть в `ui/index.html`, удалённые кнопка «Отчет ВОР+СО» и диалог режимов не вернулись.
- `test_controller.py` — комплекты (`kit_id`), `get_files` с `kits`/`reports`/счётчиками, открытие и удаление отчётов, режим по типам, CSV из БД; **«Сформировать отчеты»**: два комплекта → 6 отчётов (`ВОР`, `СО`, `ВОР+СО` на комплект), документы `PROCESSED`, повторный запуск — `reused` без пересборки, `force` — пересборка, КЖ/СВОР пропускаются молча; **«Объединить отчеты»**: группировка по типам, листы `Метаданные`/`Данные`/`Ошибки`, колонка `Источник`, книги открываются.
- `test_force_modes.py` — force-режимы (этап 5): настройка `force_update` (по умолчанию `False`, не-bool отбрасывается); `TaskManager.save_files(force=True)` ставит в очередь документ с готовыми данными; `process_selected(force=True)` удаляет отчёты-источники и их книги, стирает данные и перечитывает документ (статус `SAVED`), без `force` ничего не трогает; `build_reports(force=True)` удаляет отчёт, который новый план не пересоберёт, и не трогает отчёт по невыделенному документу.

## Какой прогон когда
- Правки только в `ui/` (разметка, стили, JS без новых вызовов API): `node --check ui/js/app.js` + `pytest -q tests/test_ui_contract.py` (секунды). Полный прогон не нужен.
- Правки в `api/`, `core/`, `scripts/` или схеме БД: полный `pytest -q` (около 2,5–3 минут).
- Перед коммитом, который меняет поведение backend, полный прогон обязателен; для GUI — достаточно точечных проверок и ручного просмотра окна.

## Чего нет
- Нет тестов для `scripts/make_reconcile.py` и `reconcile_to_xlsx.py`; `reconcile_totals.py` покрыт только случаем пустого листа связи (в бэклоге).
- Запросы `.pq` проверяются по тексту и на синтетике; настоящее обновление в Excel делают скрипты `scripts/pq_refresh_check.ps1`, `scripts/run_kit_check.py`, а не pytest.
- Меры модели ВОР+СО (DAX) тестами не проверяются: их применяет `scripts/apply_model_measures.ps1`, проверка в Excel вручную.
