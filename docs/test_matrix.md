# Тестовая матрица: поведение → тест

Этап 4 ТЗ `docs/REFACTORING_TZ.md`. Связь «наблюдаемое поведение → тест» по областям проекта. В скобках — число тестов, собранных из файла (`pytest --collect-only`, 2026-12-06). Сводка прогона и покрытие — `docs/testing_baseline.md`.

Статусы: **покрыто** — есть тест основного поведения и дополнения; **частично** — часть поведения не проверяется или тест пропускается; **пропуск** — тест есть, но сравнение не выполняется; **нет** — тестов нет.

## Основные области

| Область | Публичное поведение | Основной тест | Дополнительно | Статус |
|---|---|---|---|---|
| Разбор DOCX | таблицы, шапка, продолжение без шапки, слитые ячейки | `test_docx_parser.py` (18) | `test_header_profiles.py` (23), `test_continuation_headers.py` (9), `test_nested_tables.py` (8), `test_ditto.py` (6), `test_no_header_table.py` (2) | покрыто |
| Штамп | номер/дата изменения, расхождения с именем файла | `test_stamp_parser.py` (22) | `test_stamp_dates.py` (4), `test_latest_revision.py` (3), `test_filename_date_rule.py` (4) | покрыто |
| Тип документа | тип по штампу и по имени | `test_doc_types.py` (12) | `test_type_aliases.py` (4), `test_type_probe.py` (5) | покрыто |
| Автонумерация Word | нумерация Word → текст на копии | `test_numbering_fix.py` (6) | `test_numbering_shared_abstract.py` (1) | частично: 2 skip (нет файлов АПТ и СВОР ЭС2) |
| Заголовки и роли столбцов | канонические имена, синонимы, «в книгу / только в БД» | `test_header_profiles.py` (23) | `test_header_synonyms.py` (6), `test_synonyms_v4–v12` (14), `test_header_decisions.py` (10), `test_header_roles.py` (9), `test_column_rules.py` (7), `test_dictionary_file.py` (6), `test_exact_match.py` (4), `test_fuzzy_match.py` (9) | покрыто |
| БД: схема и версия | таблицы, `application_id`, отказ чужой схеме, очистка | `test_schemas_db.py` (4) | `test_db_version.py` (5), `test_schema_hash.py` (4), `test_documents_store.py` (8), `test_store_tables.py` (5), `test_reference_db.py` (8) | покрыто |
| Комплекты и шифры | ключ шифр + изм. + папка, дата комплекта | `test_kits.py` (16) | `test_kits_cipher.py` (3), `test_kits_homoglyph.py` (1), `test_ambiguous_versions.py` (3), `test_kit_books_lookup.py` (4) | покрыто |
| Поиск и очередь | скан папок, регистрация, остановка | `test_scanner.py` (5) | `test_scanner_lookalikes.py` (2), `test_folder_filters.py` (6), `test_search_manager.py` (6), `test_registrar.py` (5), `test_task_manager.py` (7) | покрыто |
| Импорт документа в БД | разбор → строки БД, `.doc` = `.docx` | `test_store_tables.py` (5) | `test_doc_converter.py` (7), `test_document_report.py` (8) | покрыто |
| Книги комплекта | сборка по типам, повтор — `reused`, `force` | `test_kit_report.py` (8) | `test_ready_books.py` (4), `test_report_sections.py` (4), `test_data_sheet.py` (2), `test_verify_kits.py` (8), `test_force_modes.py` (7) | покрыто |
| Сводная | уровни, «Итог по разделу», порядок строк | `test_pivot.py` (16) | `test_merge_reports.py` (14) | покрыто |
| Объединённые книги | листы, `Источник`, `Ошибки` по типам | `test_merge_reports.py` (14) | `test_data_sheet.py` (2) | покрыто |
| ВОР+СО и паритет PQ | таблицы `ФайлBinary`, листы, шапки, замечания | `test_pq_model.py` (37) | `test_sheets.py` (31), `test_sheets_shift.py` (6), `test_link_table.py` (7), `test_vor_so_build.py` (4), `test_vor_so_errors_sheet.py` (4), `test_vor_so_template.py` (9), `test_so_template.py` (4), `test_template_dates.py` (5), `test_query_builder.py` (8), `test_query_kits.py` (1), `test_excel_refresh.py` (11) | покрыто |
| Распределение СО и связь по имени | доли СО, режимы связи, подсказка сдвига | `test_so_allocation.py` (13) | `test_name_link.py` (6), `test_name_match.py` (15), `test_shift_hint.py` (3), `test_so_share.py` (5), `test_spec_in_name.py` (8), `test_so_collapse_label.py` (1), `test_key_without_date.py` (2) | покрыто |
| КЖ | колонки журнала, позиции `#2`/`#3`, повторы | `test_kzh.py` (27) | `test_svor_headers.py` (8), `test_cable_positions.py` (9) | покрыто |
| КЖ+СО | марка + сечение, бухты в метры, патч-корд | `test_cable_link.py` (37) | — | покрыто |
| КЖ-ПОМ, трассы, этап | помещения по коду, алиасы, этап из шифра | `test_route_rooms.py` (43) | `test_rooms_book.py` (9), `test_etap.py` (11) | покрыто |
| СВОР (консоль) | статус «по РД» против ВОР, цепочка редакций | `test_svor_link.py` (8) | `test_svor.py` (6), `test_svor_chain.py` (9), `test_make_links_report.py` (3) | покрыто |
| Окно и API | контракт id/вызовов, сценарии комплекта | `test_controller.py` (20) | `test_webview_api.py` (14), `test_webview_api_dialogs.py` (9), `test_ui_contract.py` (7), `test_viewer.py` (12), `test_preview.py` (13) | покрыто; вид окна — вручную |
| Правки из окна | словарь заголовков и роли столбцов, справочник помещений (добавить/изменить/удалить), выгрузка/загрузка xlsx, тексты ошибок ввода | `test_controller_edits.py` (12) | `test_header_decisions.py` (10), `test_column_rules.py` (7), `test_reference_exchange.py`, `test_reference_store.py` | покрыто |
| Папка результатов CLI | `data/exports/<имя_бд>` для `scripts/process_folder.py` | `test_exports.py` (2) | — | покрыто |
| Настройки | слои `settings.json` и `state.json`, флаги | `test_config.py` (9) | `test_settings_layers.py` (9) | покрыто |
| AI-клиент | Ask API и DeepSeek, кэш, ошибки | `test_ai_client.py` (16) | `test_ai_check_list.py` (1) | покрыто (сеть подменяется) |
| Версии книг | `template_version`, `algorithm_version`, блокер | `test_versions.py` (9) | `test_kit_report.py` (8) | покрыто |
| PDF-экспликации | сверка с ручным CSV, запись xlsx | `test_rooms_to_excel.py` (2) | — | частично: `parse_pdf` и OCR без покрытия (решение 06.12 — в бэклог) |
| Golden-эталон книг | пересборка из БД = эталон (query-книги); эталон из продукта — для compare | `test_golden.py` (5: 2 passed, 3 skip) | `test_golden_compare.py` (12) | **частично**: compare 12 passed; `test_golden` — `skip` на эталоне из продуктовых книг (эталон из query-книг собирает владелец) |

## Негативные сценарии (ТЗ §4)

| Сценарий | Где проверено |
|---|---|
| Пустой комплект или пустой набор данных | `test_sheets.py` (пустой комплект), `test_kit_report.py`, `test_reconcile_totals_empty_link.py` |
| Повторный запуск и идемпотентность | `test_kit_report.py` (`reused`), `test_force_modes.py`, `test_db_version.py`, `test_task_manager.py` |
| Пустая связь или лист | `test_reconcile_totals_empty_link.py`, `test_merge_reports.py` |
| Нечисловые и «сложные» объёмы | `test_pq_model.py` (разбор `КолВо`), `test_so_allocation.py`, `test_number_clean.py` |
| Отсутствующие обязательные поля | `test_store_tables.py` (`mapping_unresolved`), `test_documents_store.py` |
| Конфликты номеров и наименований | `test_sheets.py` (дубли, много ВОР на пункт), `test_kzh.py` (повторы обозначений) |
| Несовместимые идентификаторы и ключи | `test_link_table.py` (ключ без даты), `test_cable_link.py` (HF ≠ FRHF) |
| Внешние библиотеки (Excel, Word, сеть) | `test_excel_refresh.py`, `test_doc_converter.py`, `test_ai_client.py` — подменяются |
| Экранирование и недопустимые знаки | `test_pq_model.py` (`ЛистыРД`/`NППРДСО`), `test_link_table.py` |
| Ошибки ввода в правках из окна | `test_controller_edits.py` (дубль кода, пустой код, неверный «наземный/подземный», последний синоним, чужое имя, битый xlsx), `test_column_rules.py` |

## Что осталось без теста

- `scripts/make_reconcile.py`, `scripts/reconcile_to_xlsx.py` — тестов нет (в `docs/backlog.md`).
- DAX-меры модели ВОР+СО — применяются `scripts/apply_model_measures.ps1`, проверка в Excel вручную.
- JS окна — только контракт `test_ui_contract.py`; поведение проверяется ручным просмотром.
- `core/rooms_pdf.py` — разбор PDF и OCR (см. `docs/testing_baseline.md`).

