# Этап 3. Поиск файлов и фоновые задачи

Бэкенд для GUI без самого интерфейса: поиск `.docx`/`.doc` в потоках,
регистрация найденных файлов, фоновое сохранение и подготовка. Интерфейс
вызывает только `api/controller.py`.

> Переработка (этап 2, 2026-11-21): «Подготовка» и статусы `READY`/`NEEDS_MAPPING`
> удалены, `prepare_selected`/`prepare_files` больше нет. Документ сохраняется
> сразу с канонизированными строками в `document_tables`/`document_rows`;
> несопоставленные заголовки пишутся в `error_message` и
> `meta_json.mapping_unresolved`. Ниже — исходное описание этапа.

## Структура

| Файл | Назначение |
|---|---|
| `core/statuses.py` | `FileStatus` (хранится в `files.status`: SAVED, PROCESSING, PROCESSED, ERROR, HIDDEN) и `UiStatus` (FOUND, EXISTS, VARIANTS — только для отрисовки, в БД не пишутся) |
| `core/search/scanner.py` | `scan_files(dirs, mask, should_stop)` — генератор путей `.docx` и `.doc` |
| `core/search/manager.py` | `SearchManager`: `start_search(dirs, mask, on_file)`, `stop_search`, `wait`, `get_status`, `get_instance`. `on_file` вызывается в потоке поиска, ошибки собираются в `errors` |
| `core/search/registrar.py` | `FileRegistrar(db_path, stamp_reader)` — обработчик `on_file`: читает штамп, определяет версию; соединение SQLite открывается на каждый файл. NEW и NEW_VERSION → FOUND, ALREADY_EXISTS → EXISTS, NEW_VARIANT → VARIANTS |
| `core/search/tasks.py` | `TaskManager(db_path, saver)`: `save_files`, `stop`, `wait`, `get_status`. Сохранение по умолчанию — `core/documents_import.store_document` (данные в БД) + временный CSV |
| `api/controller.py` | `Controller` и модульные функции `start_search`, `stop_search`, `get_status`, `get_files`, `process_selected`, `open_document_data`, `delete_document_data` (общий экземпляр через `get_controller`) |

## Поток работы

1. `start_search(папки, маска, background_mode)` — запуск поиска; повторный
   запуск во время работы возвращает `already_running`.
2. `get_status()` — прогресс поиска (с `files_per_sec`) и состояние задач.
3. `get_files()` — файлы из БД и найденные поиском с UI-статусами.
4. `process_selected(ids)` — «Сохранить»: фоновый разбор выбранных файлов,
   результат — строки в `document_tables`/`document_rows`.
5. `open_document_data(id)` — книга отчёта по документу (`Метаданные`, `Данные`,
   `Ошибки`); `delete_document_data(id)` — удалить сохранённые данные, статус
   возвращается в «Новый».

## Word COM в потоках

Для `.doc` в `core/doc_converter.py` вызываются `pythoncom.CoInitialize` и
`CoUninitialize`. Без них конвертация в фоновом потоке молча возвращала
`None`, и файл получал `UNSUPPORTED`. Проверено на реальном `.doc`.

## Тесты

148 тестов в `tests/` (новые: `test_scanner.py`, `test_search_manager.py`,
`test_registrar.py`, `test_task_manager.py`, `test_controller.py`, в том числе
остановка долгого поиска).
