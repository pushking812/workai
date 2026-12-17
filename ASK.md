# ASK.md — постоянная память проекта workai

Коротко: назначение, карта, команды, инварианты, состояние.

## Проект
БД строительных документов (ВОР, СО, СВОР, КЖ) на Python + SQLite; окно на PyWebView. Поток: `.docx` → разбор → БД → книги Excel. План — `docs/rework.md`/`rework_plan.md`: этапы 1–8, 10, 11 сделаны; этап 9 — КЖ готов, СВОР отложен.

## Карта каталогов
- `ui/` → `api/webview_api.py` → `api/controller.py` → `core/` (алгоритмы).
- `core/parsers/` — DOCX, шапки, штамп; `core/pq_model/` — эталон ВОР+СО; `scripts/` — единственный путь к Excel и PQ (`pq_*`, `run_kit_check.py`, `verify_kits.py`).
- `PQ/` — шаблоны и `.pq`; `РД/` — документы; `data/` — БД и книги (`РД/`, `data/` вне git).

## Команды
- Окно: `python main.py` (venv `%TEMP%\workai_venv`; если пуст — системный Python 3.11).
- Полный прогон: `python -m pytest -q` (~3 мин); точечно — файл из `tests/`; только `ui/` — `node --check ui/js/app.js` + `tests/test_ui_contract.py`.

## Инварианты
- Данные документа только в БД (`document_tables`/`document_rows`), CSV нет.
- Книги и запросы — через `scripts/`; книги правим как zip или `pq_sync.py`, не openpyxl; свой COM-код не пишем.
- Продукт отчётов — Python (`core/kit_report.py`); стенд PQ заморожен, эталон сверки — вывод PQ; расхождение только с записью «прав PQ / прав Python».
- Готовность книги: `template_version = "python"` + `algorithm_version` (`core/versions.py`): ВОР `3`, СО `5`, ВОР+СО `15`, КЖ `9`, КЖ+СО `10`, КЖ-ПОМ `4`.
- Книги — `data/reports/kits/<шифр>_Изм<N>_<дата>/<тип>_<штамп>.xlsx`, объединённые — `data/reports/_merged/`; листы `Метаданные | Данные | Сводная | Ошибки` (+профильные).
- Комплект = шифр + номер изменения + папка; дата — мода дат штампов папки (`refresh_kit_date(s)`), при равенстве поздняя.
- Схему БД меняем пересборкой (`core/database.py`; `init_db` отклоняет чужой `user_version`); справочник — `data/reference.db` (`ATTACH` как `app`).
- Настройки: `settings.json` (git) — пути, типы, алиасы, `ui.*`; ключи AI и `viewer_geometry` — `%APPDATA%\workai\state.json`. Документные БД и документы — вне git; `data/reference.db` — в git.

## Состояние на 17.12.2026
- 17.12: очередь «Сохранить» очищает ошибки в начале нового пакета (`TaskManager.save_files`) — раньше окно после каждого «Сформировать отчеты» показывало ошибки прошлых пакетов (документ 770, уже сохранённый).
- 17.12: сохранение документа с сетевого диска — краткий сбой (`WinError` 51/53/59/64/67/121/1231) повторяется через 1 и 3 с (`documents_import._read_tables`), после 3 попыток — сообщение «сетевой диск не ответил… сохраните ещё раз».
- 17.12 (КЖ 9): несколько журналов в комплекте (СКС) — уровень журнала в `Сводной` (наименование из штампа), в объединённой — уровень комплекта; `Метаданные` всех книг — штамп целиком (`kit_rows.STAMP_HEADER`); предупреждение о версии в нескольких файлах — по типу, с последствиями; синонимы `КабельПровод|Марка/ДлинаМ` без «по проекту» (СКС I этап, нужен пересохранённый документ) — `docs/kzh.md`.
- 16.12: сетевой диск → `MemoryError` в pywebview: опрос `poll()` не накладывается (`pollBusy`, `ui/js/app.js`), `Controller.get_files` отдаёт `found` только `{file_id, ui_status}` без `os.stat`, `SearchManager.found_paths` убран.
- 12.12: GUI — в области «Выделить все» настройка «Только актуальные» (комплекты с максимальным номером изменения в шифре; отчёты — по `kit_id`, объединённые не выделяются) — `docs/backlog.md`.
- 12.12 (проба `КЖ+ОБ`, чтение): `scripts/equipment_check.py` → `data/exports/probes/КЖ_Оборудование.xlsx`; 21 426 обозначений в концах трасс: точная пара с СО 15,1 %, «шкаф проекта» 37,0 % (код помещения сверен со справочником), «только в КЖ» 45,8 %; строк журнала с парой 24,3 %. Книги нет — `docs/kzh.md` § «КЖ+ОБ».
- 12.12: `data/reference.db` (12/36/683, 143 КБ) в git — без него `КЖ-ПОМ` не собирается (`docs/rooms.md` §2).
- 11.12 (СО 5, ВОР+СО 15, КЖ+СО 10): строки-продолжения наименования СО дописываются к пункту; (СО 4, ВОР+СО 14, КЖ+СО 9): `Раздел` — серия заголовков вкладывается через « | » (вариант A), `РазделНПП` — номер на каждый уровень, в `Данные` ВОР+СО добавлены три `СО_*` поля — `docs/pq_parity.md`.
- 06.12 (ВОР+СО 12–13): словарь «работа без ссылки» (справочно), причина группового сдвига по СО предыдущего изменения (`sheets._shift_cause`); golden — `РД/_golden/20261205_173408`.
- 06.12: этапы 1–8 ТЗ закрыты (baseline, архитектура, матрица тестов, покрытие 89 %); БД v12 без миграций; мёртвые таблицы удалены (бэкап `app_before_legacy_drop_20261206_135604.db`); документы 5 комплектов `РД/` в git (33 файла, 12,7 МБ).
- БД v12; `ref_rooms.stage` — этап помещения (`core/etap.py`, окно не показывает).
- КЖ: трассы, коды позиций `#2`/`#3`, повторы обозначений; КЖ+СО — ключ «марка без сечения» (HF ≠ FRHF), бухты в метры; КЖ-ПОМ — помещения по этапу документа; остаток трасс 0 (`core/route_rooms.py`).
- ВОР+СО: замечания свёрнуты 1575 → 437, лист `Сводка`, колонка `Важность`.
- Открытые пункты — `docs/backlog.md`; новые задачи — по «да». Следующий шаг: тесты правил замера `КЖ+ОБ`, затем `core/equipment*.py` и книга `КЖ+ОБ` (по «да»); пересборка книг `ВОР+СО` в. 15 и golden — владелец.

## Тесты
- 17.12 (КЖ 9, штамп, очередь «Сохранить», сетевой повтор): `node --check ui/js/app.js`; полный `pytest -q` — **941 passed, 10 skipped, 0 failed** (venv пуст, системный Python 3.11); пропуски — golden по версии, нет эталонов (`tests/README.md`).

## Куда идти (задача → начальные файлы)

| Тип задачи | Начальные файлы |
|---|---|
| GUI/API | `ui/index.html`, `ui/js/app.js`, `api/webview_api.py`, `api/controller.py` |
| DOCX, штамп, шапки, тип | `core/documents_import.py`, `core/doc_converter.py`, `core/doc_types.py`, `core/parsers/*` |
| БД, комплекты, книги отчётов | `core/database.py`, `core/documents_store.py`, `core/kits.py`, `core/kit_report.py`, `core/report_book.py`, `core/pivot.py` |
| ВОР+СО, КЖ+СО, КЖ-ПОМ | `core/so_allocation.py`, `core/name_link.py`, `core/pq_model/*`, `core/kzh.py`, `core/cable_link.py`, `core/rooms_book.py` (+ `docs/vor_so.md`, `docs/kzh.md`) |
| Справочник, трассы, этап, PQ | `core/reference_store.py`, `core/route_rooms.py`, `core/etap.py`, `core/query_builder.py`, `scripts/pq_sync.py` (+ `docs/rooms.md`, `docs/pq_parity.md`) |
| Тесты и проверки | `tests/README.md` + тесты подсистемы |

Карта для AI — `AGENTS.md` (область → модуль → тест).

## Профильные документы
- План и итог переработки: `docs/rework.md`, `docs/rework_plan.md`, `docs/refactoring_report.md`; открытые задачи и причины замечаний — `docs/backlog.md`, `docs/error_reasons.md`.
- Подсистемы: `docs/rooms.md`, `docs/kzh.md`, `docs/vor_so.md`, `docs/pq_parity.md`, `docs/header_roles.md`; память/контекст — `docs/ai-token-context.md`.
- Тесты: `tests/README.md`, baseline — `docs/testing_baseline.md`, матрица — `docs/test_matrix.md`, архитектура — `docs/ARCHITECTURE.md`, скрипты — `scripts/README.md`.