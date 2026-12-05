# ASK.md — заметки проекта workai

## Правила работы
- Правила — в `.clinerules`; здесь решения и статус (<12 000 знаков). Ответ — «Итог: …».

## Проект
- БД строительных документов (ВОР, СО, СВОР, КЖ): Python, SQLite `data/app.db`, GUI PyWebView (`ui/` → `api/webview_api.py` → `api/controller.py`); ТЗ — `ТЗ на переработку workai.md`.
- План — `docs/rework.md`, `docs/rework_plan.md`: сделаны 1–8, 10, 11; этап 9 — КЖ сделан, СВОР отложен (01.12).
- Эталоны docx — `РД/`; данные документа — только в БД (`document_tables`/`document_rows`), CSV убран; отложено `apply_mapping`, СВОР, этапы 5–6 ТЗ.

## Настройки
- **Два слоя:** `settings.json` в корне (git: `root`, `kits`, типы, алиасы, флаги, `ui.sort`/`ui.expanded`); `%APPDATA%\workai\state.json` (`WORKAI_STATE_DIR`): `ai_api_key`, `deepseek_api_key`, `viewer_geometry`.
- **AI (01.12):** `core/ai_client.py` — провайдеры `ask` (Ask API, принимает файлы) и `deepseek` (OpenAI-совместимый: `ai_base_url`, `ai_model`, `ai_reasoning`); ключи `ASK_API_KEY`/`DEEPSEEK_API_KEY`; у DeepSeek API только `deepseek-flash`/`deepseek-v4-pro` (Cline CLI реально шлёт `deepseek-flash`, «V4.1 Flash 1017» — подпись каталога, `…-1017` даёт 400); помещения зовут `ask_api`.
- **Словарь — `dictionary.json` (git, 30.11):** 29 имён / 89 синонимов вместо таблиц БД; `core/header_dictionary.py` (файл, кэш по mtime, `removed`, `WORKAI_DICTIONARY`); из `core/database.py` убраны `seed_dictionary`/`migrate_synonyms_v*`.
- `root`/`directories` — относительно корня клона (`РД\…`), `load_config` отдаёт абсолютные. Риски: правки `settings.json`/`dictionary.json` на двух ПК конфликтуют; `ui.expanded` пишется в tracked-файл.

## Переработка
- **Код отчётов:** стенд — `core/query_builder.py` + `PQ/` + `data/queries`; продукт — `core/kit_report.py`; общее — `core/kit_rows.py`, `core/report_book.py`, `core/pivot.py`, `report_merge.py`; паритет — `docs/pq_parity.md`.
- **Книги:** `data/reports/kits/<шифр>_Изм<N>_<дата>/<тип>_<штамп>.xlsx`; листы `Метаданные | Данные | Сводная | Ошибки` (+листы диагностики у ВОР+СО); `Метаданные.Документ` — `files.path`; объединённые — `data/reports/_merged/<тип>_<штамп>.xlsx` (+`Источник`; у `КЖ+СО` — `Итоговая`).
- **`Ошибки` объединённых книг (01.12):** шапка книги комплекта типа + `Источник`; ВОР/СО — замечания документов, КЖ — + повторы обозначений, `ВОР+СО` — 12 колонок `sheets.ERROR_COLUMNS`, `КЖ+СО` — `cable_link.error_rows`; пусто — шапка + «Замечаний нет».
- **Сводная:** уровни по `Раздел` (`summaryBelow=false`), «Итог по разделу …»/«Общий итог»; порядок и `Пункт` — как в документе; шапки: ВОР/СО `Пункт | Названия строк | Сумма…`, КЖ `Названия строк | Длина, м | Строк`, `КЖ+СО` — КЖ/СО/разница/пар; комплект СО («… в составе:») — уровень с объёмом, пункты ниже, без итога.
- **КЖ:** `core/kzh.py`; подколонки трассы клеятся ` / ` (`join_roles`), раздел тянется вниз; сводная — раздел → тип кабеля → марка и жильность; позиции — `core/parsers/cable_positions.py`, `Код позиции` (`#2`, `#3`), повторы — на `Ошибки`; продолжение без шапки берёт `keep`/`hierarchical`.
- **`КЖ+СО`:** `core/cable_link.py` (пары, `SHEETS`, `LINK_COLUMNS`; ключ — марка без сечения, HF ≠ FRHF; пустой тип — `mark_from_name`); листы `Метаданные | Данные | Итоговая | Сводная | Пересечение | Только_в_СО | Только_в_КЖ | Ошибки`; `Данные` — КЖ × СО (`СО_*`, `Статус | Режим | КлючСО`); в.7: бухты СО → метры (`so_meters`), режим «марка»; в.8: патч-корд без пары — «патч-корд, шт.».
- **`КЖ-ПОМ` (05.12, в. 1, без коммита):** `core/rooms_book.py` — `Данные` (строки КЖ + помещение/статус концов, `route_rooms`), `Сведение` (только найденные помещения: строка считается в помещении раз, длина — раз, итога нет), `Ошибки` (только «не найдено»/«неоднозначно», «кода нет» не ошибка); книга только при наличии `data/reference.db` (`kit_report.room_book_available`, иначе план комплекта не зациклится), объединённая — `report_merge.UNMERGED_TYPES` → `skipped`. Замер `ЕСТ-ПМ-80825-Р-2-СКС` Изм1: 1214 строк, 14 помещений, 1000 «не найдено» (ЗДЦ Э3/Э4).
- **БД v12:** `kits` (`UNIQUE(code, revision, folder)`, `kit_date` — мода дат штампов), `document_tables`, `document_rows`, `reports`, `report_sources`, `links`, `resolutions`, `files.kit_id`; статусы `SAVED/PROCESSED/PROCESSING/ERROR/HIDDEN`; схему меняем пересборкой БД.
- **Окно:** шифр → `Изм.N` → `Комплект от <дата>` → `Документы` + `Отчеты`; «Сформировать отчеты» — сохранение → книги → БД → `PROCESSED` (готовые пропускаются); force: `build_reports(force=True)` + автоочистка либо `process_selected(force=True)`.
- **Комплект = папка:** ключ — шифр + номер изменения из пути + папка; дата комплекта — мода дат изменения документов папки (при равенстве — поздняя); `documents_store.refresh_kit_date(s)`.
- **Готовность:** `template_version = "python"`, `algorithm_version` из `versions.ALGORITHM_VERSIONS` (ВОР/СО `3`, КЖ `8`, `ВОР+СО` `11`, `КЖ+СО` `8`); `drop_stale_reports` (`chk-drop-stale`); тесты пишут книги в tmp.
- **Подсказка пары по марке (03.12, `ВОР+СО` в. 4):** на `Ошибки` у «нет ссылки на СО» в `Пояснение` — «Возможная пара в СО по марке и сечению: п. N …» (`name_link.mark_hints`, `sheets._no_so`); связи и суммы не меняются; правило только в Python, в `.pq` его нет.
- **`ВОР+СО`: `Сводка` и `Ошибки` для человека (03.12, в. 5–9, `d692b1b`):** только Python (стенд PQ прежний), связи/суммы не меняются. `Сводка` перед `Ошибки`: паспорт `Блок | Показатель | Значение` + «Заключение» (`_conclusion`), в объединённые книги не добавлена. `Ошибки`: 13-я колонка `Важность` (`IMPORTANCE_BY_TYPE`, неизвестный — «проверить»), сортировка; `_merge_by_point` (одна запись на пункт СО), `_collapse` (`COLLAPSE_BASIS`, >5 и >30%), `_collapse_info`, `_volume_notes`, `_duplicate_vor_note`; 1575 замечаний → 437 (100/225/112). Причины — `docs/error_reasons.md`.
- **Ссылки ВОР:** `core/pq_model/references.py` — спецификация по «.СО» и короткой «.С» (`spec_position`), зеркало `.pq`; меняются `NППРДСО`/`ЛистыРД`, данные не пересохраняются.
- **Прочее:** `header_roles`/`column_rules`; «Типы документов…» → `core/type_probe.py`.

## Power Query
- Шаблоны `PQ/…` (`.xlsx` в `.gitignore`), запросы `.pq` рядом; правка — zip и `pq_sync.py import/export`; источник данных — лист `ДанныеДокументов`, пустая строка 2 обязательна (`test_data_sheet`).
- Excel 2016: нет `Text.Middle`/`BeforeDelimiter`/`BetweenDelimiters`/`Text.Start`/`Table.Schema`, `Csv.Document` с `QuoteStyle`, 5-арг. `Table.AddIndexColumn`; ВОР+СО читает `ФайлBinary` из книг ВОР и СО (сначала обновить их); ключи — `docs/vor_so.md`, `core/so_allocation.py`, `core/name_link.py`.
- Стенд: `pq_eval.ps1`/`dump_stand.ps1` — только относительные `-Out`/`-Stand`; пересохранение шаблона стирает стиль даты строки 2.
- **Стенд заморожен 01.12, ремонт A сделан.** Продукт — Python (`core/kit_report.py`); догон (B) и паритет (C) не делаем. Шаблоны ВОР/СО: `fnReadTable`/`fnSpecFromName`/`ДанныеДокументы`, лист `ДанныеДокументов`, `refreshOnLoad`; `шаблон ВОР+СО.xlsx` — `make_vor_so_template.py`; `ФайлBinary` ВОР — 18 колонок.

## Штамп и разбор
- Штамп: `core/parsers/stamp_parser.py` (full/short/unknown); номер и дата изменения — из графы «Изм.», расхождения с именем файла — в `discrepancies`; типы — `core/doc_types.py`; `.doc` → `.docx` через Word.
- Шапки: `core/parsers/header_profiles.py` (`cable_basic/section/pipes`, `generic`): пустые колонки и колонки-группы отбрасываются по шапке; `merge_wrapped_names` клеит строку-перенос до `expand_ditto`; продолжение без шапки — `parse_table(..., like=первая)`.

## Помещения и просмотр
- «Помещения…»: `core/reference_store.py` (обмен `core/reference_exchange.py`), PDF-экспликации → `data/exports/Помещения.xlsx`, `docs/rooms.md`.
- **Справочник — `data/reference.db` (05.12):** `database.init_ref` (main — справочник, app.db через `ATTACH` как `app`), env `WORKAI_REFERENCE_DB`, метки `PRAGMA application_id`; `ensure_tables` не создаёт `ref_*` в app.db, seed запрещён при незавершённой миграции. Перенос — `scripts/move_reference_db.py` (бэкап `data/backup/`, сверка дайджестом, `DROP app.ref_*`). `column_rules` и мёртвые `header_synonyms`/`user_roles`/`ignored_headers`/`synonym_raw` пока в app.db.
- **Трассы КЖ (05.12):** `core/route_rooms.py` — «пом. <код>» → справочник (код по всем зданиям: найдено/неоднозначно/не найдено/кода нет), `reference_store.read_rooms` — без seed; замер `scripts/route_rooms_check.py` (90 КЖ, `data/exports/probes/Трассы_Помещения.xlsx`): начало 71,3 %, конец 58,1 %, участок 82,9 %, оба конца 35,2 %, без «пом.» 23,9 %. «Не найдено» — неполный справочник ЗДЦ Э3/Э4 (код `3.13.10` — 2 095); неоднозначных 12.
- `use_viewer` (выключен): `ui/viewer.html` + `core/preview.py` (1000×60, 400 тыс. знаков).

## Состояние тестов
- Прогоны 01.12 и 03.12: 784 и 811 passed, 0 failed (`pytest -q --ignore=tests/test_rooms_to_excel.py`); `ruff` нет.
- **05.12:** разделение БД — 824 passed; после трасс КЖ полный прогон — **837 passed, 3 skipped, 2 failed** (golden 29.11 — собран с ВОР+СО в.3, сейчас 11; `test_make_links_report` — «объёмы совпали»/«совпало»); новые `tests/test_route_rooms.py` — 13.
- **05.12 (КЖ-ПОМ):** полный прогон — **845 passed, 3 skipped, 2 failed** (те же два); новые `tests/test_rooms_book.py` — 8; правлены `test_versions`, `test_verify_kits`, `test_controller`.

## Открытые задачи
- Активной задачи нет; пункты с пометкой «бэклог / не напоминать» сам не поднимаю.
- **05.12 — разделение БД, трассы КЖ и `КЖ-ПОМ` сделаны (последняя — без коммита):** справочник 12/36/617 в `data/reference.db`, app.db 233/98 целы (бэкап `data/backup/app_before_reference_split_20261205_092905.db`); `core/route_rooms.py` + замер 90 КЖ; `core/rooms_book.py` (детали — `docs/backlog.md`).
- **Следующая задача — по «да»:** ответ по ЗДЦ Э3/Э4 (дополнять справочник или «не найдено» — норма: оттуда 1000 ошибок `КЖ-ПОМ` на проверенном комплекте), строки без «пом.» (23,9 %), неоднозначные коды, затем `КЖ_Трассы_Атрибуты` и колонки в книгах КЖ.
- **Сделано 03.12 (`ВОР+СО` в. 10–11):** `sheets._group_shifts` — групповой сдвиг ссылок одной записью (`исправить`): ≥5 пунктов, ВОР п. n = СО п. n+d (d −3…+3), ≥50% расхождений зоны, диапазон назад; `ЭО1` Изм1 (п.74–100). Тесты `tests/test_sheets_shift.py`; 811 passed.
- **Дальше по `Ошибки`:** план 03.12, каждый шаг — по «да» (детали и ответы — `docs/error_reasons.md`, `docs/backlog.md`).
- **Тесты стенда — закрыто 01.12** (детали — `docs/backlog.md`).
- **Замечания 30.11 по ЕСТ-ПМ-80825-Р — закрыто 01.12:** короткие ссылки `…-АПТ.С поз.N.` (172 строки `ВОР+СО`); документы 147/149/197 разобраны заново.
- **АПТ Изм1 — бэклог 01.12, не напоминать:** две редакции СО (16/17, данные идентичны) → 136 «дубль в СО», `СуммаСО` ×2; варианты A/B/C — `docs/backlog.md`.
- **Отложено:** `assign_positions` без `Документ` не заполняет код; `make_reconcile` читает старые книги PQ; **СВОР — бэклог 01.12, не напоминать.**
- **Golden 29.11:** `РД/_golden/20261129_011057` (комплект 142, схема v10); 11 док КЖ — 2 911 строк.

## Рабочая копия
- Коммиты: `b9c0942` (память), `1321264` (словарь), `da8cb9f` (статусы `КЖ+СО`); остальное 29.11 — в `git log`. `data/` вне git; `settings.json` перезаписывает окно (`ui.expanded`).
- 01.12: `0e7e9cd` (ссылки «.С», ремонт стенда PQ, `docs/pq_parity.md`; `TEMPLATE_VERSION` не поднимали — иначе разойдётся эталон `РД/_golden`), `a208f0b` (тесты стенда), `77970d0` (`Ошибки` объединённых книг), AI-провайдеры (`core/ai_client.py`, `core/config.py`).
- 03.12: `2f89ddf` (`КЖ+СО` в. 7–8, бэклог), `e18c782` (подсказка пары, `ВОР+СО` в. 4), `d692b1b` (`Сводка`/`Ошибки`, в. 5–9); затем коммит документации (`docs/error_reasons.md`, `docs/backlog.md`, эти заметки).
- 05.12: `f5a338f` — разделение БД (`data/reference.db`, `database.init_ref`, `scripts/move_reference_db.py`, `tests/test_reference_db.py`), миграция выполнена 12/36/617.
- 05.12: `d4c686b` — трассы КЖ (`core/route_rooms.py`, `scripts/route_rooms_check.py`, `tests/test_route_rooms.py`).
- 05.12: `8b6779e` — решения по книге `КЖ-ПОМ` (план и точки интеграции — `docs/backlog.md`).


