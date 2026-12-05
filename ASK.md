# ASK.md — заметки проекта workai

## Правила работы
- Правила — в `.clinerules`; здесь решения и статус (<12 000 знаков). Ответ — «Итог: …».

## Проект
- БД строительных документов (ВОР, СО, СВОР, КЖ): Python, SQLite `data/app.db`, GUI PyWebView (`ui/` → `api/webview_api.py` → `api/controller.py`); ТЗ — `ТЗ на переработку workai.md`.
- План — `docs/rework.md`, `docs/rework_plan.md`: сделаны 1–8, 10, 11; этап 9 — КЖ сделан, СВОР отложен.
- Эталоны docx — `РД/`; данные документа только в БД (`document_tables`/`document_rows`), CSV убран; отложены `apply_mapping`, СВОР, этапы 5–6 ТЗ.

## Настройки
- `settings.json` в корне (git: `root`, `kits`, типы, алиасы, флаги, `ui.sort`/`ui.expanded`); `%APPDATA%\workai\state.json` (`WORKAI_STATE_DIR`): ключи AI, `viewer_geometry`. `root`/`directories` — от корня клона (`РД\…`), `load_config` отдаёт абсолютные. Риски: правки общих файлов на двух ПК конфликтуют, `ui.expanded` пишется в tracked-файл.
- **AI (01.12):** `core/ai_client.py` — `ask` (Ask API, принимает файлы) и `deepseek` (OpenAI-совместимый: `ai_base_url`, `ai_model`, `ai_reasoning`); ключи `ASK_API_KEY`/`DEEPSEEK_API_KEY`; у DeepSeek только `deepseek-flash`/`deepseek-v4-pro`. Помещения зовут `ask_api`.
- **Словарь — `dictionary.json` (git):** 29 имён / 89 синонимов; `core/header_dictionary.py` (кэш по mtime, `removed`, `WORKAI_DICTIONARY`); seed и миграции синонимов из `core/database.py` убраны.

## Переработка
- **Код отчётов:** стенд — `core/query_builder.py` + `PQ/` + `data/queries`; продукт — `core/kit_report.py`; общее — `kit_rows`, `report_book`, `pivot`, `report_merge`; паритет — `docs/pq_parity.md`.
- **Книги:** `data/reports/kits/<шифр>_Изм<N>_<дата>/<тип>_<штамп>.xlsx`; листы `Метаданные | Данные | Сводная | Ошибки` (+диагностика у ВОР+СО); `Метаданные.Документ` — `files.path`; объединённые — `data/reports/_merged/<тип>_<штамп>.xlsx` (+`Источник`; `КЖ+СО` — `Итоговая`).
- **`Ошибки` объединённых (01.12):** шапка книги типа + `Источник`; ВОР/СО — замечания документов, КЖ — + повторы обозначений, `ВОР+СО` — 12 колонок `sheets.ERROR_COLUMNS`, `КЖ+СО` — `cable_link.error_rows`; пусто — шапка + «Замечаний нет».
- **Сводная:** уровни по `Раздел` (`summaryBelow=false`), «Итог по разделу …»/«Общий итог»; порядок и `Пункт` — как в документе; ВОР/СО `Пункт | Названия строк | Сумма…`, КЖ `Названия строк | Длина, м | Строк`, `КЖ+СО` — КЖ/СО/разница/пар; комплект СО («… в составе:») — уровень с объёмом, пункты ниже, без итога.
- **КЖ:** `core/kzh.py`; подколонки трассы клеятся ` / ` (`join_roles`), раздел тянется вниз; сводная — раздел → тип кабеля → марка и жильность; позиции — `core/parsers/cable_positions.py`, `Код позиции` (`#2`, `#3`), повторы — на `Ошибки`; продолжение без шапки — `keep`/`hierarchical`.
- **`КЖ+СО`:** `core/cable_link.py` (`SHEETS`, `LINK_COLUMNS`; ключ — марка без сечения, HF ≠ FRHF; пустой тип — `mark_from_name`); листы `Метаданные | Данные | Итоговая | Сводная | Пересечение | Только_в_СО | Только_в_КЖ | Ошибки`; в.7: бухты СО → метры (`so_meters`); в.8: патч-корд без пары — «патч-корд, шт.».
- **`КЖ-ПОМ` (05.12, в. 4):** `core/rooms_book.py` — `Данные` (строки КЖ + помещение/статус концов), `Сведение` (только найденные, строка и длина считаются раз, итога нет), `Ошибки` («не найдено»/«неоднозначно»); книга при `data/reference.db` (`kit_report.room_book_available`), объединённая — `report_merge.UNMERGED_TYPES`. **Этап:** `core/etap.from_code`, `ref_rooms.stage` («2» у 57 помещений Э3/Э4/Э5 2-й очереди, 626 общих, «1» не ставим), `RoomIndex(stage=...)` чужой этап не берёт; бэкапы `reference_before_stage2_*`, `reference_before_room_stage_20261205_172336.db`. Замер: начало 97,0 %, конец 97,7 %, участок 96,6 %, оба 50,4 %. Колонка этапа в книге не нужна (05.12: этап один на комплект, смешанных 0/98). Проверка — `data/exports/kzh_pom_check`; книги пересобирает владелец.
- **БД v12:** `kits` (`UNIQUE(code, revision, folder)`, `kit_date` — мода дат штампов), `document_tables`, `document_rows`, `reports`, `report_sources`, `links`, `resolutions`, `files.kit_id`; статусы `SAVED/PROCESSED/PROCESSING/ERROR/HIDDEN`; схему меняем пересборкой БД.
- **Окно:** шифр → `Изм.N` → `Комплект от <дата>` → `Документы` + `Отчеты`; «Сформировать отчеты» — сохранение → книги → БД → `PROCESSED` (готовые пропускаются); force: `build_reports(force=True)` + автоочистка либо `process_selected(force=True)`.
- **Комплект = папка:** ключ — шифр + номер изменения из пути + папка; дата — мода дат изменения документов папки (при равенстве поздняя); `documents_store.refresh_kit_date(s)`.
- **Готовность:** `template_version = "python"`, `algorithm_version` (ВОР/СО `3`, КЖ `8`, `ВОР+СО` `11`, `КЖ+СО` `8`, `КЖ-ПОМ` `4`); `drop_stale_reports` (`chk-drop-stale`); тесты пишут книги в tmp.
- **`ВОР+СО` (03.12, в. 4–11):** подсказка пары по марке на `Ошибки` (`name_link.mark_hints`, `sheets._no_so`); `Сводка` перед `Ошибки` (паспорт + «Заключение»), в объединённые не добавлена; `Ошибки` — 13-я `Важность` (`IMPORTANCE_BY_TYPE`), `_merge_by_point`, `_collapse` (>5 и >30 %), `_volume_notes`, `_duplicate_vor_note`, групповой сдвиг ссылок (`_group_shifts`); 1575 замечаний → 437. Причины — `docs/error_reasons.md`.
- **Ссылки ВОР:** `core/pq_model/references.py` — спецификация по «.СО» и короткой «.С» (`spec_position`), зеркало `.pq`; меняются `NППРДСО`/`ЛистыРД`, данные не пересохраняются.
- **Прочее:** `header_roles`/`column_rules`; «Типы документов…» → `core/type_probe.py`.

## Power Query
- Шаблоны `PQ/…` (`.xlsx` в `.gitignore`), запросы `.pq` рядом; правка — zip и `pq_sync.py import/export`; источник — лист `ДанныеДокументов`, пустая строка 2 обязательна.
- Excel 2016: нет `Text.Middle`/`BeforeDelimiter`/`BetweenDelimiters`/`Text.Start`/`Table.Schema`, `Csv.Document` с `QuoteStyle`, 5-арг. `Table.AddIndexColumn`; ВОР+СО читает `ФайлBinary` из книг ВОР и СО (сначала обновить их); ключи — `docs/vor_so.md`, `core/so_allocation.py`, `core/name_link.py`.
- Стенд: `pq_eval.ps1`/`dump_stand.ps1` — только относительные `-Out`/`-Stand`; пересохранение шаблона стирает стиль даты строки 2.
- **Стенд заморожен 01.12, ремонт A сделан.** Продукт — Python (`core/kit_report.py`); догон (B) и паритет (C) не делаем. Шаблоны ВОР/СО: `fnReadTable`/`fnSpecFromName`/`ДанныеДокументов`, `refreshOnLoad`; `ФайлBinary` ВОР — 18 колонок.

## Штамп и разбор
- Штамп: `core/parsers/stamp_parser.py` (full/short/unknown); номер и дата изменения — из графы «Изм.», расхождения с именем — в `discrepancies`; типы — `core/doc_types.py`; `.doc` → `.docx` через Word.
- Шапки: `core/parsers/header_profiles.py` (`cable_basic/section/pipes`, `generic`): пустые и групповые колонки отбрасываются по шапке; `merge_wrapped_names` до `expand_ditto`; продолжение без шапки — `parse_table(..., like=первая)`.

## Помещения и просмотр
- «Помещения…»: `core/reference_store.py` (обмен `reference_exchange.py`), PDF-экспликации → `data/exports/Помещения.xlsx`, `docs/rooms.md`.
- **Справочник — `data/reference.db` (05.12):** `database.init_ref` (main — справочник, app.db через `ATTACH` как `app`), env `WORKAI_REFERENCE_DB`, метки `application_id`; `ensure_tables` не создаёт `ref_*` в app.db, seed запрещён при незавершённой миграции; перенос — `scripts/move_reference_db.py`. `ref_rooms.stage` — этап помещения (`core/etap`): «2» у помещений Э3/Э4/Э5 со 2-й очередью, пусто — общее, окно этап не показывает. `column_rules` и мёртвые `header_synonyms`/`user_roles`/`ignored_headers`/`synonym_raw` пока в app.db.
- **Трассы КЖ (05.12):** `core/route_rooms.py` — «пом. <код>» → справочник по всем зданиям (найдено/неоднозначно/не найдено/кода нет); шаг 3: `№` снимается, слово после «пом.» не код, составной код режется по `- – — /` (только части с точкой и совпадением), буквенный остаток → «неоднозначно»; **правило редакций:** актуальная — старший номер изменения (при равенстве — поздняя дата), упоминание в старой снимается, если в актуальной кода нет. Замер `scripts/route_rooms_check.py` — `data/exports/probes/Трассы_Помещения.xlsx`; детали — `docs/rooms.md`.
- **Очереди ЗДЦ:** этап только из `doc_code` (`ЕСТ-ПМ-80825-Р-1|2-…`; 50 КЖ 1-й очереди, 40 — 2-й); 2-я очередь (другая планировка Э3/Э4/Э5) внесена: Э1 +9, Э3 +21, Э4 +20, Э5 +16 → **683 помещения** (12/36), конфликтов «один код — разные помещения» нет; бэкап `reference_before_stage2_20261205_131732.db`, импорт `reference_stage2_20261205.xlsx`.
- `use_viewer` (выключен): `ui/viewer.html` + `core/preview.py`.

## Состояние тестов
- 01.12/03.12: 784 и 811 passed; `ruff` нет.
- 05.12: 824 → 837 → 845 (разделение БД, трассы, `КЖ-ПОМ`, очереди), 854 (шаг 3 трасс), 871 (алиасы), 887 (этап помещений); профильные 30 и 76 — на неизменном коде; постоянно падают golden 29.11 и `test_make_links_report`; `tests/test_rooms_to_excel.py` не собирается (нет `pdfplumber`, исключён `--ignore`).
- **05.12 (этап помещений):** полный прогон — **887 passed, 3 skipped, 2 failed** (те же golden 29.11 и `test_make_links_report`); `test_etap.py` (+11), `test_route_rooms.py` +5, `test_rooms_book.py` +1.
- **05.12 (GUI «Выделить все»):** Python не менялся; полный прогон по частям — **887 passed, 3 skipped, 2 failed** (те же golden 29.11 и `test_make_links_report`); `test_ui_contract` зелёный, `node --check ui/js/app.js` — OK.

## Открытые задачи
- Активной задачи нет; этап помещений сделан 05.12 (`core/etap.py`, `ref_rooms.stage`, в. 4 — книги `КЖ-ПОМ` пересобрать владельцу). Дальше по «да»: `КЖ_Трассы_Атрибуты`, коды `#.#.#` без «пом.», ИИ для остатка. «Не напоминать» сам не поднимаю.
- **Шаги 3–4 трасс (05.12):** правила — `core/route_rooms.py`; `ALIASES` — 10 опечаток + `3.13`→`3.13.4`, `0`→`0.16.22`, `ЛК2/3`→`2/3` (точное совпадение в приоритете, алиасы и в частях составного кода). Замер: начало 97,0 %, конец 97,8 %, участок 96,6 %, оба 50,4 %; остаток **0** по актуальным редакциям (сырой замер 11 встреч / 7 кодов — только старые редакции, не разбираем). `СТП-24` — правка справочника `СТП`→`СТП-24` (бэкап `reference_before_stp24_20261205_164808.db`), xlsx поправлен владельцем. Вердикты — `Разбор_остатка.xlsx` («Коды», K–Q), `residual_context.log`. Книги старых редакций не пересобираем.
- **GUI «Выделить все» сделано 05.12:** кнопка `btn-select-scope` в конце панели + окно `select-scope-popup` (что / типы / действие; выбор в памяти окна, отчёты в скрытом режиме не выделяются); ручная проверка в окне — за владельцем, `docs/backlog.md`.
- **АПТ Изм1 и СВОР — бэклог 01.12, не напоминать;** `assign_positions` без `Документ` не заполняет код; `make_reconcile` читает старые книги PQ.
- **Golden 29.11:** `РД/_golden/20261129_011057` (комплект 142, схема v10); 11 док КЖ — 2 911 строк.
- **05.12 сделано:** разделение БД, трассы КЖ, `КЖ-ПОМ`, помещения 2-й очереди (12/36/683) — детали `docs/backlog.md`.

## Рабочая копия
- Коммиты: 01.12 — `0e7e9cd`, `a208f0b`, `77970d0`; 03.12 — `2f89ddf`, `e18c782`, `d692b1b`; 05.12 — `f5a338f` (разделение БД), `d4c686b` (трассы), `8b6779e`, `ec5bdc2` (`КЖ-ПОМ`), `e3b764f` (шаг 3 трасс), `99094fa` (алиасы, шаг 4). `data/` вне git.
- `settings.json` остаётся изменённым окном (`force_update`/`drop_stale_reports` = true, `ui.expanded`) — не коммитил.
- `data/reference.db` вне git: правка `СТП` → `СТП-24` только в БД, бэкап `data/backup/reference_before_stp24_20261205_164808.db`; метки этапа (`ref_rooms.stage`, 57 помещений) — бэкап `data/backup/reference_before_room_stage_20261205_172336.db`.
- 05.12 (этап помещений) закоммичен: `04620ea` — `core/etap.py`, `core/route_rooms.py`, `core/reference_store.py`, `core/kit_report.py`, `core/versions.py`, `scripts/mark_room_stages.py`, `scripts/route_rooms_check.py`, тесты, `docs/rooms.md`, `docs/backlog.md`.
- 05.12 GUI «Выделить все» закоммичено: `e9a324c` — `ui/index.html`, `ui/js/app.js`, `ui/css/style.css`, `docs/backlog.md`.
