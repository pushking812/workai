# Переезд рабочего места

Код, тесты и документация идут через git (`origin/main`). Данные документов,
исходники и справочник в git не попадают (`.gitignore`) — их переносим вручную.
Проверено 06.12.2026.

## 1. Что переносим вручную

| Путь | Размер | Зачем |
|---|---|---|
| `data/app.db` | 24,5 МБ | рабочая БД: 233 документа, 98 комплектов, 28 340 строк, 442 книги в реестре (схема v12) |
| `data/reference.db` | 0,1 МБ | справочник помещений (683 записи, этапы) |
| `РД/` | 8,6 ГБ | исходные `.docx` — без них БД не пересобрать |
| `ДопФайлы/` | 25 МБ | xlsx-справочники (`Помещения/`, `Схемы структурные/`) |
| `spravochniki.xlsx` (корень) | 34 КБ | первичное наполнение `reference.db` (`core/reference_store.py: SEED_PATH`) |
| `data/backup/app_before_legacy_drop_20261206_135604.db` | 24,5 МБ | бэкап перед удалением мёртвых таблиц (страховка) |

## 2. Можно не переносить (пересоздаётся)

- `data/reports/` — книги, «Сформировать отчеты»; `data/queries/` — книги запросов PQ;
- `data/exports/`, `data/_pq_work/`, `data/_demo/`, `data/_logs/`, `data/_t_match/`, `data/_vor_exp/` — выгрузки и разовые скрипты;
- `data/converted/` (342 МБ) — кэш `.doc→.docx`, чистится сам (`doc_converter.prune_cache`);
- `data/backup/` (149 МБ) — архивные копии, кроме бэкапа из п. 1;
- `.coverage`, `.pytest_cache/`, `.ruff_cache/`, `__pycache__/`;
- `%APPDATA%\workai\state.json` — только геометрия окна (ключи AI, если появятся, тоже там: при переносе ключей копировать этот файл).

## 3. Копирование на носитель (пример `D:\move\workai`)

```powershell
robocopy C:\Users\user\Desktop\workai\data D:\move\workai\data /E /XD converted
robocopy C:\Users\user\Desktop\workai\РД   D:\move\workai\РД   /E
robocopy C:\Users\user\Desktop\workai\ДопФайлы D:\move\workai\ДопФайлы /E
Copy-Item C:\Users\user\Desktop\workai\spravochniki.xlsx D:\move\workai\
```

`/XD converted` экономит 342 МБ и 1 086 файлов. После копирования проверить
`data/app.db` (24,5 МБ) и `data/reference.db` (0,1 МБ) на месте.

## 4. Новое место

```powershell
git clone https://github.com/pushking812/workai.git C:\Users\user\Desktop\workai
# скопировать data\, РД\, ДопФайлы\, spravochniki.xlsx в корень клона
python -m venv $env:TEMP\workai_venv
& $env:TEMP\workai_venv\Scripts\pip.exe install -r requirements.txt
python main.py
```

## 5. Проверка после переезда

- `python scripts/probe_db_state.py` — `user_version = 12`, 233 файла, 29 схем;
- тесты: `$env:PYTHONUTF8=1; & $env:TEMP\workai_venv\Scripts\python.exe -m pytest -q`
  (лимит 30 с на команду — гонять частями по 10 файлов, `tests/README.md`);
- окно: список документов заполнен, «Сформировать отчеты» на одном комплекте даёт книгу.
