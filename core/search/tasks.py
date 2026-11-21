"""Очередь фоновых задач (Этап 3.5; переработка, этап 2).

`TaskManager` держит один рабочий поток и очередь задач одного вида:
«Сохранить» — файл `SAVED` -> `PROCESSING` -> `SAVED` (данные записаны в БД)
или `ERROR`.

Разбор (`core/documents_import.store_document`) пишет строки документа в
`document_tables` / `document_rows`. CSV пока выгружается параллельно: книгу
«Сформировать запросы» до этапа 4 собирает `core/query_builder` по CSV, и без
него кнопка сломается. После этапа 4 CSV из этого места убирается.

Ошибка одного файла пишется в `error_message`, поток идёт к следующему.
Соединение SQLite открывается внутри рабочего потока.
"""

from __future__ import annotations

import queue
import threading
from collections.abc import Callable
from typing import Any

from core import database, exports
from core.statuses import FileStatus

KIND_SAVE = "save"

# saver(document, connection, exports_dir) -> {'tables', 'rows', 'csv_path'?, 'message'?}
Saver = Callable[[dict[str, Any], Any, str], dict[str, Any]]


def default_saver(document: dict[str, Any], connection: Any, exports_dir: str) -> dict[str, Any]:
    """Разбор документа: данные в БД, плюс временный CSV для книги запросов."""
    from core.doc_converter import read_doc_stamp_source
    from core.documents_import import CONVERTED_DIR, store_document
    from scripts.process_folder import export_tables

    summary = store_document(document, connection)
    if summary.get("rows"):
        # TODO этап 4: убрать, когда query_builder начнёт читать данные из БД.
        source = document.get("path") or ""
        try:
            # `.doc` конвертируется тем же кэшем, что и разбор, иначе CSV не собрать.
            source = read_doc_stamp_source(source, CONVERTED_DIR)
        except OSError:
            pass
        summary["csv_path"] = export_tables(
            source, document.get("hash") or "", exports_dir, connection
        )
    return summary


def _already_saved(connection: Any, document: dict[str, Any] | None) -> bool:
    """Данные документа уже в БД (статус не ERROR/HIDDEN)."""
    if not document or document.get("status") not in (
        FileStatus.SAVED.value,
        FileStatus.PROCESSED.value,
    ):
        return False
    row = connection.execute(
        "SELECT COUNT(*) FROM document_tables WHERE file_id = ?", (int(document["id"]),)
    ).fetchone()
    return bool(row and row[0])


class TaskManager:
    _instance: "TaskManager | None" = None
    _instance_lock = threading.Lock()

    def __init__(self, db_path: str | None = None, saver: Saver | None = None) -> None:
        self.db_path = db_path
        self.saver = saver or default_saver
        self._queue: "queue.Queue[tuple[str, int]]" = queue.Queue()
        self._lock = threading.Lock()
        self._thread: threading.Thread | None = None
        self._stop = threading.Event()
        self.processed = 0
        self.pending = 0
        self.errors: list[str] = []

    @classmethod
    def get_instance(cls) -> "TaskManager":
        with cls._instance_lock:
            if cls._instance is None:
                cls._instance = cls()
            return cls._instance

    # --- постановка задач -------------------------------------------------

    def save_files(self, file_ids: list[int], force: bool = False) -> int:
        """Ставит файлы в очередь «Сохранить». Возвращает число принятых.

        Документы, у которых данные уже в БД, пропускаются: изменённый файл при
        повторном поиске получает новую запись (другой хэш) без данных и
        сохраняется. `ERROR` сохраняется повторно.

        `force` — тяжёлый force-режим: документ читается заново, даже если его
        данные уже в БД (вызывающий код предварительно удаляет старые данные).
        """
        if force:
            ids = [int(i) for i in dict.fromkeys(file_ids)]
        else:
            connection = database.init_db(self.db_path)
            try:
                ids = [
                    int(i)
                    for i in dict.fromkeys(file_ids)
                    if not _already_saved(connection, database.get_file_by_id(connection, int(i)))
                ]
            finally:
                connection.close()
        return self._enqueue(KIND_SAVE, ids)

    def _enqueue(self, kind: str, file_ids: list[int]) -> int:
        ids = list(dict.fromkeys(int(i) for i in file_ids))
        with self._lock:
            for file_id in ids:
                self._queue.put((kind, file_id))
            self.pending += len(ids)
            if ids and (self._thread is None or not self._thread.is_alive()):
                self._stop.clear()
                self._thread = threading.Thread(target=self._worker, daemon=True)
                self._thread.start()
        return len(ids)

    # --- управление -------------------------------------------------------

    def stop(self) -> None:
        """Просит поток остановиться после текущего файла; очередь сбрасывается."""
        self._stop.set()

    def wait(self, timeout: float | None = None) -> bool:
        thread = self._thread
        if thread is not None:
            thread.join(timeout)
            return not thread.is_alive()
        return True

    def is_running(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def get_status(self) -> dict[str, Any]:
        with self._lock:
            return {
                "running": self.is_running(),
                "processed": self.processed,
                "pending": self.pending,
                "errors": list(self.errors),
            }

    # --- рабочий поток ----------------------------------------------------

    def _worker(self) -> None:
        connection = database.init_db(self.db_path)
        exports_dir = exports.exports_dir_for(
            self.db_path or database.DB_PATH, exports.EXPORTS_ROOT
        )
        try:
            while True:
                if self._stop.is_set():
                    self._drain()
                    return
                with self._lock:
                    try:
                        kind, file_id = self._queue.get_nowait()
                    except queue.Empty:
                        self._thread = None
                        return
                try:
                    self._save(connection, file_id, exports_dir)
                except Exception as error:  # noqa: BLE001
                    self._fail(connection, file_id, error)
                finally:
                    with self._lock:
                        self.processed += 1
                        self.pending = max(0, self.pending - 1)
        finally:
            connection.close()

    def _drain(self) -> None:
        with self._lock:
            while True:
                try:
                    self._queue.get_nowait()
                except queue.Empty:
                    break
            self.pending = 0
            self._thread = None

    def _fail(self, connection: Any, file_id: int, error: Exception) -> None:
        message = "%s: %s" % (type(error).__name__, error)
        with self._lock:
            self.errors.append("%d: %s" % (file_id, message))
        try:
            database.update_file_status(
                connection, file_id, FileStatus.ERROR.value, error_message=message
            )
        except Exception:  # noqa: BLE001
            pass

    def _save(self, connection: Any, file_id: int, exports_dir: str) -> None:
        from core import documents_store

        document = database.get_file_by_id(connection, file_id)
        if document is None:
            raise LookupError("файл не найден в базе")
        database.update_file_status(connection, file_id, FileStatus.PROCESSING.value)
        summary = self.saver(document, connection, exports_dir) or {}
        if not summary.get("rows"):
            raise ValueError(summary.get("message") or "таблицы не извлечены")
        documents_store.link_file_to_kit(connection, file_id)
        database.update_file_status(
            connection,
            file_id,
            FileStatus.SAVED.value,
            summary.get("csv_path") or "",
            summary.get("message"),
        )

