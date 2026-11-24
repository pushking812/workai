"""Мост JS -> Python для PyWebView (Этап 4.1).

Класс `Api` тонкий: методы один в один вызывают функции `api.controller`,
где находится вся бизнес-логика. Исключение — системные диалоги, они
требуют окна PyWebView.
"""

from __future__ import annotations

from typing import Any

from api import controller, viewer
from core import config

FILE_TYPES = ("Word Documents (*.docx;*.doc)",)


def _first_window():
    import webview

    return webview.windows[0] if webview.windows else None


def _dialog_kind(webview, name: str):
    """`FileDialog.<name>` в новых версиях pywebview, `<name>_DIALOG` в старых."""
    file_dialog = getattr(webview, "FileDialog", None)
    if file_dialog is not None:
        return getattr(file_dialog, name)
    return getattr(webview, f"{name}_DIALOG")


class Api:
    def ping(self) -> str:
        return "pong"

    def start_search(self, directories, mask: str = "*", background_mode: bool = True) -> dict[str, Any]:
        settings = config.load_config()
        words = config.search_words(settings)
        return controller.start_search(
            directories, mask, background_mode, words, settings.get("folder_filters")
        )

    def get_settings(self) -> dict[str, Any]:
        return config.public_view(config.load_config())

    def save_settings(self, settings) -> dict[str, Any]:
        return config.public_view(config.save_config(settings or {}))

    def stop_search(self) -> dict[str, Any]:
        return controller.stop_search()

    def get_status(self) -> dict[str, Any]:
        return controller.get_status()

    def get_files(self) -> dict[str, Any]:
        return controller.get_files()

    def scan_doc_types(self) -> dict[str, Any]:
        """Типы всех документов в папках поиска — для списка «Типы в базе».

        Считаются и файлы, отсеянные фильтром «Искать, используя тип и алиасы».
        """
        settings = config.load_config()
        return controller.scan_doc_types(
            settings.get("directories") or [], settings.get("folder_filters")
        )

    def process_manual_add(self, paths) -> dict[str, Any]:
        return controller.add_files(paths)

    def check_kits(self, file_ids) -> dict[str, Any]:
        return controller.check_kits(file_ids)

    def process_selected(self, file_ids, force_ids=None, force=False) -> dict[str, Any]:
        """«Сохранить»; `force` — тяжёлый режим: перечитать документы заново."""
        return controller.process_selected(file_ids, force_ids, force)

    def open_document_data(self, file_id, viewer_mode: bool = False) -> dict[str, Any]:
        """Книга отчёта по документу: `Метаданные`, `Данные`, `Ошибки`.

        `viewer_mode` — не открывать Excel, путь покажет окно просмотра.
        """
        return controller.open_document_data(file_id, viewer_mode)

    def delete_document_data(self, file_id) -> dict[str, Any]:
        return controller.delete_document_data(file_id)

    def build_reports(self, file_ids, force=False, drop_stale=None) -> dict[str, Any]:
        """Кнопка «Сформировать отчеты»: книги по комплектам, отчёты в БД.

        `drop_stale` — настройка «Удалять устаревшие отчёты»; `None` — взять
        значение из конфига (окно свой флаг не передаёт).
        """
        if drop_stale is None:
            drop_stale = bool(config.load_config().get("drop_stale_reports"))
        return controller.build_reports(file_ids, force=force, drop_stale=drop_stale)

    def merge_reports(self, report_ids) -> dict[str, Any]:
        """Кнопка «Объединить отчеты»."""
        return controller.merge_reports(report_ids)

    def build_queries(self, file_ids, mode=None, force=False) -> dict[str, Any]:
        return controller.build_queries(file_ids, mode=mode)

    def open_report(self, report_id) -> dict[str, Any]:
        """Двойной клик по отчёту в дереве."""
        return controller.open_report(report_id)

    def delete_report(self, report_id, with_processing_data=False) -> dict[str, Any]:
        return controller.delete_report(report_id, with_processing_data)

    def check_headers(self, file_ids) -> dict[str, Any]:
        return controller.check_headers(file_ids)

    def apply_header_decisions(self, decisions) -> dict[str, Any]:
        return controller.apply_header_decisions(decisions)

    def get_dictionary(self) -> dict[str, Any]:
        return controller.get_dictionary()

    def edit_dictionary(self, op, args=None) -> dict[str, Any]:
        return controller.edit_dictionary(op, args)

    def get_header_roles(self) -> dict[str, Any]:
        return controller.get_header_roles()

    def edit_column_rule(self, doc_type, role, action) -> dict[str, Any]:
        return controller.edit_column_rule(doc_type, role, action)

    def get_reference(self) -> dict[str, Any]:
        return controller.get_reference()

    def edit_reference(self, op, args=None) -> dict[str, Any]:
        return controller.edit_reference(op, args)

    def export_reference(self) -> dict[str, Any]:
        """Диалог «Сохранить как» и выгрузка справочника в xlsx."""
        import webview

        window = _first_window()
        if window is None:
            return {"status": "cancelled"}
        path = window.create_file_dialog(
            _dialog_kind(webview, "SAVE"), save_filename="Справочник помещений.xlsx",
            file_types=("Excel (*.xlsx)",))
        if not path:
            return {"status": "cancelled"}
        return controller.export_reference(path if isinstance(path, str) else path[0])

    def import_reference(self) -> dict[str, Any]:
        """Диалог выбора xlsx и загрузка справочника."""
        import webview

        window = _first_window()
        if window is None:
            return {"status": "cancelled"}
        paths = window.create_file_dialog(_dialog_kind(webview, "OPEN"), file_types=("Excel (*.xlsx)",))
        if not paths:
            return {"status": "cancelled"}
        return controller.import_reference(paths[0])

    def stop_tasks(self) -> dict[str, Any]:
        return controller.stop_tasks()

    def hide_files(self, file_ids) -> dict[str, Any]:
        return controller.hide_files(file_ids)

    def restore_files(self, file_ids) -> dict[str, Any]:
        return controller.restore_files(file_ids)

    def open_document(self, path) -> dict[str, Any]:
        return controller.open_document(path)

    def open_viewer(self, path) -> dict[str, Any]:
        """Окно встроенного просмотра docx/xlsx (справа от главного окна)."""
        return viewer.open_viewer(path)

    def clear_database(self) -> dict[str, Any]:
        return controller.clear_database()

    def list_subfolders(self, root) -> dict[str, Any]:
        return controller.list_subfolders(root)

    def exit_app(self) -> None:
        """Кнопка «Выход»: останавливает фоновые задачи и закрывает окно."""
        controller.stop_search()
        controller.stop_tasks()
        viewer.close_viewer()
        window = _first_window()
        if window is not None:
            window.destroy()

    def add_files_dialog(self) -> list[str]:
        """Диалог выбора файлов; возвращает пути (пустой список при отмене)."""
        import webview

        window = _first_window()
        if window is None:
            return []
        paths = window.create_file_dialog(
            _dialog_kind(webview, "OPEN"), allow_multiple=True, file_types=FILE_TYPES
        )
        return list(paths or [])

    def choose_folder(self) -> str:
        """Диалог выбора корневой папки; пустая строка при отмене."""
        import webview

        window = _first_window()
        if window is None:
            return ""
        paths = window.create_file_dialog(_dialog_kind(webview, "FOLDER"))
        return paths[0] if paths else ""
