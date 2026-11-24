from core import config


def test_defaults_when_missing(tmp_path):
    data = config.load_config(str(tmp_path / "nope.json"))
    assert data == config.DEFAULTS


def test_save_and_load_roundtrip(tmp_path):
    path = str(tmp_path / "sub" / "config.json")
    config.save_config(
        {"directories": ["C:/a", "C:/b", "C:/a"], "background_mode": False, "interval_minutes": 15}, path
    )
    data = config.load_config(path)
    assert data["directories"] == ["C:/a", "C:/b"]
    assert data["background_mode"] is False
    assert data["interval_minutes"] == 15


def test_bad_values_and_broken_file(tmp_path):
    path = tmp_path / "config.json"
    path.write_text("{broken", encoding="utf-8")
    assert config.load_config(str(path)) == config.DEFAULTS
    saved = config.save_config({"interval_minutes": 0, "directories": "x"}, str(path))
    assert saved["interval_minutes"] == 1
    assert saved["directories"] == []


def test_ui_state_saved_and_partial_updates_keep_it(tmp_path):
    path = str(tmp_path / "config.json")
    ui = {"sort": {"key": "path", "dir": -1}, "filter": "апс", "expanded": ["a|b"]}
    config.save_config({"ui": ui}, path)
    config.save_config({"directories": ["C:/a"]}, path)
    data = config.load_config(path)
    assert data["ui"] == ui
    assert data["directories"] == ["C:/a"]
    config.save_config({"ui": {"sort": {"key": 1}}}, path)
    assert config.load_config(path)["ui"] == {}


def test_kit_selection_and_known_types(tmp_path):
    path = str(tmp_path / "config.json")
    saved = config.save_config(
        {"root": " C:/RD ", "kits": ["A", "B", "A", 5], "known_types": ["ВОР", "ВОР", "ТХ"], "hide_unknown": True},
        path,
    )
    assert saved["root"] == "C:/RD"
    assert saved["kits"] == ["A", "B"]
    assert saved["known_types"] == ["ВОР", "ТХ"]
    assert saved["hide_unknown"] is True
    assert config.load_config(str(tmp_path / "none.json"))["known_types"] == ["ВОР", "СВОР", "СО", "КЖ"]


def test_viewer_settings_normalized(tmp_path):
    path = str(tmp_path / "config.json")
    saved = config.save_config(
        {"use_viewer": True, "viewer_geometry": {"x": 10.7, "y": -20, "width": 100, "height": 5000}},
        path,
    )
    assert saved["use_viewer"] is True
    assert saved["viewer_geometry"] == {"x": 10, "y": -20, "width": 320, "height": 4000}
    config.save_config({"viewer_geometry": {"x": "1", "y": 2, "width": 600, "height": 800}}, path)
    assert config.load_config(path)["viewer_geometry"] == {}
    config.save_config({"use_viewer": "да"}, path)
    assert config.load_config(path)["use_viewer"] is False


def test_viewer_geometry_survives_ui_state_updates(tmp_path):
    """`saveUi` из app.js перезаписывает секцию `ui` — геометрия окна лежит отдельно."""
    path = str(tmp_path / "config.json")
    geometry = {"x": 1300, "y": 100, "width": 620, "height": 800}
    config.save_config({"viewer_geometry": geometry}, path)
    config.save_config({"ui": {"filter": "апс"}}, path)
    data = config.load_config(path)
    assert data["viewer_geometry"] == geometry
    assert data["ui"]["filter"] == "апс"



def test_drop_stale_reports_setting_normalized(tmp_path):
    """Настройка «Удалять устаревшие отчёты»: по умолчанию выключена, не bool отбрасывается."""
    path = str(tmp_path / "config.json")
    assert config.load_config(path)["drop_stale_reports"] is False
    assert config.save_config({"drop_stale_reports": True}, path)["drop_stale_reports"] is True
    assert config.load_config(path)["drop_stale_reports"] is True
    assert config.save_config({"drop_stale_reports": "да"}, path)["drop_stale_reports"] is False


def test_list_subfolders(tmp_path):
    from api import controller

    (tmp_path / "B-kit").mkdir()
    (tmp_path / "a-kit").mkdir()
    (tmp_path / "file.txt").write_text("x")
    result = controller.list_subfolders(str(tmp_path))
    assert result == {"status": "ok", "folders": ["a-kit", "B-kit"]}
    assert controller.list_subfolders(str(tmp_path / "nope"))["status"] == "error"
