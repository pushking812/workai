"""Слои настроек: `settings.json` в git и машинный `state.json` в профиле."""

from __future__ import annotations

import json
import os
import shutil
from pathlib import Path

from core import config


def _shared() -> dict:
    return json.loads(Path(config.settings_path()).read_text(encoding="utf-8"))


def _state() -> dict:
    return json.loads(Path(config.state_path()).read_text(encoding="utf-8"))


def test_paths_point_to_project_and_profile(tmp_path, monkeypatch):
    monkeypatch.setattr(config, "PROJECT_ROOT", str(tmp_path))
    monkeypatch.delenv("WORKAI_STATE_DIR", raising=False)
    assert config.settings_path() == os.path.join(str(tmp_path), "settings.json")
    assert config.state_path().endswith("state.json")


def test_shared_file_keeps_paths_relative_to_clone(tmp_path, monkeypatch):
    root = str(tmp_path / "repo")
    monkeypatch.setattr(config, "PROJECT_ROOT", root)
    (Path(root) / "РД" / "АПС").mkdir(parents=True)
    saved = config.save_config({
        "root": os.path.join(root, "РД"),
        "kits": ["АПС"],
        "directories": [os.path.join(root, "РД", "АПС")],
        "force_update": True,
        "ui": {"sort": {"key": "path", "dir": -1}, "expanded": ["kit:c:X"]},
    })
    # Наружу — абсолютные пути (окно и скрипты работают с файловой системой).
    assert saved["root"] == os.path.join(root, "РД")
    shared = _shared()
    # В git — относительно корня клона, чтобы настройки работали в другом репозитории.
    assert shared["root"] == "РД"
    assert shared["directories"] == [os.path.join("РД", "АПС")]
    assert shared["kits"] == ["АПС"]
    assert shared["force_update"] is True
    assert shared["ui"] == {"sort": {"key": "path", "dir": -1}, "expanded": ["kit:c:X"]}


def test_settings_from_another_clone_resolve_to_its_root(tmp_path, monkeypatch):
    first = str(tmp_path / "first")
    second = str(tmp_path / "second")
    for path in (first, second):
        (Path(path) / "РД").mkdir(parents=True)
    monkeypatch.setattr(config, "PROJECT_ROOT", first)
    config.save_config({"root": os.path.join(first, "РД"), "kits": ["АПС"], "interval_minutes": 5})
    # Другой клон: `settings.json` приезжает через git pull, путь — свой.
    shutil.copy(config.settings_path(), os.path.join(second, "settings.json"))
    monkeypatch.setattr(config, "PROJECT_ROOT", second)
    loaded = config.load_config()
    assert loaded["root"] == os.path.join(second, "РД")
    assert loaded["kits"] == ["АПС"]
    assert loaded["interval_minutes"] == 5


def test_machine_layer_keeps_secret_and_geometry_out_of_git(tmp_path, monkeypatch):
    monkeypatch.setattr(config, "PROJECT_ROOT", str(tmp_path))
    saved = config.save_config({
        "ai_api_key": " sk-ask-9 ",
        "use_ai": True,
        "ai_model": "ask-large",
        "viewer_geometry": {"x": 1, "y": 2, "width": 600, "height": 700},
    })
    assert saved["ai_api_key"] == "sk-ask-9"
    shared = _shared()
    assert "ai_api_key" not in shared
    assert "viewer_geometry" not in shared
    assert shared["use_ai"] is True and shared["ai_model"] == "ask-large"
    assert _state()["ai_api_key"] == "sk-ask-9"
    loaded = config.load_config()
    assert loaded["ai_api_key"] == "sk-ask-9"
    assert loaded["viewer_geometry"] == {"x": 1, "y": 2, "width": 600, "height": 700}


def test_deepseek_settings_shared_and_key_in_machine_layer(tmp_path, monkeypatch):
    monkeypatch.setattr(config, "PROJECT_ROOT", str(tmp_path))
    monkeypatch.delenv("DEEPSEEK_API_KEY", raising=False)
    monkeypatch.delenv("ASK_API_KEY", raising=False)
    saved = config.save_config({
        "ai_provider": "openai",
        "ai_base_url": " https://api.deepseek.com/v1 ",
        "ai_model": "deepseek-v4-pro",
        "ai_reasoning": "medium",
        "deepseek_api_key": " sk-ds-1 ",
    })
    # `openai` — синоним `deepseek`; адрес, модель и thinking живут в переносимом слое.
    assert saved["ai_provider"] == "deepseek"
    assert saved["ai_base_url"] == "https://api.deepseek.com/v1"
    shared = _shared()
    assert shared["ai_provider"] == "deepseek"
    assert shared["ai_base_url"] == "https://api.deepseek.com/v1"
    assert shared["ai_model"] == "deepseek-v4-pro" and shared["ai_reasoning"] == "medium"
    assert "deepseek_api_key" not in shared and "ai_api_key" not in shared
    assert _state()["deepseek_api_key"] == "sk-ds-1"
    pub = config.public_view(config.load_config())
    assert pub["ai_provider"] == "deepseek" and pub["ai_key_set"] is True
    assert pub["ai_key_from_env"] is False and "deepseek_api_key" not in pub
    monkeypatch.setenv("DEEPSEEK_API_KEY", "env-ds")
    pub_env = config.public_view(config.load_config())
    assert pub_env["ai_key_set"] is True and pub_env["ai_key_from_env"] is True


def test_ai_provider_defaults_to_ask(tmp_path):
    assert config.load_config(str(tmp_path / "empty.json"))["ai_provider"] == "ask"
    assert config.ai_provider("DeepSeek") == "deepseek"
    assert config.ai_provider("openai-compatible") == "deepseek"
    assert config.ai_provider(None) == "ask"


def test_legacy_data_config_migrated_once(tmp_path, monkeypatch):
    root = tmp_path / "repo"
    (root / "data").mkdir(parents=True)
    legacy = {
        "root": str(root / "РД"),
        "kits": ["АПС"],
        "ai_api_key": "sk-1",
        "viewer_geometry": {"x": 0, "y": 0, "width": 400, "height": 500},
    }
    (root / "data" / "config.json").write_text(json.dumps(legacy, ensure_ascii=False), encoding="utf-8")
    monkeypatch.setattr(config, "PROJECT_ROOT", str(root))
    loaded = config.load_config()
    assert loaded["root"] == str(root / "РД") and loaded["kits"] == ["АПС"]
    assert _shared()["root"] == "РД"
    assert _state()["ai_api_key"] == "sk-1"
    assert config.migrate_legacy() is False  # второй раз не переносим


def test_save_is_idempotent(tmp_path, monkeypatch):
    monkeypatch.setattr(config, "PROJECT_ROOT", str(tmp_path))
    settings = {"root": str(tmp_path / "РД"), "kits": ["A"], "ui": {"expanded": ["x"]}}
    config.save_config(settings)
    first = Path(config.settings_path()).read_bytes()
    config.save_config(settings)
    assert Path(config.settings_path()).read_bytes() == first


def test_partial_update_keeps_machine_layer(tmp_path, monkeypatch):
    monkeypatch.setattr(config, "PROJECT_ROOT", str(tmp_path))
    config.save_config({"ai_api_key": "sk-2", "kits": ["A"]})
    config.save_config({"kits": ["B"]})
    assert config.load_config()["ai_api_key"] == "sk-2"
    assert _shared()["kits"] == ["B"]
