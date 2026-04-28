from __future__ import annotations

import json
from copy import deepcopy
from pathlib import Path
from typing import Any


DEFAULT_CONFIG: dict[str, Any] = {
    "window_title_keyword": "KakaoTalk,카카오톡",
    "timing": {
        "countdown_seconds": 3,
        "after_focus_delay": 0.6,
        "after_search_delay": 0.8,
        "after_chat_open_delay": 0.8,
        "min_message_delay": 2.0,
        "max_message_delay": 5.0,
        "window_retry_delay": 1.5,
    },
    "send_with_enter": True,
    "confirm_before_send": False,
    "test_mode_enabled": True,
    "test_mode_action": "preview",
    "window_retry_count": 3,
    "logs_dir": "logs",
    "result_prefix": "result",
}


class ConfigManager:
    """Loads and stores user-adjustable runtime settings in JSON."""

    def __init__(self, config_path: str | Path = "config.json") -> None:
        self.config_path = Path(config_path)
        self.config = self.load()

    def load(self) -> dict[str, Any]:
        if not self.config_path.exists():
            config = deepcopy(DEFAULT_CONFIG)
            self.save(config)
            return config

        with self.config_path.open("r", encoding="utf-8") as file:
            loaded = json.load(file)
        return self._merge_defaults(loaded)

    def save(self, config: dict[str, Any] | None = None) -> None:
        data = config if config is not None else self.config
        self.config_path.write_text(
            json.dumps(data, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        self.config = data

    def update_value(self, *keys: str, value: Any) -> None:
        cursor = self.config
        for key in keys[:-1]:
            cursor = cursor.setdefault(key, {})
        cursor[keys[-1]] = value
        self.save(self.config)

    def _merge_defaults(self, loaded: dict[str, Any]) -> dict[str, Any]:
        merged = deepcopy(DEFAULT_CONFIG)
        self._deep_update(merged, loaded)

        timing = merged["timing"]
        timing["min_message_delay"] = max(2.0, float(timing["min_message_delay"]))
        timing["max_message_delay"] = max(
            timing["min_message_delay"],
            float(timing["max_message_delay"]),
        )
        timing["window_retry_delay"] = max(0.5, float(timing["window_retry_delay"]))
        merged["send_with_enter"] = bool(merged["send_with_enter"])
        merged["confirm_before_send"] = bool(merged["confirm_before_send"])
        merged["test_mode_enabled"] = bool(merged["test_mode_enabled"])
        merged["window_retry_count"] = max(1, int(merged["window_retry_count"]))
        merged["test_mode_action"] = str(merged["test_mode_action"])
        return merged

    def _deep_update(self, base: dict[str, Any], update: dict[str, Any]) -> None:
        for key, value in update.items():
            if isinstance(value, dict) and isinstance(base.get(key), dict):
                self._deep_update(base[key], value)
            else:
                base[key] = value
