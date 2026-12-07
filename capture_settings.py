from __future__ import annotations

import json
import math
import os
from dataclasses import asdict, dataclass, fields
from pathlib import Path


DATA_DIR = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "ScreenshotStudio"
SETTINGS_PATH = DATA_DIR / "settings.json"


@dataclass
class Settings:
    mode: str = "Dual monitor"
    monitor: int = 1
    quantity: int = 25
    start_slide: int = 3
    delay: float = 1.2
    countdown: int = 3
    advance_key: str = "right"
    footer: str = "Automatic"
    manual_top: float = 92.0
    margin: int = 2
    placement: str = "Insert new slides"
    save_at_end: bool = False
    dry_run: bool = False
    wait_hotkey: bool = False
    stop_unchanged: bool = False

    def validate(self) -> None:
        choices = {
            "mode": ("Dual monitor", "Single monitor"),
            "advance_key": ("right", "pagedown", "space"),
            "footer": ("Automatic", "Manual", "Off"),
            "placement": ("Insert new slides", "Append to end", "Reuse empty slides"),
        }
        for key, allowed in choices.items():
            if getattr(self, key) not in allowed:
                raise ValueError(f"Choose a valid {key.replace('_', ' ')}.")
        for key, low, high in (
            ("monitor", 1, 32), ("quantity", 1, 10000),
            ("start_slide", 1, 100000), ("countdown", 0, 60), ("margin", 0, 30),
        ):
            value = getattr(self, key)
            if type(value) is not int or not low <= value <= high:
                raise ValueError(f"{key.replace('_', ' ').capitalize()} must be a whole number from {low} to {high}.")
        for key, low, high in (("delay", 0.2, 60), ("manual_top", 70, 99.5)):
            value = getattr(self, key)
            if not isinstance(value, (int, float)) or not math.isfinite(value) or not low <= value <= high:
                raise ValueError(f"{key.replace('_', ' ').capitalize()} must be between {low} and {high}.")
        for key in ("save_at_end", "dry_run", "wait_hotkey", "stop_unchanged"):
            if type(getattr(self, key)) is not bool:
                raise ValueError(f"Invalid saved option: {key}.")


def load_settings(path: Path = SETTINGS_PATH) -> Settings:
    try:
        raw = json.loads(path.read_text(encoding="utf-8"))
        allowed = {field.name for field in fields(Settings)}
        result = Settings(**{k: v for k, v in raw.items() if k in allowed})
        result.validate()
        return result
    except (OSError, ValueError, TypeError, AttributeError):
        return Settings()


def save_settings(settings: Settings, path: Path = SETTINGS_PATH) -> None:
    settings.validate()
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_suffix(".tmp")
    temporary.write_text(json.dumps(asdict(settings), indent=2), encoding="utf-8")
    temporary.replace(path)
