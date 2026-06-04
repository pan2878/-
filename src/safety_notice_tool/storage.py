import json
from datetime import datetime
from pathlib import Path
from typing import Any

from .models import EditSession


def load_history(history_path: Path) -> list[dict[str, Any]]:
    if not history_path.exists():
        return []
    try:
        return json.loads(history_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        return []


def append_history(history_path: Path, session: EditSession, outputs: dict[str, str]) -> None:
    history_path.parent.mkdir(parents=True, exist_ok=True)
    records = load_history(history_path)
    record = session.to_dict()
    record["saved_at"] = datetime.now().isoformat(timespec="seconds")
    record["outputs"] = outputs
    records.append(record)
    history_path.write_text(
        json.dumps(records, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def load_settings(settings_path: Path) -> dict[str, Any]:
    if not settings_path.exists():
        return {}
    try:
        return json.loads(settings_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        return {}


def save_settings(settings_path: Path, settings: dict[str, Any]) -> None:
    settings_path.parent.mkdir(parents=True, exist_ok=True)
    settings_path.write_text(
        json.dumps(settings, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
