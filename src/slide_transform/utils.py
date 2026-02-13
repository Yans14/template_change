from __future__ import annotations

import json
from dataclasses import asdict, is_dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable


def generate_run_id() -> str:
    now = datetime.now(timezone.utc)
    return now.strftime("run_%Y%m%dT%H%M%SZ")


def ensure_dir(path: Path) -> Path:
    path.mkdir(parents=True, exist_ok=True)
    return path


def resolve_slide_indices(slide_count: int, selection: str | Iterable[int]) -> list[int]:
    if selection == "all":
        return list(range(slide_count))

    indices = sorted(set(int(v) for v in selection))
    invalid = [idx for idx in indices if idx < 0 or idx >= slide_count]
    if invalid:
        raise ValueError(f"Slide indices out of range: {invalid}, valid: 0..{slide_count - 1}")
    return indices


def to_serializable(value: Any) -> Any:
    if is_dataclass(value):
        return {k: to_serializable(v) for k, v in asdict(value).items()}
    if isinstance(value, Path):
        return str(value)
    if isinstance(value, dict):
        return {str(k): to_serializable(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [to_serializable(v) for v in value]
    return value


def write_json(path: Path, payload: Any) -> None:
    ensure_dir(path.parent)
    with path.open("w", encoding="utf-8") as handle:
        json.dump(to_serializable(payload), handle, indent=2, sort_keys=True)
