"""Load structured extraction metadata bundled with this project."""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any

PROJECT_ROOT = Path(__file__).resolve().parents[2]
DATA_ROOT = PROJECT_ROOT / "data"
SOURCE_PPTX = DATA_ROOT / "source" / "central_banking.pptx"
METADATA_ROOT = DATA_ROOT / "metadata"
SLIDE_METADATA_ROOT = METADATA_ROOT / "slides"
ASSET_ROOT = DATA_ROOT / "assets" / "media"


def read_json(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as stream:
        value = json.load(stream)
    if not isinstance(value, dict):
        raise ValueError(f"Expected a JSON object in {path}")
    return value


def load_presentation_metadata() -> dict[str, Any]:
    return read_json(METADATA_ROOT / "presentation.json")


def load_slide_metadata(slide_number: int) -> dict[str, Any]:
    if slide_number < 1:
        raise ValueError("Slide numbers are 1-based and must be positive")
    return read_json(SLIDE_METADATA_ROOT / f"slide_{slide_number:03d}.json")


def all_slide_numbers() -> list[int]:
    return sorted(
        int(path.stem.removeprefix("slide_"))
        for path in SLIDE_METADATA_ROOT.glob("slide_*.json")
    )
