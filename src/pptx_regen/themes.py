"""Theme metadata access; canonical theme XML remains in the source package."""
from __future__ import annotations

from typing import Any

from .metadata import load_presentation_metadata
from .package import read_part


def theme_records() -> list[dict[str, Any]]:
    return list(load_presentation_metadata().get("themes", []))


def original_theme_xml(part_name: str) -> bytes:
    if not part_name.startswith("ppt/theme/") or not part_name.endswith(".xml"):
        raise ValueError(f"Not a theme part: {part_name}")
    return read_part(part_name)
