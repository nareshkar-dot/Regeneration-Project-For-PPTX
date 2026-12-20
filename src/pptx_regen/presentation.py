"""Presentation-level dimensions, order, and source-backed slide specifications."""
from __future__ import annotations

from typing import Any

from .metadata import load_presentation_metadata


def presentation_spec() -> dict[str, Any]:
    metadata = load_presentation_metadata()
    source = metadata["presentation"]
    return {
        "slide_size": source.get("slide_size"),
        "slide_order": source.get("slide_order", []),
        "slide_count": source.get("slide_count_declared"),
        "layout_usage": source.get("slide_layout_usage", {}),
        "source_note": "Original package is the authority for exact theme, master, and layout behavior.",
    }
