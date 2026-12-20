"""Slide layout/master metadata access; source OOXML is authoritative."""
from __future__ import annotations

from typing import Any

from .metadata import load_presentation_metadata
from .package import read_part


def layout_records() -> list[dict[str, Any]]:
    return list(load_presentation_metadata().get("layouts", []))


def master_records() -> list[dict[str, Any]]:
    return list(load_presentation_metadata().get("masters", []))


def original_layout_xml(part_name: str) -> bytes:
    if not part_name.startswith("ppt/slideLayouts/") or not part_name.endswith(".xml"):
        raise ValueError(f"Not a slide layout part: {part_name}")
    return read_part(part_name)


def original_master_xml(part_name: str) -> bytes:
    if not part_name.startswith("ppt/slideMasters/") or not part_name.endswith(".xml"):
        raise ValueError(f"Not a slide master part: {part_name}")
    return read_part(part_name)
