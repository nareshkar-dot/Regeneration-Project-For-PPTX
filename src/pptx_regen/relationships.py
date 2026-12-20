"""Relationship inventory access with original OPC .rels preservation."""
from __future__ import annotations

from typing import Any

from .metadata import METADATA_ROOT, read_json
from .package import read_part


def relationship_inventory() -> dict[str, Any]:
    return read_json(METADATA_ROOT / "relationships.json")


def original_relationship_part(part_name: str) -> bytes:
    if not part_name.endswith(".rels"):
        raise ValueError(f"Expected an OPC relationship part: {part_name}")
    return read_part(part_name)
