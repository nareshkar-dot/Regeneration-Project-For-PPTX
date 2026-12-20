"""Generate one auditable Python preservation module per source slide.

This is source-code generation only; it does not generate a PPTX.
"""
from __future__ import annotations

import json
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[1]
METADATA_ROOT = PROJECT_ROOT / "data" / "metadata"
OUTPUT_ROOT = PROJECT_ROOT / "src" / "pptx_regen" / "slides"

TEMPLATE = '''"""Slide {number}: source-backed module; original editable OOXML is authoritative."""
from __future__ import annotations

from typing import Any

from ..metadata import load_slide_metadata
from ..package import read_part

SLIDE_NUMBER = {number}
SLIDE_PART = {part!r}
LAYOUT_PART = {layout_part!r}
TITLE_CANDIDATE = {title!r}
OBJECT_COUNT = {object_count}
OBJECT_TYPE_COUNTS = {object_type_counts}


def load_spec() -> dict[str, Any]:
    """Load the extracted semantic record for this slide."""
    record = load_slide_metadata(SLIDE_NUMBER)
    if record.get("part") != SLIDE_PART:
        raise ValueError(f"Slide {{SLIDE_NUMBER}} metadata points to an unexpected OOXML part")
    return record


def original_slide_xml() -> bytes:
    """Return the exact original OOXML slide part, without reserialization."""
    return read_part(SLIDE_PART)


def original_relationships_xml() -> bytes:
    """Return this slide's original relationship part unchanged."""
    rels_part = SLIDE_PART.rsplit("/", 1)[0] + "/_rels/" + SLIDE_PART.rsplit("/", 1)[1] + ".rels"
    return read_part(rels_part)
'''


def main() -> int:
    records = sorted((METADATA_ROOT / "slides").glob("slide_*.json"))
    if not records:
        raise SystemExit(f"No slide metadata found under {METADATA_ROOT / 'slides'}")
    OUTPUT_ROOT.mkdir(parents=True, exist_ok=True)
    for path in records:
        record = json.loads(path.read_text(encoding="utf-8"))
        number = int(record["slide_number"])
        slide_content = record["content"]
        source = TEMPLATE.format(
            number=number,
            part=record["part"],
            layout_part=record.get("layout_part"),
            title=record.get("title_candidate", ""),
            object_count=record["summary"]["object_count_all_levels"],
            object_type_counts=repr(slide_content.get("object_type_counts_top_level", {})),
        )
        (OUTPUT_ROOT / f"slide_{number:03d}.py").write_text(source, encoding="utf-8", newline="\n")
    init = '"""Per-slide source-backed preservation modules."""\n'
    (OUTPUT_ROOT / "__init__.py").write_text(init, encoding="utf-8", newline="\n")
    print(f"Generated {len(records)} slide modules in {OUTPUT_ROOT}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
