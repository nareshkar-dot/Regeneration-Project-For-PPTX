"""Slide 12: source-backed module; original editable OOXML is authoritative."""
from __future__ import annotations

from typing import Any

from ..metadata import load_slide_metadata
from ..package import read_part

SLIDE_NUMBER = 12
SLIDE_PART = 'ppt/slides/slide12.xml'
LAYOUT_PART = 'ppt/slideLayouts/slideLayout7.xml'
TITLE_CANDIDATE = 'Supervision is the half of the job that never makes the news'
OBJECT_COUNT = 10
OBJECT_TYPE_COUNTS = {'pic': 1, 'sp': 9}


def load_spec() -> dict[str, Any]:
    """Load the extracted semantic record for this slide."""
    record = load_slide_metadata(SLIDE_NUMBER)
    if record.get("part") != SLIDE_PART:
        raise ValueError(f"Slide {SLIDE_NUMBER} metadata points to an unexpected OOXML part")
    return record


def original_slide_xml() -> bytes:
    """Return the exact original OOXML slide part, without reserialization."""
    return read_part(SLIDE_PART)


def original_relationships_xml() -> bytes:
    """Return this slide's original relationship part unchanged."""
    rels_part = SLIDE_PART.rsplit("/", 1)[0] + "/_rels/" + SLIDE_PART.rsplit("/", 1)[1] + ".rels"
    return read_part(rels_part)
