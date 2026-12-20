"""Slide 11: source-backed module; original editable OOXML is authoritative."""
from __future__ import annotations

from typing import Any

from ..metadata import load_slide_metadata
from ..package import read_part

SLIDE_NUMBER = 11
SLIDE_PART = 'ppt/slides/slide11.xml'
LAYOUT_PART = 'ppt/slideLayouts/slideLayout7.xml'
TITLE_CANDIDATE = 'Two jobs that only a central bank can do'
OBJECT_COUNT = 13
OBJECT_TYPE_COUNTS = {'pic': 2, 'sp': 11}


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
