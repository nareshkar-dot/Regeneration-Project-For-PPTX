"""Generated slide 10 preservation specification.

This module is data-specific. The reusable engine in ``pptx_engine`` remains
presentation-agnostic; exact build retains original OOXML from input/original.pptx.
"""
from __future__ import annotations

import json
from pathlib import Path
from zipfile import ZipFile

SLIDE_NUMBER = 10
SLIDE_PART = 'ppt/slides/slide10.xml'
LAYOUT_PART = 'ppt/slideLayouts/slideLayout1.xml'
OBJECT_COUNTS = {'shape': 20, 'picture': 2, 'graphicFrame': 0, 'connector': 0, 'group': 0}
TEXT_NODE_COUNT = 18
TABLE_COUNT = 0

PROJECT_ROOT = Path(__file__).resolve().parents[3]


def load_spec() -> dict:
    """Load this slide's dynamic OOXML extraction record."""
    path = PROJECT_ROOT / "data" / "metadata" / "slides" / f"slide_{SLIDE_NUMBER:03d}.json"
    return json.loads(path.read_text(encoding="utf-8"))


def original_slide_xml() -> bytes:
    """Return the exact source slide part without reserializing it."""
    with ZipFile(PROJECT_ROOT / "input" / "original.pptx", "r") as archive:
        return archive.read(SLIDE_PART)
