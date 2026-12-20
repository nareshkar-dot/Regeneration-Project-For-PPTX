"""Reusable editable text-box construction from normalized run-level metadata."""
from __future__ import annotations

from typing import Any, Mapping, Sequence

_ALIGNMENT = {"l": "LEFT", "ctr": "CENTER", "r": "RIGHT", "just": "JUSTIFY", "dist": "DISTRIBUTE"}


def add_native_text_box(slide: Any, *, x_emu: int, y_emu: int, width_emu: int, height_emu: int,
                        paragraphs: Sequence[Mapping[str, Any]], vertical_anchor: str | None = None,
                        insets_emu: Mapping[str, int] | None = None) -> Any:
    """Create editable text with per-run font/color/size and paragraph alignment."""
    from pptx.dml.color import RGBColor
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Emu, Pt

    shape = slide.shapes.add_textbox(Emu(x_emu), Emu(y_emu), Emu(width_emu), Emu(height_emu))
    frame = shape.text_frame
    frame.clear()
    if insets_emu:
        frame.margin_left = Emu(insets_emu.get("lIns", 0))
        frame.margin_right = Emu(insets_emu.get("rIns", 0))
        frame.margin_top = Emu(insets_emu.get("tIns", 0))
        frame.margin_bottom = Emu(insets_emu.get("bIns", 0))
    anchor = {"t": MSO_ANCHOR.TOP, "ctr": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}.get(vertical_anchor)
    if anchor is not None:
        frame.vertical_anchor = anchor
    for paragraph_index, source_paragraph in enumerate(paragraphs):
        paragraph = frame.paragraphs[0] if paragraph_index == 0 else frame.add_paragraph()
        align_name = _ALIGNMENT.get(source_paragraph.get("alignment"))
        if align_name is not None:
            paragraph.alignment = getattr(PP_ALIGN, align_name)
        segments = source_paragraph.get("segments", [])
        for segment in segments:
            if segment.get("kind") not in ("run", "field"):
                continue
            run = paragraph.add_run()
            run.text = segment.get("text", "")
            props = segment.get("properties") or {}
            font = run.font
            families = props.get("font_families", {})
            latin = families.get("latin", {})
            if latin.get("typeface"):
                font.name = latin["typeface"]
            if props.get("font_size_pt") is not None:
                font.size = Pt(props["font_size_pt"])
            if props.get("bold") is not None:
                font.bold = bool(props["bold"])
            if props.get("italic") is not None:
                font.italic = bool(props["italic"])
            colors = props.get("font_color", [])
            color = next((item.get("value") for item in colors if item.get("color_type") == "srgbClr"), None)
            if color and len(color) == 6:
                font.color.rgb = RGBColor.from_string(color.upper())
    return shape
