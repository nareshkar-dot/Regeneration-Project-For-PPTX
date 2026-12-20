"""Reusable editable native PowerPoint shape construction."""
from __future__ import annotations

from typing import Any


class UnsupportedStyleError(ValueError):
    """Raised rather than silently approximating a shape property."""


_PRESET_MAP = {
    "rect": "RECTANGLE", "roundRect": "ROUNDED_RECTANGLE", "ellipse": "OVAL",
    "line": "LINE", "triangle": "TRIANGLE", "rtTriangle": "RT_TRIANGLE",
    "parallelogram": "PARALLELOGRAM", "hexagon": "HEXAGON", "diamond": "DIAMOND",
}


def add_native_shape(slide: Any, *, x_emu: int, y_emu: int, width_emu: int, height_emu: int,
                     preset_geometry: str = "rect", fill_rgb: str | None = None,
                     line_rgb: str | None = None, line_width_emu: int | None = None,
                     rotation_degrees: float = 0.0) -> Any:
    """Add a native shape; unsupported preset geometry fails visibly."""
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Emu
    from pptx.dml.color import RGBColor

    enum_name = _PRESET_MAP.get(preset_geometry)
    if enum_name is None:
        raise UnsupportedStyleError(f"Preset geometry {preset_geometry!r} needs direct OOXML preservation")
    shape = slide.shapes.add_shape(
        getattr(MSO_SHAPE, enum_name), Emu(x_emu), Emu(y_emu), Emu(width_emu), Emu(height_emu)
    )
    if fill_rgb:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(fill_rgb.upper())
    else:
        shape.fill.background()
    if line_rgb:
        shape.line.color.rgb = RGBColor.from_string(line_rgb.upper())
        if line_width_emu is not None:
            shape.line.width = Emu(line_width_emu)
    else:
        shape.line.fill.background()
    shape.rotation = rotation_degrees
    return shape
