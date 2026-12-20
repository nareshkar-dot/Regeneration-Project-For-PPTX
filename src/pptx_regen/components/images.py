"""Editable native image helper for explicit reconstruction/fallback workflows."""
from __future__ import annotations

from pathlib import Path
from typing import Any


def add_native_image(slide: Any, image_path: Path, transform: dict[str, Any], crop_100000ths: dict[str, str] | None = None) -> Any:
    """Add a native picture at exact EMU geometry and apply extracted crop fractions."""
    from pptx.util import Emu

    offset = transform["offset_emu"]
    extent = transform["extent_emu"]
    picture = slide.shapes.add_picture(
        str(image_path), Emu(offset["x"]), Emu(offset["y"]),
        width=Emu(extent["cx"]), height=Emu(extent["cy"]),
    )
    crop = crop_100000ths or {}
    picture.crop_left = int(crop.get("l", 0)) / 100000
    picture.crop_top = int(crop.get("t", 0)) / 100000
    picture.crop_right = int(crop.get("r", 0)) / 100000
    picture.crop_bottom = int(crop.get("b", 0)) / 100000
    picture.rotation = float(transform.get("rotation_degrees", 0.0))
    return picture
