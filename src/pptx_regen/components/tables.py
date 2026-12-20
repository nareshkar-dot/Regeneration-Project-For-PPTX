"""Editable native table helper for metadata-driven reconstruction."""
from __future__ import annotations

from typing import Any, Sequence


def add_native_table(slide: Any, rows: Sequence[Sequence[str]], x_emu: int, y_emu: int, width_emu: int, height_emu: int) -> Any:
    """Create a native table using EMU geometry; extracted table styling is applied separately."""
    if not rows or not rows[0]:
        raise ValueError("A native table requires at least one row and one column")
    columns = len(rows[0])
    if any(len(row) != columns for row in rows):
        raise ValueError("All table rows must have the same number of cells")
    from pptx.util import Emu

    table_shape = slide.shapes.add_table(
        len(rows), columns, Emu(x_emu), Emu(y_emu), Emu(width_emu), Emu(height_emu)
    )
    table = table_shape.table
    for row_index, row in enumerate(rows):
        for column_index, value in enumerate(row):
            table.cell(row_index, column_index).text = str(value)
    return table_shape
