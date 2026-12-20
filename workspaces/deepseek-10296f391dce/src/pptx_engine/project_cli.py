"""CLI adapter for a standalone generated presentation project."""
from __future__ import annotations

from pathlib import Path
from typing import Sequence

from .cli import main as engine_main


def main(*, project_root: Path, argv: Sequence[str] | None = None) -> int:
    root = Path(project_root).resolve()
    source = root / "input" / "original.pptx"
    return engine_main(argv, default_input=source, default_workspace=root)
