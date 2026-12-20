"""Exact PPTX regeneration API. Not executed during Phase 3."""
from __future__ import annotations

from pathlib import Path

from .metadata import SOURCE_PPTX
from .package import copy_exact_package, verify_source_package


def regenerate_exact(output_path: Path, *, overwrite: bool = False, source_path: Path = SOURCE_PPTX) -> dict[str, str]:
    """Regenerate the presentation by preserving the original OOXML package verbatim.

    This avoids round-tripping unsupported PowerPoint features through a library.
    It intentionally does not make changes or normalize ZIP/XML components.
    """
    source_check = verify_source_package(source_path)
    output_hash = copy_exact_package(output_path, source_path, overwrite=overwrite)
    if output_hash != source_check["sha256"]:
        raise IOError("Regenerated package does not match the verified original")
    return {"output": str(output_path), "sha256": output_hash, "strategy": "byte-identical OOXML package preservation"}
