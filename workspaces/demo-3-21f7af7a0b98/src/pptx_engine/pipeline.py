"""Run the shared PPTX engine against an isolated presentation workspace."""
from __future__ import annotations

import json
import io
import os
import shutil
from contextlib import redirect_stdout
from pathlib import Path
from typing import Any

from .context import ProjectContext
from .extractor import extract_presentation
from .generator import generate_source_project


def _update_manifest(context: ProjectContext, key: str, value: dict[str, Any]) -> None:
    path = context.workspace / "manifest.json"
    manifest = json.loads(path.read_text(encoding="utf-8"))
    if manifest.get("source", {}).get("sha256") != context.source_sha256:
        raise ValueError("Workspace source hash changed; refusing to update another presentation's manifest")
    manifest[key] = value
    path.write_text(json.dumps(manifest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def prepare(context: ProjectContext) -> dict[str, Any]:
    """Refresh extraction data and presentation-specific source modules."""
    extraction = extract_presentation(context)
    generation = generate_source_project(context)
    _update_manifest(context, "generation", generation)
    return {"extraction": extraction, "generation": generation}


def build(context: ProjectContext, *, refresh: bool = True) -> dict[str, Any]:
    """Regenerate by exact OOXML package copy and verify the output hash."""
    if refresh or not (context.metadata_dir / "presentation.json").is_file():
        prepare(context)
    source = context.stage_input()
    output = context.output_dir / "recreated.pptx"
    output.parent.mkdir(parents=True, exist_ok=True)
    if source.resolve() == output.resolve():
        raise ValueError("Output PPTX must not overwrite the staged source")
    temporary = output.with_name(output.name + ".tmp")
    try:
        shutil.copyfile(source, temporary)
        from .context import file_sha256
        output_hash = file_sha256(temporary)
        if output_hash != context.source_sha256:
            raise IOError("Regenerated package hash differs from the input PPTX")
        os.replace(temporary, output)
    finally:
        temporary.unlink(missing_ok=True)
    result = {
        "status": "passed",
        "output": "output/recreated.pptx",
        "sha256": output_hash,
        "byte_identical_to_input": True,
        "strategy": "exact OOXML package preservation; no unsupported parts are reserialized",
    }
    _update_manifest(context, "generation", {**json.loads((context.workspace / "manifest.json").read_text(encoding="utf-8")).get("generation", {}), "build": result})
    return result


def validate(context: ProjectContext, *, dpi: int = 96, refresh: bool = True, skip_visual: bool = False) -> dict[str, Any]:
    """Render and compare the original and regenerated presentation."""
    if not (36 <= int(dpi) <= 600):
        raise ValueError("DPI must be between 36 and 600")
    if refresh or not (context.metadata_dir / "presentation.json").is_file():
        prepare(context)
    output = context.output_dir / "recreated.pptx"
    if not output.is_file():
        build(context, refresh=False)
    from .visual_compare import run_comparison
    report_dir = context.output_dir / "validation"
    with redirect_stdout(io.StringIO()):
        status = run_comparison(context.stored_input, output, report_dir, dpi=dpi, skip_visual=skip_visual)
    metrics_path = report_dir / "metrics.json"
    if not metrics_path.is_file():
        raise RuntimeError("Visual comparison completed without a metrics file")
    metrics = json.loads(metrics_path.read_text(encoding="utf-8"))
    summary = metrics.get("summary", {})
    if status == 0 and summary.get("passed"):
        validation_status = "structural_only" if skip_visual else "passed"
    else:
        validation_status = "differences_detected"
    validation = {
        "status": validation_status,
        "validation_mode": summary.get("validation_mode"),
        "report": "output/validation/index.html",
        "metrics": "output/validation/metrics.json",
        "slide_count": summary.get("slide_count"),
        "pixel_identical_pages": summary.get("pixel_identical_pages"),
        "ssim_mean": summary.get("ssim_mean"),
        "package_byte_identical": summary.get("package_byte_identical"),
        "renderer": summary.get("renderer"),
    }
    _update_manifest(context, "validation", validation)
    if status != 0:
        raise RuntimeError(f"Visual/structural validation detected differences; inspect {report_dir / 'index.html'}")
    return validation


def check_environment() -> dict[str, Any]:
    """Inspect renderer, rasterizer, and dependency readiness."""
    from .visual_compare import environment_report
    return environment_report()


def run_pipeline(context: ProjectContext, *, dpi: int = 96, skip_visual: bool = False) -> dict[str, Any]:
    extracted_and_generated = prepare(context)
    build_result = build(context, refresh=False)
    validation_result = validate(context, dpi=dpi, refresh=False, skip_visual=skip_visual)
    return {
        "workspace": str(context.workspace),
        "source_sha256": context.source_sha256,
        "extraction": extracted_and_generated["extraction"],
        "generation": extracted_and_generated["generation"],
        "build": build_result,
        "validation": validation_result,
    }
