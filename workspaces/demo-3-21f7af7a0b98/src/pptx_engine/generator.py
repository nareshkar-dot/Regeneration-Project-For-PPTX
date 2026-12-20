"""Generate a self-contained, slide-specific Python source project per PPTX."""
from __future__ import annotations

import json
import shutil
from pathlib import Path
from typing import Any

from .context import ENGINE_PROJECT_ROOT, ProjectContext


def _write_slide_module(path: Path, record: dict[str, Any]) -> None:
    number = int(record["slide_number"])
    part = record["package_part"]
    counts = record["object_counts"]
    module = f'''"""Generated slide {number} preservation specification.

This module is data-specific. The reusable engine in ``pptx_engine`` remains
presentation-agnostic; exact build retains original OOXML from input/original.pptx.
"""
from __future__ import annotations

import json
from pathlib import Path
from zipfile import ZipFile

SLIDE_NUMBER = {number}
SLIDE_PART = {part!r}
LAYOUT_PART = {record.get("layout_part")!r}
OBJECT_COUNTS = {counts!r}
TEXT_NODE_COUNT = {int(record.get("text_node_count", 0))}
TABLE_COUNT = {int(record.get("table_count", 0))}

PROJECT_ROOT = Path(__file__).resolve().parents[3]


def load_spec() -> dict:
    """Load this slide's dynamic OOXML extraction record."""
    path = PROJECT_ROOT / "data" / "metadata" / "slides" / f"slide_{{SLIDE_NUMBER:03d}}.json"
    return json.loads(path.read_text(encoding="utf-8"))


def original_slide_xml() -> bytes:
    """Return the exact source slide part without reserializing it."""
    with ZipFile(PROJECT_ROOT / "input" / "original.pptx", "r") as archive:
        return archive.read(SLIDE_PART)
'''
    path.write_text(module, encoding="utf-8", newline="\n")


def generate_source_project(context: ProjectContext) -> dict[str, Any]:
    workspace = context.workspace
    presentation_path = workspace / "data" / "metadata" / "presentation.json"
    if not presentation_path.is_file():
        raise FileNotFoundError("Presentation metadata is missing; run extraction before code generation")
    presentation = json.loads(presentation_path.read_text(encoding="utf-8"))
    slide_records = []
    for index in range(1, int(presentation["slide_count"]) + 1):
        record_path = workspace / "data" / "metadata" / "slides" / f"slide_{index:03d}.json"
        if not record_path.is_file():
            raise FileNotFoundError(f"Slide extraction record is missing: {record_path.name}")
        slide_records.append(json.loads(record_path.read_text(encoding="utf-8")))

    engine_source = Path(__file__).resolve().parent
    engine_target = workspace / "src" / "pptx_engine"
    if engine_source.resolve() != engine_target.resolve():
        shutil.copytree(engine_source, engine_target, dirs_exist_ok=True, ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))
    slides_dir = workspace / "src" / "presentation" / "slides"
    slides_dir.mkdir(parents=True, exist_ok=True)
    for stale in slides_dir.glob("slide_*.py"):
        stale.unlink()
    (slides_dir / "__init__.py").write_text('"""Generated per-slide preservation specifications."""\n', encoding="utf-8")
    for record in slide_records:
        _write_slide_module(slides_dir / f"slide_{int(record['slide_number']):03d}.py", record)

    order_literal = repr([f"presentation.slides.slide_{i:03d}" for i in range(1, len(slide_records) + 1)])
    presentation_module = f'''"""Generated presentation-level facts from the inspected source package."""
SLIDE_COUNT = {len(slide_records)}
SLIDE_SIZE = {presentation.get("slide_size")!r}
SLIDE_ORDER_MODULES = {order_literal}
SOURCE_SHA256 = {context.source_sha256!r}
'''
    (workspace / "src" / "presentation" / "__init__.py").write_text('"""Generated presentation-specific source modules."""\n', encoding="utf-8")
    (workspace / "src" / "presentation" / "presentation.py").write_text(presentation_module, encoding="utf-8")

    root_main = '''"""Entry point for this generated, presentation-specific source project."""
from __future__ import annotations
import sys
from pathlib import Path
PROJECT_ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(PROJECT_ROOT / "src"))
from pptx_engine.project_cli import main
if __name__ == "__main__":
    raise SystemExit(main(project_root=PROJECT_ROOT))
'''
    (workspace / "main.py").write_text(root_main, encoding="utf-8")

    requirements_source = ENGINE_PROJECT_ROOT / "requirements.txt"
    if requirements_source.is_file():
        requirements_target = workspace / "requirements.txt"
        if requirements_source.resolve() != requirements_target.resolve():
            shutil.copy2(requirements_source, requirements_target)
    else:
        (workspace / "requirements.txt").write_text("lxml>=4.9\nnumpy>=1.24\nopencv-python-headless>=4.9\nscikit-image>=0.22\n", encoding="utf-8")
    size = presentation.get("slide_size") or {}
    features = presentation.get("features", {}).get("counts", {})
    readme = f'''# Generated PPTX source project: {context.input_path.name}

This workspace was generated independently for the input deck. It contains a reusable copy of the PPTX engine in `src/pptx_engine/`, plus {len(slide_records)} slide-specific Python modules in `src/presentation/slides/` and the full OOXML-derived metadata/media.

## Re-run this project

Install Python 3.10+ and `requirements.txt`; visual validation additionally needs LibreOffice and either Poppler (`pdftoppm`, `pdfinfo`) or `pypdfium2`. Run from this directory:

```bash
python -m pip install -r requirements.txt
python main.py doctor
python main.py extract
python main.py build
python main.py validate
python main.py validate --skip-visual
python main.py pipeline
```

The original package is stored at `input/original.pptx`. Build preserves it byte-for-byte at `output/recreated.pptx`; it does not flatten slides or approximate unsupported features. Validation outputs are stored under `output/validation/`.

## Detected source facts

- Slide count: {len(slide_records)}
- Canvas EMU / inches: {size.get('width_emu')} × {size.get('height_emu')} EMU; {size.get('width_inches')} × {size.get('height_inches')} inches
- Charts: {features.get('chart_parts', 0)}; tables: {features.get('tables', 0)}; media parts: {features.get('media_parts', 0)}

Unsupported or advanced source parts are listed in `data/metadata/features.json` and retained in the original OOXML package. Native editability is preserved through package-copy mode where it exists in the source. This does not claim that all features have been semantically reconstructed.
'''
    (workspace / "README.md").write_text(readme, encoding="utf-8")
    generated = {
        "generated_slide_modules": len(slide_records),
        "source_project": ".",
        "engine_copy": "src/pptx_engine",
    }
    manifest_path = workspace / "manifest.json"
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    manifest["generation"] = generated
    manifest_path.write_text(json.dumps(manifest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return generated
