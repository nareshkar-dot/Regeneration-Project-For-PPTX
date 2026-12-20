# PPTX Reverse Engineering & Regeneration Engine

A reusable Python engine that inspects arbitrary `.pptx` inputs, creates a separate source workspace for each input, extracts OOXML-derived metadata and media, generates slide-specific Python preservation modules, reproduces the original package, and validates it slide by slide.

The engine is presentation-agnostic: slide count, slide size, theme, layouts, content, and feature inventory are discovered from each supplied file. The bundled `data/source/central_banking.pptx` is a regression input, not a default or hardcoded target. A second, structurally different fixture (`tests/fixtures/second_design.pptx`) exercises a 3-slide 4:3 deck with a different theme, a native table, a cropped picture, and a chart.

## Preservation strategy and scope

The authoritative regeneration mode is **exact OOXML package preservation**. `build` copies the original PPTX package into the new output and verifies its SHA-256 against the source. It does not flatten slides into screenshots or reserialize parts that could lose unsupported features. Consequently, native editability and all source package components—including advanced/unsupported OOXML and relationships—are retained exactly in this mode.

Extraction is dynamic and includes presentation dimensions/order, slide-level object and text/run records, geometry, style XML, fonts/colors detectable in slide XML, images/media, relationships and missing-target checks, layouts/masters/themes, tables, charts, notes, animations/transitions and other feature indicators. Media bytes are copied without modification. Generated `slide_NNN.py` modules are presentation-specific preservation specifications that expose the source slide XML and extracted record; they are not a claim that every PowerPoint construct has been reimplemented as fresh native objects. Optional native-object helpers in the legacy `src/pptx_regen/` area are examples, not the regeneration path.

This distinction matters: the pipeline demonstrates faithful regeneration by retaining the original package, not complete semantic reverse engineering into new editable slide objects. Feature detectors are inventory aids and cannot recognize every vendor extension or interpret every feature's semantics. LibreOffice rendering can differ from Microsoft PowerPoint for unsupported or platform-dependent features. These limits are listed in each workspace's metadata and comparison report.

## Setup

Use Python 3.10+ and install dependencies in an isolated environment:

```bash
python -m venv .venv
. .venv/bin/activate
python -m pip install -r requirements.txt
```

Validation additionally needs LibreOffice and either Poppler (`pdftoppm`, `pdfinfo`) on `PATH` or `pypdfium2` (included in `requirements.txt`). On Debian/Ubuntu, you can optionally install Poppler with `sudo apt-get install libreoffice poppler-utils`.

## Commands

Run from this project's directory; supply an input to every deck command (`doctor` checks environment readiness without `--input`). The default workspace root is `workspaces/` beneath the project root; each deck gets a separate `<sanitized-name>-<source-sha256-prefix>` directory.

```bash
python main.py doctor
python main.py extract --input input/my_presentation.pptx
python main.py build --input input/my_presentation.pptx
python main.py validate --input input/my_presentation.pptx
python main.py validate --input input/my_presentation.pptx --skip-visual
python main.py report --input input/my_presentation.pptx
python main.py pipeline --input input/my_presentation.pptx
```

`pipeline` performs extraction, source generation, package-preserving build, rendering, and validation. `extract` also generates the per-deck Python project. `build`, `validate`, and `report` refresh extraction/generation for that input before acting. Optional `--workspace-root` selects a separate workspace collection. `--workspace` selects a specific workspace, but a manifest hash conflict is refused rather than overwritten. `--dpi` sets a common render resolution for validation/reporting.

Each workspace contains `input/original.pptx`, extracted JSON and a human-readable feasibility report at `data/metadata/extraction_report.md`, unmodified `data/assets/media/`, a copy of the reusable engine and generated slide modules under `src/`, a local `main.py`, requirements/README, and `output/recreated.pptx` plus `output/validation/`. The generated project is standalone and accepts its bundled source without `--input`:

```bash
cd workspaces/<deck-name>-<hash>
python -m pip install -r requirements.txt
python main.py pipeline
```

## Validation and results

For each slide, validation renders both decks using the same LibreOffice + Poppler settings, preserves original raster dimensions (no resize normalization), calculates raw absolute pixel differences and SSIM when dimensions match, and checks OOXML package parts, relationships, slide order, object positions, text/run XML, fonts, colors, geometry, picture crop, tables, animations, and transitions. It writes source/recreated renders, heatmaps, `metrics.json`, and a navigable `index.html` report. A package-copy baseline is expected to be byte-identical, but a passing result applies only to the tested source, renderer, and environment.

Run automated tests and syntax checks with:

```bash
python -m unittest discover -s tests -v
python -m compileall -q src tools tests main.py
```

## Multi-input demonstration

The checked-in validation record `test-results/universal_validation.md` describes the two inputs, workspace separation, engine source hashes, extraction inventories, package/visual comparison results, command checks, and limitations. The workspaces are independent: the 27-slide regression deck and 3-slide fixture have different source hashes, dimensions, slide-module counts, package part counts, and feature inventories. The core engine files were hashed before and after the second run; their aggregate manifest hash was unchanged.

## Legacy material

`src/pptx_regen/`, the older single-deck metadata in `data/metadata/`, and the former Phase 3–5 test artifacts are retained as historical regression material only. They are not imported by the universal CLI. Use `src/pptx_engine/` and the per-input workspace metadata for new presentations. `tools/LEGACY.md` identifies historical utilities; `tools/visual_compare_phase5.py` is now a generic command-line adapter and requires explicit `--source`, `--recreated`, and `--out` paths.
