# Final delivery validation

## Deliverable

The portable project archive is built from this directory and includes the original source deck, regenerated deck, all Python modules, all 27 slide modules, extracted media and JSON, configuration and requirements, documentation, tests, extraction reports, visual comparison HTML/metrics/renders/heatmaps, and validation records.

## Tested commands

Executed the documented commands against the project before packaging:

| Command | Result | Verified output |
|---|---|---|
| `python main.py extract` | PASS | `output/extraction_run.json`; extracted 19 media parts and inventoried 27 slides, 108 package parts, 107 relationships, and zero missing internal targets |
| `python main.py build` | PASS | `output/recreated.pptx`; SHA-256 `195746b692f4308aa448e00d2c86f2b8fee57c49bc094226547e758db1561a08` |
| `python main.py validate` | PASS | Re-rendered both decks, compared all slides, confirmed structural checks and generated visual report |
| `python main.py report` | PASS | Refreshed the navigable report at `output/visual_validation/index.html` and metrics at `output/visual_validation/metrics.json` |

All four commands resolve paths relative to `main.py` and were exercised from the project. The extraction command was additionally tested with the current working directory outside the project folder.

## Final validation results

- All 27 original and recreated slide renders are 1281 × 720 pixels and pixel-identical; each SSIM score is 1.0 and every page has zero changed pixels.
- All 108 PPTX package parts match byte-for-byte. The regenerated file SHA-256 matches the original.
- Structural checks match for all 27 slides; 41 relationship parts were checked and zero internal targets are missing.
- The source inventory contains 350 native shapes, 21 picture placements, 298 text nodes, and 19 media parts.
- Automated tests: 7 passed. Python compilation via `python -m compileall -q src tools tests main.py`: passed.
- A project text/code/JSON scan found no absolute Manus, sandbox, or temporary paths. The extraction report and package manifest use the bundled relative source path `data/source/central_banking.pptx`.

## Runtime prerequisites

- Python 3.10 or newer and packages in `requirements.txt`.
- LibreOffice and Poppler (`pdftoppm`, `pdfinfo`) for visual validation/report generation. These are external system executables; the Python package installation alone does not install them.

## Known limitations

- Regeneration is exact source-package preservation, not a newly laid out reconstruction. It retains native editability in the original PPTX.
- Chart/diagram-like visuals on slides 10, 12, 15, 17, 18, and 25 are source raster pictures; the original images are preserved but their underlying chart data is unavailable.
- Visual equality is verified with the recorded LibreOffice/Poppler rendering environment and does not imply equivalence across all PowerPoint renderers.
- Common native-object helper functions are not a complete implementation of every DrawingML feature; unsupported components remain preserved in the byte-copy regeneration path.
