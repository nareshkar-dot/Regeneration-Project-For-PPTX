# Universal Engine — Multi-Input Validation Record

## Result

The same `src/pptx_engine/` implementation was run against two structurally different PPTX files without deck-specific engine edits between runs. Both completed extraction, generated source modules, exact-package build, and slide-by-slide validation successfully. Workspaces are independently named by sanitized input filename plus the SHA-256 prefix; manifest hash checks reject reuse of a workspace for different input bytes.

## Inputs and adaptations

| Input | Source SHA-256 | Slides / canvas | OOXML parts | Media | Generated slide modules | Detected distinctions |
|---|---|---|---:|---:|---:|---|
| `data/source/central_banking.pptx` | `195746b692f4308aa448e00d2c86f2b8fee57c49bc094226547e758db1561a08` | 27 / 13⅓ × 7.5 in (16:9) | 108 | 19 | 27 | 350 shapes, 21 picture placements, 298 text nodes; no chart or table parts |
| `tests/fixtures/second_design.pptx` | `5e630178826c5f4c04cd2e353ae7d564b7df9f532f3c3457b3b3e97ad0e0f2a7` | 3 / 10 × 7.5 in (4:3) | 46 | 1 | 3 | 6 shapes, 1 picture, 2 graphic frames, 1 native table, 1 chart part, 1 embedded chart workbook |

Distinct workspaces:

- `workspaces/central_banking-195746b692f4/`
- `workspaces/second_design-5e630178826c/`

The fixture was generated from `tests/fixtures/create_second_design.py`; `zipfile.testzip()` reported no corrupt package members. Its native chart and table were independently counted through `python-pptx`, in addition to the engine's OOXML detector. Extracted media payloads were verified byte-identical to their package parts. Both inputs reported zero missing internal relationship targets.

## Core-source immutability

The sorted SHA-256 manifest of all eight Python files in `src/pptx_engine/` was captured before the final first-deck run and again after the second-deck run. The manifests were byte-identical. Their aggregate SHA-256 is:

`c73ca8745e9e86b39ac4cb80a378ea369dd246d60ec8f59eae80e82fb1d97cf4`

The file `test-results/engine_source_hashes.sha256` contains the individual hashes and passes `sha256sum -c` from the project root. Presentation-specific slide module counts, metadata, assets, and outputs vary; the reusable engine remains the same.

## Build and QA results

Validation used LibreOffice PDF rendering and Poppler `pdftoppm` rasterization at 96 DPI, with raw pixel comparison (no resize normalization), OpenCV difference maps, and scikit-image SSIM. OOXML parts, slide order, relationships, text/run markup, object signatures, positions, geometry, colors, and image crop information were compared.

| Input | Build | Exact package SHA | Package parts identical | Slide renders pixel-identical | SSIM mean/min | Missing relationships |
|---|---|---|---:|---:|---:|---:|
| central_banking regression deck | PASS | Yes | 108 / 108 | 27 / 27 | 1.000000 / 1.000000 | 0 |
| second design fixture | PASS | Yes | 46 / 46 | 3 / 3 | 1.000000 / 1.000000 | 0 |

These are observed results for these two exact source files and this renderer environment—not a claim that every PowerPoint feature or every PPTX file is universally supported. Exact source-package preservation is the reason these generated outputs are byte-identical; the tests do not establish that a separate semantic reconstruction from generated slide code would match.

## Commands and tests

The required `extract`, `build`, `validate`, `report`, and `pipeline` subcommands were exercised with explicit `--input` values. Both deck inputs were run through the full pipeline. `build`, `validate`, and `report` were also separately exercised against both inputs. The second generated workspace's own `main.py pipeline` ran successfully using its bundled engine and source. The installed `pptx-engine --help` command and generic explicit-path comparator wrapper were checked.

Automated verification:

- `python -m compileall -q src tools tests main.py` — passed.
- `python -m unittest discover -s tests -v` — 5 tests passed, covering CLI surface, dynamic extraction for both decks, distinct adaptive workspaces, hash-collision refusal, and the second deck's slide/canvas/chart/table/picture structure.
- `sha256sum -c test-results/engine_source_hashes.sha256` — all 8 core engine files passed.

## Reports and generated outputs

- Central deck extraction report: `workspaces/central_banking-195746b692f4/data/metadata/extraction_report.md`
- Central deck comparison report: `workspaces/central_banking-195746b692f4/output/validation/index.html`
- Second deck extraction report: `workspaces/second_design-5e630178826c/data/metadata/extraction_report.md`
- Second deck comparison report: `workspaces/second_design-5e630178826c/output/validation/index.html`
- Machine-readable metrics are adjacent to each HTML report at `output/validation/metrics.json`.
- Each workspace contains its own `input/original.pptx`, extracted assets/JSON, generated slide modules, reusable engine copy, `output/recreated.pptx`, and validation artifacts.

## Known limitations and compatibility boundary

1. This baseline preserves the original OOXML package byte-for-byte. It is not a complete semantic reconstruction of every chart, SmartArt diagram, animation, extension, shape effect, or theme inheritance rule into fresh native objects. Generated slide-specific Python modules expose per-slide preservation specifications and source XML; they do not independently synthesize modified slide content.
2. The original PPTX must accompany each standalone generated project because the original package is the authoritative source for unsupported semantics and advanced features. Media extracted into the workspace is also retained independently.
3. Detection is based on OOXML paths, relationship types, and XML markup. An indicator such as `three_d_markup_present` means relevant markup was detected; it is not a visual semantic classifier. Unknown vendor extensions may not be explicitly classified even though exact-copy mode retains their package parts.
4. Visual results are renderer-specific. Microsoft PowerPoint, LibreOffice versions, installed fonts, operating systems, and linked/external resources can render differently. SSIM and pixel equality apply only to the recorded rendering environment.
5. The integration sample contains two decks. It demonstrates different slide counts, canvas proportions, media, chart/table content, and styles, but it cannot establish compatibility with every `.pptx` producer or every advanced OOXML feature.
6. Native editability is preserved where it exists in the source package. The pipeline does not promise that unsupported elements can be edited through generated Python constructors.
