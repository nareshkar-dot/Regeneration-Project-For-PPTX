# Phase 5 — Visual validation and correction

## Outcome

**Pass. No corrective changes were indicated by the comparison.** The regeneration project was executed again immediately before validation. It recreated `output/recreated.pptx` using the byte-preserving OOXML-package strategy. The regenerated PPTX SHA-256 is `195746b692f4308aa448e00d2c86f2b8fee57c49bc094226547e758db1561a08`, identical to the bundled source deck.

The full per-slide report, including original/recreated renders, difference heatmaps, raw metrics, structural signatures, detected issues, and correction status, is `../output/visual_validation/index.html`. Machine-readable details are in `../output/visual_validation/metrics.json`.

## Method

- Original: `data/source/central_banking.pptx`.
- Regenerated: `output/recreated.pptx`.
- Both files were independently rendered using LibreOffice with the same rendering path and Poppler `pdftoppm` rasterization at 96 DPI.
- Both produced 27 pages. Each corresponding page is 1281 × 720 pixels; dimensions were checked before pixel comparisons. No image resizing was used to make a comparison pass.
- OpenCV calculated raw per-channel absolute differences, mean absolute error, changed-pixel counts/fraction, and an unscaled absolute-difference heatmap. Black heatmap pixels mean zero difference; no contrast stretching is applied.
- SSIM was calculated directly on the original and recreated rendered arrays with `skimage.metrics.structural_similarity`; scores were not adjusted.
- An OOXML comparison independently checked package part names and bytes, slide ordering and dimensions, object counts and signatures, positions/dimensions/rotation, text/run formatting, font attributes, colors/fills/lines/shape geometry, picture placement/crops/relationships, transitions/animations, and package relationship targets.

The software and rendering versions and the unabridged per-slide output are recorded in `../output/visual_validation/metrics.json`.

## Measured results

| Check | Result |
|---|---:|
| Slide count / order | 27 / matches |
| Page pixel dimensions | 1281 × 720 for every page in both decks |
| Pixel-identical pages | 27 / 27 |
| Changed pixels | 0 on every page |
| Mean absolute error | 0.0 on every page (0–255 channel scale) |
| SSIM | 1.0 on every page; mean 1.0, minimum 1.0 |
| Source OOXML package parts | 108 |
| Byte-identical package parts | 108 / 108 |
| Package SHA-256 | Identical |
| Relationship parts checked | 41 per deck |
| Missing relationship targets | 0 |
| Structural slide signatures | 27 / 27 match |

### Structural editability and content inventory

The source package contains 350 native shape objects, 21 native picture placements, and 298 editable text nodes. Picture crop/transform and relationship signatures were compared for all 21 picture placements. No graphic frames, connectors, groups, or native tables were detected. The package contains no native chart or SmartArt parts, no slide animations or transitions, and no external relationships. The chart/diagram-like images on slides 10, 12, 15, 17, 18, and 25 are raster pictures in the source; their original image bytes and placement/crop metadata remain preserved, but their underlying chart data is not available to edit as native chart objects.

The deck was not flattened into screenshots: the original editable elements and package structure are retained byte-for-byte by the regeneration path. The separate native-object helper constructors are not exercised by this exact-preservation validation and should not be interpreted as an independently reconstructed deck.

## Detected issues and correction status

No visual, structural, geometry, text/style, image-crop, slide-order, dimension, or relationship differences were detected. The heatmaps are black because every compared channel value matches; this is the measured result, not a hidden or contrast-suppressed difference. No correction was necessary. The source project was regenerated and the full comparison was run after regeneration to close the validation loop.

## Remaining limitations

- This evidence establishes exact preservation for the package-copy regeneration mode and these same-renderer visual comparisons. It does not establish cross-renderer equivalence or validate a newly authored native-object reconstruction.
- Rasterized chart/diagram-like visuals preserve appearance, not unavailable chart data or native chart editability.
- The optional native-object helper functions cover common object types and do not claim to model every PowerPoint/DrawingML feature. Unsupported package components remain safe in the byte-preservation path but may not be recreated by those helpers.
- As with any PDF-render-based check, visual validation is tied to the recorded LibreOffice/Poppler environment and settings.
