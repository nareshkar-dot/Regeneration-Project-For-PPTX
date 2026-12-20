# PPTX extraction report

**Input:** `data/source/central_banking.pptx` (bundled project-relative source)  
**SHA-256:** `195746b692f4308aa448e00d2c86f2b8fee57c49bc094226547e758db1561a08`  
**Slide count:** 27  
**Package parts preserved:** 108  
**Embedded media files extracted:** 19  
**Picture placements:** 21  
**Native tables / chart parts / SmartArt parts:** 0 / 0 / 0  
**Slides with animation / transition markup:** 0 / 0  
**External relationships:** 0  
**Reconstruction status:** Not started; this run extracted and preserved source information only.

## Validation results

| Check | Result | Details |
|---|---|---|
| Slide count | PASS | 27 declared, 27 extracted |
| Text content | PASS | 298 source text nodes; 0 slide mismatches |
| Media extraction | PASS | 19 package media parts, 19 copied and hash-checked |
| Internal relationships | PASS | 0 missing targets; 0 undeclared references |
| Raw package preservation | PASS | 108 source parts, 108 verified copies |
| Original backup | PASS | byte-for-byte SHA-256 comparison |
| XML parsing | PASS | 0 XML parse errors |
| ZIP integrity | PASS | CRC/member test |

## Slide inventory

| Slide | Title candidate | Top-level objects | All-level objects | Images | Tables | Text paragraphs | Text validated |
|---:|---|---:|---:|---:|---:|---:|---|
| 1 | SAMPLE TRAINING DECK  //  BUSINESS, FINANCE & ECONOMICS | 7 (pic=1, sp=6) | 7 | 1 | 0 | 8 | PASS |
| 2 | AGENDA | 27 (sp=27) | 27 | 0 | 0 | 28 | PASS |
| 3 | THE MANDATE | 6 (pic=1, sp=5) | 6 | 1 | 0 | 5 | PASS |
| 4 | What a central bank actually does | 22 (pic=1, sp=21) | 22 | 1 | 0 | 23 | PASS |
| 5 | The four jobs, and the tool that sits behind each one | 13 (sp=13) | 13 | 0 | 0 | 19 | PASS |
| 6 | Where the institution came from | 22 (pic=1, sp=21) | 22 | 1 | 0 | 23 | PASS |
| 7 | The system in numbers | 32 (sp=32) | 32 | 0 | 0 | 32 | PASS |
| 8 | IN NORMAL TIMES | 6 (pic=1, sp=5) | 6 | 1 | 0 | 5 | PASS |
| 9 | Inflation targeting, and where 2 percent came from | 22 (pic=1, sp=21) | 22 | 1 | 0 | 23 | PASS |
| 10 | How one interest rate reaches the price of groceries | 9 (pic=1, sp=8) | 9 | 1 | 0 | 8 | PASS |
| 11 | Two jobs that only a central bank can do | 13 (pic=2, sp=11) | 13 | 2 | 0 | 13 | PASS |
| 12 | Supervision is the half of the job that never makes the news | 10 (pic=1, sp=9) | 10 | 1 | 0 | 15 | PASS |
| 13 | When the rate runs out of room | 22 (pic=1, sp=21) | 22 | 1 | 0 | 23 | PASS |
| 14 | THE INFLATION FIGHT | 6 (pic=1, sp=5) | 6 | 1 | 0 | 5 | PASS |
| 15 | Three central banks aim at 2 percent, and in 2022 all three were far away | 9 (pic=1, sp=8) | 9 | 1 | 0 | 8 | PASS |
| 16 | How the surge actually happened | 22 (pic=1, sp=21) | 22 | 1 | 0 | 23 | PASS |
| 17 | From near zero to 5.5 percent in sixteen months | 10 (pic=1, sp=9) | 10 | 1 | 0 | 13 | PASS |
| 18 | Same shock, three different peaks and three different starting points | 9 (pic=1, sp=8) | 9 | 1 | 0 | 8 | PASS |
| 19 | What the tightening cycle settled, and what it did not | 13 (sp=13) | 13 | 0 | 0 | 19 | PASS |
| 20 | INDEPENDENCE | 6 (pic=1, sp=5) | 6 | 1 | 0 | 5 | PASS |
| 21 | Independence was granted, not discovered | 22 (pic=1, sp=21) | 22 | 1 | 0 | 23 | PASS |
| 22 | Why independence is under pressure, and what the evidence says about it | 13 (sp=13) | 13 | 0 | 0 | 19 | PASS |
| 23 | "The elected government sets the target. The independent committee chooses how to hit it. Remove either half and the arrangement stops working." | 7 (pic=1, sp=6) | 7 | 1 | 0 | 6 | PASS |
| 24 | WHAT COMES NEXT | 5 (sp=5) | 5 | 0 | 0 | 5 | PASS |
| 25 | The balance sheet never went back, and that is the open question | 9 (pic=1, sp=8) | 9 | 1 | 0 | 8 | PASS |
| 26 | Digital central bank money is close, and still conditional | 22 (pic=1, sp=21) | 22 | 1 | 0 | 23 | PASS |
| 27 | CLOSING TAKEAWAYS | 7 (sp=7) | 7 | 0 | 0 | 10 | PASS |

## Extracted artifacts

- `metadata/presentation.json`: slide order, dimensions, layout use, package metadata, themes, masters, and layouts.
- `metadata/slides/slide_NNN.json`: slide objects, text bodies, individual runs, geometry, fills, borders, image crops, tables, and relationships.
- `metadata/relationships.json`: package relationships and target checks.
- `metadata/package_manifest.json`: every package part, content type, ZIP sizes/CRC, and SHA-256.
- `metadata/component_inventory.json`: namespaced XML element inventory by part. This makes unmodeled markup visible rather than silently discarding it.
- `metadata/charts/`: chart type, series caches, axes, and embedded workbook references when chart parts exist.
- `assets/media/`: exact copies of original `ppt/media` parts with file hashes and raster dimensions where readable.
- `preserved_package/`: byte-identical copies of all package parts, including XML and unsupported components.
- `preserved/original.pptx`: byte-identical input backup.

## Unsupported or partial extraction

The source package contains no native chart, table, or SmartArt parts. The prior inspection identified chart/diagram-like visuals on slides 10, 12, 15, 17, 18, and 25 as embedded pictures; the extractor preserves each picture and its placement/crop but does not infer its data model. The extractor interprets standard slide text/shapes/pictures, tables, common DrawingML chart caches, themes, masters, layouts, and relationships. All remaining markup and package parts remain unchanged in `preserved_package/`, are listed in the package manifest, and are indexed by XML element name. Chart workbooks are preserved as package parts; only chart data caches and references are parsed into JSON. Any relationship, XML, image, or text validation failures appear in `validation.json` and must be resolved or explicitly documented before using the extraction downstream.
