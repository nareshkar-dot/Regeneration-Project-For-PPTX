# PPTX Extraction and Feasibility Report

- Source: `original.pptx`
- SHA-256: `5e630178826c5f4c04cd2e353ae7d564b7df9f532f3c3457b3b3e97ad0e0f2a7`
- Slides: 3
- Canvas: 10.0 × 7.5 inches
- Package parts: 46; media parts: 1; relationships: 42
- Missing internal relationship targets: 0

## Detected features and preservation assessment

The original package is retained byte-for-byte and is authoritative for regeneration, including parts whose semantics this extractor does not reconstruct.
Feature counts are based on OOXML parts/markup and may not capture every vendor extension or interpret inherited/theme-derived rendering.

| Feature | Detected/count | Strategy |
|---|---:|---|
| slides | 3 | Original OOXML package preserved |
| masters | 1 | Original OOXML package preserved |
| layouts | 11 | Original OOXML package preserved |
| themes | 1 | Original OOXML package preserved |
| media_parts | 1 | Original OOXML package preserved |
| chart_parts | 1 | Original OOXML package preserved |
| tables | 1 | Original OOXML package preserved |
| graphic_frames | 2 | Original OOXML package preserved |
| smartart_parts | 0 | Original OOXML package preserved |
| ole_parts | 0 | Original OOXML package preserved |
| embedding_parts | 1 | Original OOXML package preserved |
| embedded_workbook_parts | 1 | Original OOXML package preserved |
| notes_slides | 0 | Original OOXML package preserved |
| external_relationships | 0 | Original OOXML package preserved |
| animation_slides | 0 | Original OOXML package preserved |
| transition_slides | 0 | Original OOXML package preserved |
| embedded_fonts | 0 | Original OOXML package preserved |
| custom_xml_parts | 0 | Original OOXML package preserved |
| activex_parts | 0 | Original OOXML package preserved |
| vba_parts | 0 | Original OOXML package preserved |
| three_d_markup_present | True | Original OOXML package preserved |
| ink_markup_present | False | Original OOXML package preserved |

## Slide-by-slide complexity inventory

| Slide | OOXML part | Objects by type | Text nodes | Tables | Layout |
|---:|---|---|---:|---:|---|
| 1 | `ppt/slides/slide1.xml` | shape: 3 | 2 | 0 | `ppt/slideLayouts/slideLayout7.xml` |
| 2 | `ppt/slides/slide2.xml` | shape: 2, picture: 1, graphicFrame: 1 | 11 | 1 | `ppt/slideLayouts/slideLayout7.xml` |
| 3 | `ppt/slides/slide3.xml` | shape: 1, graphicFrame: 1 | 1 | 0 | `ppt/slideLayouts/slideLayout7.xml` |

## Feasibility and limitations

- The generated slide modules and JSON records expose the observed text, run properties, object geometry, style XML, images/crops, tables, and relationships where present.
- Exact-package regeneration retains native object editability as represented by the source; it does not claim to synthesize new native objects from the metadata.
- Unsupported or semantically unparsed elements are preserved in the original package rather than silently dropped or rasterized.
- Rendering fidelity is assessed separately by the validation phase using the selected LibreOffice/Poppler environment.
