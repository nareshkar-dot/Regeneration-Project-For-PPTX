# PPTX Extraction and Feasibility Report

- Source: `demo-3.pptx`
- SHA-256: `21f7af7a0b98ba0b0a04f3c581c46601e337e99fb3792a6039a75f5ab0f54935`
- Slides: 10
- Canvas: 10.0 × 5.625 inches
- Package parts: 61; media parts: 4; relationships: 65
- Missing internal relationship targets: 0

## Detected features and preservation assessment

The original package is retained byte-for-byte and is authoritative for regeneration, including parts whose semantics this extractor does not reconstruct.
Feature counts are based on OOXML parts/markup and may not capture every vendor extension or interpret inherited/theme-derived rendering.

| Feature | Detected/count | Strategy |
|---|---:|---|
| slides | 10 | Original OOXML package preserved |
| masters | 1 | Original OOXML package preserved |
| layouts | 3 | Original OOXML package preserved |
| themes | 2 | Original OOXML package preserved |
| media_parts | 4 | Original OOXML package preserved |
| chart_parts | 0 | Original OOXML package preserved |
| tables | 1 | Original OOXML package preserved |
| graphic_frames | 1 | Original OOXML package preserved |
| smartart_parts | 0 | Original OOXML package preserved |
| ole_parts | 0 | Original OOXML package preserved |
| embedding_parts | 0 | Original OOXML package preserved |
| embedded_workbook_parts | 0 | Original OOXML package preserved |
| notes_slides | 8 | Original OOXML package preserved |
| external_relationships | 0 | Original OOXML package preserved |
| animation_slides | 0 | Original OOXML package preserved |
| transition_slides | 0 | Original OOXML package preserved |
| embedded_fonts | 0 | Original OOXML package preserved |
| custom_xml_parts | 0 | Original OOXML package preserved |
| activex_parts | 0 | Original OOXML package preserved |
| vba_parts | 0 | Original OOXML package preserved |
| three_d_markup_present | False | Original OOXML package preserved |
| ink_markup_present | False | Original OOXML package preserved |

## Slide-by-slide complexity inventory

| Slide | OOXML part | Objects by type | Text nodes | Tables | Layout |
|---:|---|---|---:|---:|---|
| 1 | `ppt/slides/slide1.xml` | shape: 2 | 2 | 0 | `ppt/slideLayouts/slideLayout2.xml` |
| 2 | `ppt/slides/slide2.xml` | shape: 3, picture: 1 | 7 | 0 | `ppt/slideLayouts/slideLayout3.xml` |
| 3 | `ppt/slides/slide3.xml` | shape: 3, picture: 1 | 8 | 0 | `ppt/slideLayouts/slideLayout3.xml` |
| 4 | `ppt/slides/slide4.xml` | shape: 20 | 12 | 0 | `ppt/slideLayouts/slideLayout3.xml` |
| 5 | `ppt/slides/slide5.xml` | picture: 1 | 0 | 0 | `ppt/slideLayouts/slideLayout3.xml` |
| 6 | `ppt/slides/slide6.xml` | shape: 3 | 8 | 0 | `ppt/slideLayouts/slideLayout3.xml` |
| 7 | `ppt/slides/slide7.xml` | shape: 2, graphicFrame: 1 | 16 | 1 | `ppt/slideLayouts/slideLayout3.xml` |
| 8 | `ppt/slides/slide8.xml` | picture: 1 | 0 | 0 | `ppt/slideLayouts/slideLayout3.xml` |
| 9 | `ppt/slides/slide9.xml` | shape: 3 | 7 | 0 | `ppt/slideLayouts/slideLayout3.xml` |
| 10 | `ppt/slides/slide10.xml` | shape: 3 | 7 | 0 | `ppt/slideLayouts/slideLayout3.xml` |

## Feasibility and limitations

- The generated slide modules and JSON records expose the observed text, run properties, object geometry, style XML, images/crops, tables, and relationships where present.
- Exact-package regeneration retains native object editability as represented by the source; it does not claim to synthesize new native objects from the metadata.
- Unsupported or semantically unparsed elements are preserved in the original package rather than silently dropped or rasterized.
- Rendering fidelity is assessed separately by the validation phase using the selected LibreOffice/Poppler environment.
