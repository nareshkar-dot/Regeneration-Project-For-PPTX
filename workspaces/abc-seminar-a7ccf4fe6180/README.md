# Generated PPTX source project: ABC-SEMINAR.pptx

This workspace was generated independently for the input deck. It contains a reusable copy of the PPTX engine in `src/pptx_engine/`, plus 7 slide-specific Python modules in `src/presentation/slides/` and the full OOXML-derived metadata/media.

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

- Slide count: 7
- Canvas EMU / inches: 12192000 × 6858000 EMU; 13.333333333333334 × 7.5 inches
- Charts: 0; tables: 0; media parts: 18

Unsupported or advanced source parts are listed in `data/metadata/features.json` and retained in the original OOXML package. Native editability is preserved through package-copy mode where it exists in the source. This does not claim that all features have been semantically reconstructed.
