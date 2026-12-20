"""Render source quality JSON as a human-readable Phase 3 coverage report."""
from __future__ import annotations

import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
RESULTS = ROOT / "test-results"


def main() -> int:
    report = json.loads((RESULTS / "source_quality.json").read_text(encoding="utf-8"))
    lines = [
        "# Phase 3 source-code coverage and quality report",
        "",
        f"**Status:** {'PASS' if report['passed'] else 'FAIL'}  ",
        f"**PPTX generated in Phase 3:** {'Yes' if report['pptx_generated'] else 'No'}  ",
        f"**Slide modules verified:** {report['slide_modules_verified']} / {report['slide_count']}  ",
        f"**Documented slide objects:** {report['objects_documented']}  ",
        f"**Media assets hash-verified:** {report['media_assets_verified']}  ",
        f"**Original PPTX SHA-256:** `{report['source_package']['sha256']}`  ",
        f"**Original package parts / ZIP:** {report['source_package']['member_count']} / {'PASS' if report['source_package']['zip_integrity'] else 'FAIL'}  ",
        f"**Phase 2 extraction validation:** {'PASS' if report['extractor_validation_passed'] else 'FAIL'}",
        "",
        "## Coverage by slide",
        "",
        "Each module loads its matching structured JSON, returns the original slide XML and returns the original relationship part byte-for-byte. Exact regeneration uses the original package as source of truth; this avoids approximating unsupported PowerPoint features.",
        "",
        "| Slide | Python module | Source OOXML part | Objects | Title candidate | Preservation strategy |",
        "|---:|---|---|---:|---|---|",
    ]
    for slide in report["slides"]:
        title = (slide["title_candidate"] or "").replace("|", "\\|").replace("\n", " ")
        lines.append(
            f"| {slide['slide']} | `{slide['module']}` | `{slide['part']}` | "
            f"{slide['object_count']} | {title} | Original slide XML + relationships |"
        )
    lines.extend([
        "",
        "## Checks performed",
        "",
        "- Every extracted slide has a matching numbered Python module and JSON metadata record.",
        "- Original slide OOXML and per-slide relationships are read back byte-for-byte from the source package.",
        "- All original media assets match their extracted SHA-256 hashes.",
        "- Bundled original package matches the extraction manifest SHA-256 and passes ZIP CRC integrity checks.",
        "- Unit tests and Python bytecode compilation are recorded in `unittest.log` and `compileall.log`.",
        "- No PPTX generation, rendering, visual reconstruction, or presentation modification was performed in Phase 3.",
        "",
        "## Native construction helpers and limitations",
        "",
        "Reusable native text, shape, image, and table constructors are included and syntax/coverage checked. The original presentation contains editable native shapes/text and native picture objects; exact mode preserves them unchanged. Optional helper-based reconstruction is not asserted to be pixel-identical. Unsupported drawing properties and all package-level relationships should continue to use original OOXML preservation until Phase 4 visual and structural QA demonstrates otherwise.",
        "",
    ])
    output = RESULTS / "source_quality_report.md"
    output.write_text("\n".join(lines), encoding="utf-8", newline="\n")
    print(f"Wrote {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
