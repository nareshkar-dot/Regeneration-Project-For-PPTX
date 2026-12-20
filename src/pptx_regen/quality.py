"""Read-only source-project completeness and integrity checks; never writes a PPTX."""
from __future__ import annotations

import importlib
import hashlib
from pathlib import Path
from typing import Any
from zipfile import ZipFile

from .metadata import ASSET_ROOT, METADATA_ROOT, SOURCE_PPTX, all_slide_numbers, load_presentation_metadata, load_slide_metadata, read_json
from .package import verify_source_package


def _sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def run_quality_checks() -> dict[str, Any]:
    """Validate checked-in code/data completeness without regenerating a presentation."""
    pres = load_presentation_metadata()
    slides = all_slide_numbers()
    declared = pres["slide_count_extracted"]
    if slides != list(range(1, declared + 1)):
        raise AssertionError(f"Slide metadata sequence mismatch: {slides}")

    module_checks = []
    package_parts: set[str]
    with ZipFile(SOURCE_PPTX, "r") as source_zip:
        package_parts = set(source_zip.namelist())
        for number in slides:
            module = importlib.import_module(f"pptx_regen.slides.slide_{number:03d}")
            record = load_slide_metadata(number)
            if module.SLIDE_NUMBER != number or module.SLIDE_PART != record["part"]:
                raise AssertionError(f"Slide module {number} does not match extracted metadata")
            if module.SLIDE_PART not in package_parts:
                raise AssertionError(f"Missing original slide part {module.SLIDE_PART}")
            rels_part = module.SLIDE_PART.rsplit("/", 1)[0] + "/_rels/" + module.SLIDE_PART.rsplit("/", 1)[1] + ".rels"
            if rels_part not in package_parts:
                raise AssertionError(f"Missing original slide relationship part {rels_part}")
            if module.load_spec() != record:
                raise AssertionError(f"Slide module {number} does not return its matching JSON metadata")
            if module.original_slide_xml() != source_zip.read(module.SLIDE_PART):
                raise AssertionError(f"Slide module {number} does not return exact original slide XML")
            if module.original_relationships_xml() != source_zip.read(rels_part):
                raise AssertionError(f"Slide module {number} does not return exact original relationship XML")
            module_checks.append({
                "slide": number,
                "module": f"pptx_regen.slides.slide_{number:03d}",
                "part": module.SLIDE_PART,
                "relationships_part": rels_part,
                "object_count": module.OBJECT_COUNT,
                "title_candidate": module.TITLE_CANDIDATE,
                "preservation_strategy": "reuse original editable slide XML and relationship graph",
            })

    media_manifest = read_json(METADATA_ROOT / "media_manifest.json")
    verified_media = 0
    for entry in media_manifest["media"]:
        path = ASSET_ROOT / Path(entry["output_path"]).name
        if not path.is_file() or _sha256(path) != entry["sha256"]:
            raise AssertionError(f"Media asset missing or changed: {path}")
        verified_media += 1

    source_verification = verify_source_package()
    validation = read_json(METADATA_ROOT / "validation.json")
    if not validation.get("overall_passed"):
        raise AssertionError("Phase 2 extraction validation is not passing")

    total_objects = sum(item["object_count"] for item in module_checks)
    return {
        "passed": True,
        "pptx_generated": False,
        "slide_count": len(module_checks),
        "slide_modules_verified": len(module_checks),
        "objects_documented": total_objects,
        "media_assets_verified": verified_media,
        "source_package": source_verification,
        "extractor_validation_passed": validation["overall_passed"],
        "checks": {
            "slide_metadata_complete": True,
            "slide_modules_complete": True,
            "original_slide_parts_present": True,
            "original_relationship_parts_present": True,
            "media_hashes_match": True,
            "source_package_hash_matches_manifest": True,
            "source_package_zip_integrity": True,
            "phase2_validation_passed": True,
            "pptx_generation_skipped_by_design": True,
        },
        "slides": module_checks,
        "preservation_strategy": (
            "Exact regeneration is source-package-first: copy the original OOXML package byte-for-byte. "
            "All source shapes, editable text, native objects, relationships, themes, layouts and unsupported "
            "parts therefore remain unchanged. Python-PPTX component helpers are available for explicit "
            "native reconstruction, but are not used by the exact-preservation path."
        ),
    }
