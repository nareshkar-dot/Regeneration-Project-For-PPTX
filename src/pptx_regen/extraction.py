"""Portable OOXML extraction into bundled project assets and JSON metadata."""
from __future__ import annotations

import hashlib
import json
import posixpath
from pathlib import Path, PurePosixPath
from typing import Any
from zipfile import BadZipFile, ZipFile

from lxml import etree

from .metadata import ASSET_ROOT, PROJECT_ROOT, SOURCE_PPTX

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"p": P_NS, "a": A_NS, "r": R_NS, "rel": PKG_REL_NS}
OBJECT_TAGS = {
    f"{{{P_NS}}}sp": "shape",
    f"{{{P_NS}}}pic": "picture",
    f"{{{P_NS}}}graphicFrame": "graphicFrame",
    f"{{{P_NS}}}cxnSp": "connector",
    f"{{{P_NS}}}grpSp": "group",
}


def _xml(zf: ZipFile, part: str) -> etree._Element:
    return etree.fromstring(zf.read(part))


def _serialize(node: etree._Element | None) -> str | None:
    if node is None:
        return None
    return etree.tostring(node, encoding="unicode", with_tail=False)


def _sha256_bytes(content: bytes) -> str:
    return hashlib.sha256(content).hexdigest()


def _relationship_source(rels_part: str) -> str:
    if rels_part == "_rels/.rels":
        return ""
    directory, marker, filename = rels_part.rpartition("/_rels/")
    if not marker or not filename.endswith(".rels"):
        raise ValueError(f"Not a package relationships part: {rels_part}")
    source_filename = filename[:-5]
    return f"{directory}/{source_filename}" if directory else source_filename


def _resolve_target(source_part: str, target: str) -> str:
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    return posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))


def _relationship_inventory(zf: ZipFile, names: set[str]) -> dict[str, Any]:
    checked = 0
    relationship_count = 0
    external_count = 0
    missing: list[dict[str, str]] = []
    for rels_part in sorted(name for name in names if name.endswith(".rels")):
        checked += 1
        source_part = _relationship_source(rels_part)
        root = _xml(zf, rels_part)
        for rel in root.findall("rel:Relationship", NS):
            relationship_count += 1
            target = rel.get("Target", "")
            if rel.get("TargetMode") == "External":
                external_count += 1
                continue
            target_part = _resolve_target(source_part, target)
            if target_part not in names:
                missing.append({"relationship_part": rels_part, "target": target, "resolved_target": target_part})
    return {
        "relationship_parts_checked": checked,
        "relationship_count": relationship_count,
        "external_relationship_count": external_count,
        "missing_internal_targets": missing,
        "passed": not missing,
    }


def _slide_order(zf: ZipFile, names: set[str]) -> list[str]:
    presentation_part = "ppt/presentation.xml"
    rels_part = "ppt/_rels/presentation.xml.rels"
    if presentation_part not in names or rels_part not in names:
        raise ValueError("The PPTX is missing its presentation or presentation relationships part")
    rel_root = _xml(zf, rels_part)
    rel_targets = {
        rel.get("Id"): _resolve_target(presentation_part, rel.get("Target", ""))
        for rel in rel_root.findall("rel:Relationship", NS)
        if rel.get("TargetMode") != "External"
    }
    presentation = _xml(zf, presentation_part)
    slide_list = presentation.find("p:sldIdLst", NS)
    if slide_list is None:
        return sorted((name for name in names if name.startswith("ppt/slides/slide") and name.endswith(".xml")))
    ordered: list[str] = []
    for slide_id in slide_list.findall("p:sldId", NS):
        rel_id = slide_id.get(f"{{{R_NS}}}id")
        target = rel_targets.get(rel_id)
        if not target or target not in names:
            raise ValueError(f"Slide relationship {rel_id!r} is missing or invalid")
        ordered.append(target)
    return ordered


def _object_record(node: etree._Element) -> dict[str, Any]:
    kind = OBJECT_TAGS[node.tag]
    c_nv_pr = node.find(".//p:cNvPr", NS)
    xfrm = node.find(".//a:xfrm", NS)
    geometry: dict[str, Any] | None = None
    if xfrm is not None:
        off = xfrm.find("a:off", NS)
        ext = xfrm.find("a:ext", NS)
        geometry = {
            "x_emu": int(off.get("x", "0")) if off is not None else None,
            "y_emu": int(off.get("y", "0")) if off is not None else None,
            "width_emu": int(ext.get("cx", "0")) if ext is not None else None,
            "height_emu": int(ext.get("cy", "0")) if ext is not None else None,
            "rotation": xfrm.get("rot"),
        }

    text_body = node.find("p:txBody", NS)
    paragraphs: list[dict[str, Any]] = []
    if text_body is not None:
        for paragraph in text_body.findall("a:p", NS):
            runs: list[dict[str, Any]] = []
            for child in paragraph:
                if child.tag not in (f"{{{A_NS}}}r", f"{{{A_NS}}}fld"):
                    continue
                text_node = child.find("a:t", NS)
                properties = child.find("a:rPr", NS)
                if properties is None:
                    properties = child.find("a:fldPr", NS)
                runs.append({
                    "kind": etree.QName(child).localname,
                    "text": text_node.text if text_node is not None and text_node.text is not None else "",
                    "properties_xml": _serialize(properties),
                })
            paragraphs.append({
                "text": "".join(node.text or "" for node in paragraph.findall(".//a:t", NS)),
                "paragraph_properties_xml": _serialize(paragraph.find("a:pPr", NS)),
                "end_paragraph_properties_xml": _serialize(paragraph.find("a:endParaRPr", NS)),
                "runs": runs,
            })

    return {
        "kind": kind,
        "name": c_nv_pr.get("name") if c_nv_pr is not None else None,
        "object_id": c_nv_pr.get("id") if c_nv_pr is not None else None,
        "geometry": geometry,
        "paragraphs": paragraphs,
    }


def _slide_record(zf: ZipFile, part: str, number: int) -> dict[str, Any]:
    root = _xml(zf, part)
    object_nodes = [node for node in root.iter() if node.tag in OBJECT_TAGS]
    objects = [_object_record(node) for node in object_nodes]
    counts = {kind: sum(1 for item in objects if item["kind"] == kind) for kind in OBJECT_TAGS.values()}
    text_nodes = root.findall(".//a:t", NS)
    return {
        "slide_number": number,
        "package_part": part,
        "object_counts": counts,
        "object_count_total": len(objects),
        "text_node_count": len(text_nodes),
        "text_content": [node.text or "" for node in text_nodes],
        "objects": objects,
        "slide_xml_sha256": _sha256_bytes(zf.read(part)),
    }


def extract_original(source: Path = SOURCE_PPTX) -> dict[str, Any]:
    """Extract source media and a fresh slide/relationship inventory.

    Existing detailed Phase 2 JSON is retained; this command refreshes media files
    byte-for-byte from the bundled deck and writes an auditable runtime inventory
    to ``output/extraction_run.json`` using only paths inside this project.
    """
    source = Path(source).resolve()
    if not source.is_file():
        raise FileNotFoundError(f"Source PowerPoint not found: {source}")
    try:
        zf = ZipFile(source, "r")
    except BadZipFile as exc:
        raise ValueError(f"Source is not a valid PPTX/ZIP package: {source.name}") from exc

    ASSET_ROOT.mkdir(parents=True, exist_ok=True)
    with zf:
        bad_member = zf.testzip()
        if bad_member:
            raise ValueError(f"Corrupt PPTX package member: {bad_member}")
        names_list = zf.namelist()
        names = set(names_list)
        media_parts = sorted(name for name in names if name.startswith("ppt/media/") and not name.endswith("/"))
        media_records: list[dict[str, Any]] = []
        for part in media_parts:
            relative = PurePosixPath(part).relative_to("ppt/media")
            if ".." in relative.parts or relative.is_absolute():
                raise ValueError(f"Unsafe media package path: {part}")
            output_path = ASSET_ROOT.joinpath(*relative.parts)
            output_path.parent.mkdir(parents=True, exist_ok=True)
            payload = zf.read(part)
            output_path.write_bytes(payload)
            media_records.append({
                "package_part": part,
                "output_path": output_path.relative_to(PROJECT_ROOT).as_posix(),
                "size_bytes": len(payload),
                "sha256": _sha256_bytes(payload),
                "byte_identical_to_package_part": output_path.read_bytes() == payload,
            })

        order = _slide_order(zf, names)
        presentation_root = _xml(zf, "ppt/presentation.xml")
        slide_size = presentation_root.find("p:sldSz", NS)
        dimensions = None if slide_size is None else {
            "width_emu": int(slide_size.get("cx", "0")),
            "height_emu": int(slide_size.get("cy", "0")),
            "type": slide_size.get("type"),
        }
        slides = [_slide_record(zf, part, index) for index, part in enumerate(order, 1)]
        relations = _relationship_inventory(zf, names)
        package_parts = sorted(names_list)
        counts = {
            "package_parts": len(names_list),
            "xml_parts": sum(name.endswith(".xml") for name in names_list),
            "relationship_parts": sum(name.endswith(".rels") for name in names_list),
            "slide_parts_in_order": len(order),
            "media_parts": len(media_parts),
            "masters": sum(name.startswith("ppt/slideMasters/") and name.endswith(".xml") for name in names_list),
            "layouts": sum(name.startswith("ppt/slideLayouts/") and name.endswith(".xml") for name in names_list),
            "themes": sum(name.startswith("ppt/theme/") and name.endswith(".xml") for name in names_list),
            "charts": sum(name.startswith("ppt/charts/") and name.endswith(".xml") for name in names_list),
            "notes": sum(name.startswith("ppt/notesSlides/notesSlide") and name.endswith(".xml") for name in names_list),
            "native_shapes": sum(slide["object_counts"]["shape"] for slide in slides),
            "pictures": sum(slide["object_counts"]["picture"] for slide in slides),
            "graphic_frames": sum(slide["object_counts"]["graphicFrame"] for slide in slides),
            "connectors": sum(slide["object_counts"]["connector"] for slide in slides),
            "groups": sum(slide["object_counts"]["group"] for slide in slides),
            "text_nodes": sum(slide["text_node_count"] for slide in slides),
        }
        inventory = {
            "schema_version": 1,
            "source_file": source.relative_to(PROJECT_ROOT).as_posix() if source.is_relative_to(PROJECT_ROOT) else source.name,
            "source_sha256": _sha256_bytes(source.read_bytes()),
            "slide_size": dimensions,
            "slide_order": order,
            "counts": counts,
            "relationship_integrity": relations,
            "media": media_records,
            "slides": slides,
            "package_parts": package_parts,
            "notes": "Detailed original extraction metadata remains in data/metadata; this report is regenerated by python main.py extract.",
        }

    if not relations["passed"]:
        raise ValueError(f"PPTX has unresolved internal relationships: {relations['missing_internal_targets']}")
    output = PROJECT_ROOT / "output" / "extraction_run.json"
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(json.dumps(inventory, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return {"output": output.relative_to(PROJECT_ROOT).as_posix(), "counts": counts, "relationship_integrity": relations}
