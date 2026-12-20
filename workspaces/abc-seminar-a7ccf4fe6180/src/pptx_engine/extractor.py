"""Dynamic OOXML inspection and media extraction for arbitrary PPTX packages."""
from __future__ import annotations

import hashlib
import json
import posixpath
from pathlib import Path, PurePosixPath
from typing import Any
from zipfile import BadZipFile, ZipFile

from lxml import etree

from .context import ProjectContext

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
NS = {"p": P_NS, "a": A_NS, "r": R_NS, "rel": PKG_REL_NS, "ct": CT_NS}
OBJECT_TAGS = {
    f"{{{P_NS}}}sp": "shape",
    f"{{{P_NS}}}pic": "picture",
    f"{{{P_NS}}}graphicFrame": "graphicFrame",
    f"{{{P_NS}}}cxnSp": "connector",
    f"{{{P_NS}}}grpSp": "group",
}
OFFICE_DOCUMENT_REL = "/officeDocument"
SLIDE_REL = "/slide"


def _sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _read_xml(archive: ZipFile, name: str) -> etree._Element:
    parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=False, recover=False)
    return etree.fromstring(archive.read(name), parser=parser)


def _xml_text(node: etree._Element | None) -> str | None:
    return etree.tostring(node, encoding="unicode", with_tail=False) if node is not None else None


def _relationships_part(source_part: str) -> str:
    if not source_part:
        return "_rels/.rels"
    directory, filename = posixpath.split(source_part)
    return posixpath.join(directory, "_rels", filename + ".rels")


def _source_for_relationship_part(rel_part: str) -> str:
    if rel_part == "_rels/.rels":
        return ""
    directory, marker, filename = rel_part.rpartition("/_rels/")
    if not marker or not filename.endswith(".rels"):
        raise ValueError(f"Invalid relationships part name: {rel_part}")
    return posixpath.join(directory, filename[:-5])


def _resolve_target(source_part: str, target: str) -> str:
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    return posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))


def _office_document_part(archive: ZipFile, names: set[str]) -> str:
    root_rels = _read_xml(archive, "_rels/.rels")
    for rel in root_rels.findall("rel:Relationship", NS):
        if rel.get("TargetMode") == "External":
            continue
        if (rel.get("Type") or "").endswith(OFFICE_DOCUMENT_REL):
            target = _resolve_target("", rel.get("Target", ""))
            if target in names:
                return target
    raise ValueError("Package root has no valid officeDocument relationship")


def _parse_relationships(archive: ZipFile, names: set[str]) -> dict[str, Any]:
    records: list[dict[str, Any]] = []
    missing: list[dict[str, str]] = []
    external_count = 0
    rel_parts = sorted(name for name in names if name.endswith(".rels"))
    for rel_part in rel_parts:
        source_part = _source_for_relationship_part(rel_part)
        root = _read_xml(archive, rel_part)
        for rel in root.findall("rel:Relationship", NS):
            target = rel.get("Target", "")
            is_external = rel.get("TargetMode") == "External"
            resolved = None if is_external else _resolve_target(source_part, target)
            if is_external:
                external_count += 1
            elif resolved not in names:
                missing.append({"relationship_part": rel_part, "target": target, "resolved_target": str(resolved)})
            records.append({
                "relationship_part": rel_part,
                "source_part": source_part,
                "id": rel.get("Id"),
                "type": rel.get("Type"),
                "target": target,
                "target_mode": rel.get("TargetMode", "Internal"),
                "resolved_target_part": resolved,
                "target_exists": is_external or resolved in names,
            })
    return {
        "relationship_part_count": len(rel_parts),
        "relationship_count": len(records),
        "external_relationship_count": external_count,
        "missing_internal_targets": missing,
        "passed": not missing,
        "relationships": records,
    }


def _slide_order(archive: ZipFile, names: set[str], presentation_part: str) -> tuple[list[str], etree._Element]:
    rels_part = _relationships_part(presentation_part)
    if rels_part not in names:
        raise ValueError(f"Presentation relationship part is missing: {rels_part}")
    presentation = _read_xml(archive, presentation_part)
    rel_root = _read_xml(archive, rels_part)
    source_rels = {
        rel.get("Id"): _resolve_target(presentation_part, rel.get("Target", ""))
        for rel in rel_root.findall("rel:Relationship", NS)
        if rel.get("TargetMode") != "External"
    }
    slide_list = presentation.find("p:sldIdLst", NS)
    if slide_list is None:
        return [], presentation
    ordered: list[str] = []
    for slide_id in slide_list.findall("p:sldId", NS):
        rel_id = slide_id.get(f"{{{R_NS}}}id")
        part = source_rels.get(rel_id)
        if not part or part not in names:
            raise ValueError(f"Missing slide part for presentation relationship {rel_id}")
        ordered.append(part)
    return ordered, presentation


def _object_record(node: etree._Element) -> dict[str, Any]:
    kind = OBJECT_TAGS[node.tag]
    c_nv_pr = node.find(".//p:cNvPr", NS)
    xfrm = node.find("p:spPr/a:xfrm", NS)
    if xfrm is None:
        xfrm = node.find("p:grpSpPr/a:xfrm", NS)
    if xfrm is None:
        xfrm = node.find("p:xfrm", NS)
    off = xfrm.find("a:off", NS) if xfrm is not None else None
    ext = xfrm.find("a:ext", NS) if xfrm is not None else None
    geom = node.find("p:spPr/a:prstGeom", NS)
    if geom is None:
        geom = node.find("p:spPr/a:custGeom", NS)

    text_body = node.find("p:txBody", NS)
    paragraphs: list[dict[str, Any]] = []
    if text_body is not None:
        for paragraph in text_body.findall("a:p", NS):
            runs: list[dict[str, Any]] = []
            for child in paragraph:
                if child.tag not in (f"{{{A_NS}}}r", f"{{{A_NS}}}fld"):
                    continue
                tx = child.find("a:t", NS)
                rpr = child.find("a:rPr", NS)
                runs.append({
                    "kind": etree.QName(child).localname,
                    "text": tx.text if tx is not None else "",
                    "properties_xml": _xml_text(rpr),
                })
            paragraphs.append({
                "text": "".join(t.text or "" for t in paragraph.findall(".//a:t", NS)),
                "paragraph_properties_xml": _xml_text(paragraph.find("a:pPr", NS)),
                "end_paragraph_properties_xml": _xml_text(paragraph.find("a:endParaRPr", NS)),
                "runs": runs,
            })

    pic_fill = node.find("p:blipFill", NS)
    blip = pic_fill.find("a:blip", NS) if pic_fill is not None else None
    crop = pic_fill.find("a:srcRect", NS) if pic_fill is not None else None
    shape_properties = node.find("p:spPr", NS)
    if shape_properties is None:
        shape_properties = node.find("p:grpSpPr", NS)
    graphic_uri = node.find(".//a:graphicData", NS)
    table_node = node.find(".//a:tbl", NS) if kind == "graphicFrame" else None
    table_data: dict[str, Any] | None = None
    if table_node is not None:
        rows_data: list[list[str]] = []
        for tr in table_node.findall("a:tr", NS):
            row_cells = [
                "".join(t.text or "" for t in tc.findall(".//a:t", NS))
                for tc in tr.findall("a:tc", NS)
            ]
            rows_data.append(row_cells)
        table_data = {
            "row_count": len(rows_data),
            "column_count": max((len(r) for r in rows_data), default=0),
            "rows": rows_data,
        }
    return {
        "kind": kind,
        "object_id": c_nv_pr.get("id") if c_nv_pr is not None else None,
        "name": c_nv_pr.get("name") if c_nv_pr is not None else None,
        "geometry": {
            "x_emu": int(off.get("x", "0")) if off is not None else None,
            "y_emu": int(off.get("y", "0")) if off is not None else None,
            "width_emu": int(ext.get("cx", "0")) if ext is not None else None,
            "height_emu": int(ext.get("cy", "0")) if ext is not None else None,
            "rotation": xfrm.get("rot") if xfrm is not None else None,
            "flip_h": xfrm.get("flipH") if xfrm is not None else None,
            "flip_v": xfrm.get("flipV") if xfrm is not None else None,
        },
        "preset_geometry": geom.get("prst") if geom is not None else None,
        "shape_properties_xml": _xml_text(shape_properties),
        "text_body_xml": _xml_text(text_body),
        "paragraphs": paragraphs,
        "picture": {
            "embed_relationship": blip.get(f"{{{R_NS}}}embed") if blip is not None else None,
            "linked_relationship": blip.get(f"{{{R_NS}}}link") if blip is not None else None,
            "crop": dict(crop.attrib) if crop is not None else {},
        } if kind == "picture" else None,
        "table": table_data,
        "graphic_data_uri": graphic_uri.get("uri") if graphic_uri is not None else None,
    }


def _slide_record(archive: ZipFile, part: str, number: int, names: set[str], relationships: list[dict[str, Any]]) -> dict[str, Any]:
    root = _read_xml(archive, part)
    objects = [_object_record(node) for node in root.iter() if node.tag in OBJECT_TAGS]
    counts = {kind: sum(item["kind"] == kind for item in objects) for kind in OBJECT_TAGS.values()}
    own_rels = [r for r in relationships if r["source_part"] == part]
    layout = next((r["resolved_target_part"] for r in own_rels if (r["type"] or "").endswith("/slideLayout")), None)
    text_nodes = root.findall(".//a:t", NS)
    return {
        "slide_number": number,
        "package_part": part,
        "layout_part": layout,
        "object_counts": counts,
        "object_count_total": len(objects),
        "text_node_count": len(text_nodes),
        "text_content": [node.text or "" for node in text_nodes],
        "objects": objects,
        "fonts": {
            "typefaces": sorted(set(root.xpath(".//a:latin/@typeface | .//a:ea/@typeface | .//a:cs/@typeface", namespaces=NS))),
            "sizes_hundredth_pt": sorted(set(root.xpath(".//a:rPr/@sz | .//a:defRPr/@sz | .//a:endParaRPr/@sz", namespaces=NS))),
        },
        "colors": {
            "srgb": sorted(set(root.xpath(".//a:srgbClr/@val", namespaces=NS))),
            "scheme": sorted(set(root.xpath(".//a:schemeClr/@val", namespaces=NS))),
        },
        "table_count": len(root.findall(".//a:tbl", NS)),
        "has_animation_markup": bool(root.findall(".//p:timing", NS)),
        "has_transition_markup": bool(root.findall(".//p:transition", NS)),
        "background_xml": _xml_text(root.find(".//p:bg", NS)),
        "relationships": own_rels,
        "slide_xml_sha256": _sha256(archive.read(part)),
    }


def _content_types(archive: ZipFile, names: set[str]) -> dict[str, Any]:
    if "[Content_Types].xml" not in names:
        return {"defaults": [], "overrides": []}
    root = _read_xml(archive, "[Content_Types].xml")
    return {
        "defaults": [{"extension": n.get("Extension"), "content_type": n.get("ContentType")} for n in root.findall("ct:Default", NS)],
        "overrides": [{"part_name": n.get("PartName"), "content_type": n.get("ContentType")} for n in root.findall("ct:Override", NS)],
    }


def _detect_features(names: set[str], slides: list[dict[str, Any]], relationships: dict[str, Any], archive: ZipFile) -> dict[str, Any]:
    all_xml_roots: list[etree._Element] = []
    for name in names:
        if name.endswith(".xml") and not name.startswith("customXml/"):
            try:
                all_xml_roots.append(_read_xml(archive, name))
            except (etree.XMLSyntaxError, KeyError):
                continue
    def has_local(local: str) -> bool:
        return any(root.xpath(f"//*[local-name()='{local}']") for root in all_xml_roots)

    counts = {
        "slides": len(slides),
        "masters": sum(name.startswith("ppt/slideMasters/") and name.endswith(".xml") for name in names),
        "layouts": sum(name.startswith("ppt/slideLayouts/") and name.endswith(".xml") for name in names),
        "themes": sum(name.startswith("ppt/theme/") and name.endswith(".xml") for name in names),
        "media_parts": sum(name.startswith("ppt/media/") and not name.endswith("/") for name in names),
        "chart_parts": sum(name.startswith("ppt/charts/") and name.endswith(".xml") for name in names),
        "tables": sum(slide["table_count"] for slide in slides),
        "graphic_frames": sum(slide["object_counts"]["graphicFrame"] for slide in slides),
        "smartart_parts": sum(name.startswith("ppt/diagrams/") for name in names),
        "ole_parts": sum((record.get("type") or "").endswith("/oleObject") for record in relationships["relationships"]),
        "embedding_parts": sum(name.startswith("ppt/embeddings/") for name in names),
        "embedded_workbook_parts": sum(name.startswith("ppt/embeddings/") and name.lower().endswith((".xlsx", ".xlsm", ".xlsb")) for name in names),
        "notes_slides": sum(name.startswith("ppt/notesSlides/notesSlide") and name.endswith(".xml") for name in names),
        "external_relationships": relationships["external_relationship_count"],
        "animation_slides": sum(slide["has_animation_markup"] for slide in slides),
        "transition_slides": sum(slide["has_transition_markup"] for slide in slides),
        "embedded_fonts": sum(name.startswith("ppt/fonts/") for name in names),
        "custom_xml_parts": sum(name.startswith("customXml/") for name in names),
        "activex_parts": sum(name.startswith("ppt/activeX/") for name in names),
        "vba_parts": sum("vbaproject" in name.lower() for name in names),
        "three_d_markup_present": has_local("sp3d") or has_local("scene3d"),
        "ink_markup_present": has_local("ink"),
    }
    features: list[dict[str, Any]] = []
    for name, count in counts.items():
        if isinstance(count, bool):
            present = count
            quantity: int | bool = count
        else:
            present = count > 0
            quantity = count
        features.append({
            "feature": name,
            "detected": present,
            "count_or_flag": quantity,
            "strategy": "Original OOXML package is preserved byte-for-byte; native editability is retained where the source feature is natively editable.",
        })
    return {"counts": counts, "features": features, "all_detected_features_preserved_by_package_copy": True}


def extract_presentation(context: ProjectContext) -> dict[str, Any]:
    """Inspect a PPTX independently and extract its media and structured metadata."""
    source = context.stage_input()
    try:
        archive = ZipFile(source, "r")
    except BadZipFile as exc:
        raise ValueError(f"Input is not a valid PPTX package: {source.name}") from exc

    assets_root = context.assets_dir
    assets_root.mkdir(parents=True, exist_ok=True)
    metadata_root = context.metadata_dir
    (metadata_root / "slides").mkdir(parents=True, exist_ok=True)

    with archive:
        bad_member = archive.testzip()
        if bad_member:
            raise ValueError(f"Corrupt PPTX package member: {bad_member}")
        names_list = [name for name in archive.namelist() if not name.endswith("/")]
        names = set(names_list)
        presentation_part = _office_document_part(archive, names)
        slide_parts, presentation = _slide_order(archive, names, presentation_part)
        if not slide_parts:
            raise ValueError("No slide IDs were found in the presentation relationships")
        rel_inventory = _parse_relationships(archive, names)
        slides = [_slide_record(archive, part, i, names, rel_inventory["relationships"]) for i, part in enumerate(slide_parts, 1)]
        slide_size = presentation.find("p:sldSz", NS)
        if slide_size is None:
            canvas = None
        else:
            width_emu, height_emu = int(slide_size.get("cx", "0")), int(slide_size.get("cy", "0"))
            canvas = {
                "width_emu": width_emu,
                "height_emu": height_emu,
                "width_inches": width_emu / 914400,
                "height_inches": height_emu / 914400,
                "aspect_ratio": round(width_emu / height_emu, 8) if height_emu else None,
                "type": slide_size.get("type"),
            }
        media_records: list[dict[str, Any]] = []
        for part in sorted(name for name in names if name.startswith("ppt/media/")):
            relative = PurePosixPath(part).relative_to("ppt/media")
            if relative.is_absolute() or ".." in relative.parts:
                raise ValueError(f"Unsafe media part path: {part}")
            payload = archive.read(part)
            destination = assets_root.joinpath(*relative.parts)
            destination.parent.mkdir(parents=True, exist_ok=True)
            destination.write_bytes(payload)
            media_records.append({
                "package_part": part,
                "output_path": destination.relative_to(context.workspace).as_posix(),
                "size_bytes": len(payload),
                "sha256": _sha256(payload),
                "byte_identical_to_package_part": destination.read_bytes() == payload,
            })
        package_parts: list[dict[str, Any]] = []
        for name in sorted(names):
            payload = archive.read(name)
            package_parts.append({"part_name": name, "size_bytes": len(payload), "sha256": _sha256(payload)})
        content_types = _content_types(archive, names)
        feature_inventory = _detect_features(names, slides, rel_inventory, archive)

    presentation_metadata = {
        "source_filename": context.input_path.name,
        "source_sha256": context.source_sha256,
        "office_document_part": presentation_part,
        "slide_count": len(slide_parts),
        "slide_order": slide_parts,
        "slide_size": canvas,
        "slides": [
            {"slide_number": slide["slide_number"], "part": slide["package_part"], "layout_part": slide["layout_part"], "object_counts": slide["object_counts"], "text_node_count": slide["text_node_count"], "table_count": slide["table_count"]}
            for slide in slides
        ],
        "native_object_totals": {
            kind: sum(slide["object_counts"][kind] for slide in slides) for kind in OBJECT_TAGS.values()
        },
        "text_node_count": sum(slide["text_node_count"] for slide in slides),
        "unique_font_families": sorted({font for slide in slides for font in slide["fonts"]["typefaces"]}),
        "font_sizes_hundredth_pt": sorted({size for slide in slides for size in slide["fonts"]["sizes_hundredth_pt"]}, key=lambda value: int(value)),
        "unique_srgb_colors": sorted({color for slide in slides for color in slide["colors"]["srgb"]}),
        "unique_scheme_colors": sorted({color for slide in slides for color in slide["colors"]["scheme"]}),
        "content_types": content_types,
        "package_part_count": len(package_parts),
        "features": feature_inventory,
    }
    package_metadata = {
        "source_sha256": context.source_sha256,
        "package_part_count": len(package_parts),
        "package_parts": package_parts,
        "content_types": content_types,
    }
    (metadata_root / "presentation.json").write_text(json.dumps(presentation_metadata, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    (metadata_root / "package.json").write_text(json.dumps(package_metadata, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    (metadata_root / "relationships.json").write_text(json.dumps(rel_inventory, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    (metadata_root / "media_manifest.json").write_text(json.dumps({"media_count": len(media_records), "media": media_records}, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    (metadata_root / "features.json").write_text(json.dumps(feature_inventory, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    for slide in slides:
        target = metadata_root / "slides" / f"slide_{slide['slide_number']:03d}.json"
        target.write_text(json.dumps(slide, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")

    report_lines = [
        "# PPTX Extraction and Feasibility Report",
        "",
        f"- Source: `{context.input_path.name}`",
        f"- SHA-256: `{context.source_sha256}`",
        f"- Slides: {len(slides)}",
        f"- Canvas: {canvas.get('width_inches') if canvas else 'unknown'} × {canvas.get('height_inches') if canvas else 'unknown'} inches",
        f"- Package parts: {len(package_parts)}; media parts: {len(media_records)}; relationships: {rel_inventory['relationship_count']}",
        f"- Missing internal relationship targets: {len(rel_inventory['missing_internal_targets'])}",
        "",
        "## Detected features and preservation assessment",
        "",
        "The original package is retained byte-for-byte and is authoritative for regeneration, including parts whose semantics this extractor does not reconstruct.",
        "Feature counts are based on OOXML parts/markup and may not capture every vendor extension or interpret inherited/theme-derived rendering.",
        "",
        "| Feature | Detected/count | Strategy |",
        "|---|---:|---|",
    ]
    for feature in feature_inventory["features"]:
        report_lines.append(f"| {feature['feature']} | {feature['count_or_flag']} | Original OOXML package preserved |")
    report_lines.extend([
        "",
        "## Slide-by-slide complexity inventory",
        "",
        "| Slide | OOXML part | Objects by type | Text nodes | Tables | Layout |",
        "|---:|---|---|---:|---:|---|",
    ])
    for slide in slides:
        object_summary = ", ".join(f"{kind}: {count}" for kind, count in slide["object_counts"].items() if count)
        report_lines.append(f"| {slide['slide_number']} | `{slide['package_part']}` | {object_summary or 'none'} | {slide['text_node_count']} | {slide['table_count']} | `{slide.get('layout_part') or 'not linked'}` |")
    report_lines.extend([
        "",
        "## Feasibility and limitations",
        "",
        "- The generated slide modules and JSON records expose the observed text, run properties, object geometry, style XML, images/crops, tables, and relationships where present.",
        "- Exact-package regeneration retains native object editability as represented by the source; it does not claim to synthesize new native objects from the metadata.",
        "- Unsupported or semantically unparsed elements are preserved in the original package rather than silently dropped or rasterized.",
        "- Rendering fidelity is assessed separately by the validation phase using the selected LibreOffice/Poppler environment.",
        "",
    ])
    (metadata_root / "extraction_report.md").write_text("\n".join(report_lines), encoding="utf-8", newline="\n")

    extraction_summary = {
        "slide_count": len(slides),
        "slide_size": canvas,
        "package_part_count": len(package_parts),
        "media_count": len(media_records),
        "relationship_count": rel_inventory["relationship_count"],
        "missing_internal_relationships": len(rel_inventory["missing_internal_targets"]),
        "feature_counts": feature_inventory["counts"],
    }
    if rel_inventory["missing_internal_targets"]:
        raise ValueError(f"PPTX contains unresolved internal relationships: {rel_inventory['missing_internal_targets']}")
    context.write_manifest(extraction_summary)
    return {
        "workspace": str(context.workspace),
        "source_sha256": context.source_sha256,
        **extraction_summary,
        "metadata": "data/metadata",
        "report": "data/metadata/extraction_report.md",
        "assets": "data/assets/media",
        "preservation": "The original OOXML package is retained at input/original.pptx and is the authoritative fallback for features not semantically reconstructed.",
    }
