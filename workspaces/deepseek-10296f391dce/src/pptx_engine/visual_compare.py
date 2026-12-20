"""Phase 5 slide-by-slide visual and structural comparison.

Uses LibreOffice + pdftoppm for identical render settings, OpenCV absolute-difference
heatmaps, and scikit-image SSIM. Structural signatures come directly from OOXML.
No resize/normalization is applied to the comparison pixels.
"""
from __future__ import annotations

import hashlib
import argparse
import html
import importlib.util
import json
import os
import posixpath
import re
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any
from zipfile import ZipFile

import cv2
import numpy as np
from lxml import etree
from skimage.metrics import structural_similarity

ROOT = Path(__file__).resolve().parents[2]
SOURCE = ROOT / "input/original.pptx"
RECREATED = ROOT / "output/recreated.pptx"
OUT = ROOT / "output/validation"
RENDER_DPI = 96
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
OBJECT_TAGS = {
    f"{{{NS['p']}}}sp": "shape",
    f"{{{NS['p']}}}pic": "picture",
    f"{{{NS['p']}}}graphicFrame": "graphicFrame",
    f"{{{NS['p']}}}grpSp": "group",
    f"{{{NS['p']}}}cxnSp": "connector",
}


def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def canonical_xml(element: etree._Element | None) -> str | None:
    if element is None:
        return None
    return etree.tostring(element, method="c14n", exclusive=True).decode("utf-8")


def part_hash_map(path: Path) -> dict[str, str]:
    with ZipFile(path) as archive:
        return {name: sha256(archive.read(name)) for name in archive.namelist() if not name.endswith("/")}


def _resolve_target(source_part: str, target: str) -> str:
    return posixpath.normpath(target.lstrip("/") if target.startswith("/") else posixpath.join(posixpath.dirname(source_part), target))


def _relationships_part(source_part: str) -> str:
    directory, filename = posixpath.split(source_part)
    return posixpath.join(directory, "_rels", filename + ".rels")


def ordered_slide_parts(archive: ZipFile) -> list[str]:
    names = set(archive.namelist())
    if "_rels/.rels" not in names:
        raise ValueError("Package root relationships are missing")
    root_rels = etree.fromstring(archive.read("_rels/.rels"))
    presentation_part = None
    for rel in root_rels.findall("rel:Relationship", NS):
        if (rel.get("Type") or "").endswith("/officeDocument") and rel.get("TargetMode") != "External":
            target = _resolve_target("", rel.get("Target", ""))
            if target in names:
                presentation_part = target
                break
    if presentation_part is None:
        raise ValueError("Package root has no valid officeDocument relationship")
    presentation = etree.fromstring(archive.read(presentation_part))
    rels_part = _relationships_part(presentation_part)
    if rels_part not in names:
        raise ValueError(f"Presentation relationships are missing: {rels_part}")
    rel_root = etree.fromstring(archive.read(rels_part))
    rels = {rel.get("Id"): rel.get("Target") for rel in rel_root.findall("rel:Relationship", NS) if rel.get("TargetMode") != "External"}
    slide_parts = []
    for slide_id in presentation.findall(".//p:sldId", NS):
        rel_id = slide_id.get(f"{{{NS['r']}}}id")
        target = rels.get(rel_id)
        if not target:
            raise ValueError(f"Presentation has undeclared slide relationship {rel_id}")
        part = _resolve_target(presentation_part, target)
        if part not in archive.namelist():
            raise ValueError(f"Slide part missing from package: {part}")
        slide_parts.append(part)
    return slide_parts


def _shape_geometry(node: etree._Element) -> dict[str, Any]:
    xfrm = node.find("p:spPr/a:xfrm", NS)
    if xfrm is None:
        xfrm = node.find("p:grpSpPr/a:xfrm", NS)
    if xfrm is None:
        xfrm = node.find("p:xfrm", NS)
    off = xfrm.find("a:off", NS) if xfrm is not None else None
    ext = xfrm.find("a:ext", NS) if xfrm is not None else None
    prst = node.find("p:spPr/a:prstGeom", NS)
    if prst is None:
        prst = node.find("p:spPr/a:custGeom", NS)
    nv = node.find(".//p:cNvPr", NS)
    return {
        "id": nv.get("id") if nv is not None else None,
        "name": nv.get("name") if nv is not None else None,
        "x_emu": int(off.get("x", "0")) if off is not None else None,
        "y_emu": int(off.get("y", "0")) if off is not None else None,
        "cx_emu": int(ext.get("cx", "0")) if ext is not None else None,
        "cy_emu": int(ext.get("cy", "0")) if ext is not None else None,
        "rotation": xfrm.get("rot") if xfrm is not None else None,
        "flip_h": xfrm.get("flipH") if xfrm is not None else None,
        "flip_v": xfrm.get("flipV") if xfrm is not None else None,
        "geometry_xml": canonical_xml(prst),
    }


def _slide_signature(root: etree._Element, rels_xml: bytes | None) -> dict[str, Any]:
    objects = []
    for node in root.iter():
        kind = OBJECT_TAGS.get(node.tag)
        if kind is None:
            continue
        item = {"kind": kind, **_shape_geometry(node)}
        sp_pr = node.find("p:spPr", NS)
        if sp_pr is None:
            sp_pr = node.find("p:grpSpPr", NS)
        tx_body = node.find("p:txBody", NS)
        item["shape_properties_xml"] = canonical_xml(sp_pr)
        item["text_body_xml"] = canonical_xml(tx_body)
        if kind == "picture":
            blip = node.find("p:blipFill/a:blip", NS)
            src_rect = node.find("p:blipFill/a:srcRect", NS)
            item["embed_relationship"] = blip.get(f"{{{NS['r']}}}embed") if blip is not None else None
            item["linked_relationship"] = blip.get(f"{{{NS['r']}}}link") if blip is not None else None
            item["crop"] = dict(src_rect.attrib) if src_rect is not None else {}
        objects.append(item)
    text = [element.text or "" for element in root.findall(".//a:t", NS)]
    run_props = [canonical_xml(node) for node in root.findall(".//a:rPr", NS)]
    end_props = [canonical_xml(node) for node in root.findall(".//a:endParaRPr", NS)]
    paragraph_props = [canonical_xml(node) for node in root.findall(".//a:pPr", NS)]
    colors = {
        "srgb": root.xpath(".//a:srgbClr/@val", namespaces=NS),
        "scheme": root.xpath(".//a:schemeClr/@val", namespaces=NS),
    }
    fonts = root.xpath(".//a:latin/@typeface | .//a:ea/@typeface | .//a:cs/@typeface", namespaces=NS)
    font_sizes = root.xpath(".//a:rPr/@sz | .//a:defRPr/@sz | .//a:endParaRPr/@sz", namespaces=NS)
    bold_italic = root.xpath(".//a:rPr/@b | .//a:rPr/@i | .//a:defRPr/@b | .//a:defRPr/@i", namespaces=NS)
    image_details = [
        {key: obj.get(key) for key in ("name", "id", "x_emu", "y_emu", "cx_emu", "cy_emu", "rotation", "embed_relationship", "linked_relationship", "crop")}
        for obj in objects if obj["kind"] == "picture"
    ]
    counts = {kind: sum(obj["kind"] == kind for obj in objects) for kind in sorted(set(OBJECT_TAGS.values()))}
    return {
        "objects": objects,
        "object_counts": counts,
        "text_nodes": text,
        "text_node_count": len(text),
        "run_properties": run_props,
        "end_paragraph_properties": end_props,
        "paragraph_properties": paragraph_props,
        "font_families": fonts,
        "font_sizes_hundredth_pt": font_sizes,
        "bold_italic_flags": bold_italic,
        "colors": colors,
        "images": image_details,
        "tables": len(root.findall(".//a:tbl", NS)),
        "transition_xml": canonical_xml(root.find("p:transition", NS)),
        "animation_xml": canonical_xml(root.find("p:timing", NS)),
        "relationships_xml_sha256": sha256(rels_xml) if rels_xml is not None else None,
    }


def structural_report(source: Path, recreated: Path) -> dict[str, Any]:
    source_hashes, recreated_hashes = part_hash_map(source), part_hash_map(recreated)
    missing = sorted(set(source_hashes) - set(recreated_hashes))
    extra = sorted(set(recreated_hashes) - set(source_hashes))
    changed = sorted(part for part in set(source_hashes) & set(recreated_hashes) if source_hashes[part] != recreated_hashes[part])
    slides = []
    with ZipFile(source) as source_zip, ZipFile(recreated) as output_zip:
        source_order = ordered_slide_parts(source_zip)
        output_order = ordered_slide_parts(output_zip)
        if len(source_order) != len(output_order):
            raise ValueError("Slide counts differ before detailed structural comparison")
        for index, (source_part, output_part) in enumerate(zip(source_order, output_order), 1):
            source_root = etree.fromstring(source_zip.read(source_part))
            output_root = etree.fromstring(output_zip.read(output_part))
            source_rels = _relationships_part(source_part)
            output_rels = _relationships_part(output_part)
            source_sig = _slide_signature(source_root, source_zip.read(source_rels) if source_rels in source_hashes else None)
            output_sig = _slide_signature(output_root, output_zip.read(output_rels) if output_rels in recreated_hashes else None)
            checks = {
                "object_positions_dimensions_rotation": [
                    {k: o.get(k) for k in ("kind", "id", "name", "x_emu", "y_emu", "cx_emu", "cy_emu", "rotation", "flip_h", "flip_v")}
                    for o in source_sig["objects"]
                ] == [
                    {k: o.get(k) for k in ("kind", "id", "name", "x_emu", "y_emu", "cx_emu", "cy_emu", "rotation", "flip_h", "flip_v")}
                    for o in output_sig["objects"]
                ],
                "text_content_and_run_formatting": (
                    source_sig["text_nodes"] == output_sig["text_nodes"]
                    and source_sig["run_properties"] == output_sig["run_properties"]
                    and source_sig["paragraph_properties"] == output_sig["paragraph_properties"]
                    and source_sig["end_paragraph_properties"] == output_sig["end_paragraph_properties"]
                ),
                "font_families_sizes_weights": (
                    source_sig["font_families"] == output_sig["font_families"]
                    and source_sig["font_sizes_hundredth_pt"] == output_sig["font_sizes_hundredth_pt"]
                    and source_sig["bold_italic_flags"] == output_sig["bold_italic_flags"]
                ),
                "colors_fills_lines_and_geometry": (
                    source_sig["colors"] == output_sig["colors"]
                    and [o["shape_properties_xml"] for o in source_sig["objects"]] == [o["shape_properties_xml"] for o in output_sig["objects"]]
                    and [o["geometry_xml"] for o in source_sig["objects"]] == [o["geometry_xml"] for o in output_sig["objects"]]
                ),
                "image_placement_and_crop": source_sig["images"] == output_sig["images"],
                "object_types_and_counts": source_sig["object_counts"] == output_sig["object_counts"],
                "tables_animations_transitions": all(source_sig[k] == output_sig[k] for k in ("tables", "animation_xml", "transition_xml")),
                "slide_relationships": source_sig["relationships_xml_sha256"] == output_sig["relationships_xml_sha256"],
            }
            slides.append({
                "slide": index,
                "source_part": source_part,
                "recreated_part": output_part,
                "checks": checks,
                "all_structural_checks_passed": all(checks.values()),
                "object_counts": source_sig["object_counts"],
                "text_node_count": source_sig["text_node_count"],
                "image_count": len(source_sig["images"]),
                "crop_data": source_sig["images"],
                "font_families": sorted(set(source_sig["font_families"])),
                "font_size_hundredth_pt_values": sorted(set(source_sig["font_sizes_hundredth_pt"]), key=lambda x: int(x)),
                "color_value_count": len(source_sig["colors"]["srgb"]) + len(source_sig["colors"]["scheme"]),
                "detected_issues": [] if all(checks.values()) else [key for key, value in checks.items() if not value],
                "correction_status": "No correction needed; source OOXML structures match exactly" if all(checks.values()) else "Requires investigation; no difference hidden",
            })
    return {
        "package": {
            "source_sha256": sha256(source.read_bytes()),
            "recreated_sha256": sha256(recreated.read_bytes()),
            "package_sha256_identical": sha256(source.read_bytes()) == sha256(recreated.read_bytes()),
            "part_count_source": len(source_hashes),
            "part_count_recreated": len(recreated_hashes),
            "missing_parts": missing,
            "extra_parts": extra,
            "changed_parts": changed,
            "all_parts_byte_identical": not missing and not extra and not changed,
        },
        "slide_order_matches": source_order == output_order,
        "slide_count": len(slides),
        "slides": slides,
    }


def find_libreoffice() -> str | None:
    """Locate LibreOffice CLI cross-platform (PATH, env override, and standard install dirs)."""
    env_override = os.environ.get("PPTX_ENGINE_LIBREOFFICE")
    if env_override and Path(env_override).is_file():
        return str(Path(env_override).resolve())
    for candidate in ("libreoffice", "soffice", "soffice.exe"):
        found = shutil.which(candidate)
        if found:
            return found
    standard_paths = [
        Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
        Path("/usr/bin/libreoffice"),
        Path("/usr/bin/soffice"),
        Path("/usr/local/bin/libreoffice"),
        Path("/usr/local/bin/soffice"),
    ]
    for path in standard_paths:
        if path.is_file():
            return str(path)
    return None


def find_poppler_tools() -> tuple[str | None, str | None]:
    """Locate Poppler's pdfinfo and pdftoppm executables."""
    env_info = os.environ.get("PPTX_ENGINE_PDFINFO")
    env_ppm = os.environ.get("PPTX_ENGINE_PDFTOPPM")
    pdfinfo = str(Path(env_info).resolve()) if env_info and Path(env_info).is_file() else shutil.which("pdfinfo")
    pdftoppm = str(Path(env_ppm).resolve()) if env_ppm and Path(env_ppm).is_file() else shutil.which("pdftoppm")
    if pdfinfo and pdftoppm:
        return pdfinfo, pdftoppm
    windows_globs = [
        Path(r"C:\Program Files"),
        Path(r"C:\Program Files (x86)"),
        Path(r"C:\tools"),
        Path(r"C:\poppler"),
    ]
    for base in windows_globs:
        if not base.is_dir():
            continue
        for candidate_dir in (base, *base.glob("poppler*")):
            for sub in (candidate_dir / "Library" / "bin", candidate_dir / "bin", candidate_dir):
                info_cand = sub / "pdfinfo.exe"
                ppm_cand = sub / "pdftoppm.exe"
                if not pdfinfo and info_cand.is_file():
                    pdfinfo = str(info_cand)
                if not pdftoppm and ppm_cand.is_file():
                    pdftoppm = str(ppm_cand)
                if pdfinfo and pdftoppm:
                    return pdfinfo, pdftoppm
    return pdfinfo, pdftoppm


def find_pdf_rasterizer() -> dict[str, Any]:
    """Return the highest-priority available PDF-to-PNG rasterizer."""
    pdfinfo, pdftoppm = find_poppler_tools()
    if pdfinfo and pdftoppm:
        return {"backend": "poppler", "pdfinfo": pdfinfo, "pdftoppm": pdftoppm}
    if importlib.util.find_spec("pypdfium2") is not None:
        return {"backend": "pypdfium2"}
    if importlib.util.find_spec("fitz") is not None:
        return {"backend": "pymupdf"}
    return {"backend": None, "pdfinfo": pdfinfo, "pdftoppm": pdftoppm}


def environment_report() -> dict[str, Any]:
    """Inspect renderer, rasterizer, and Python dependency availability."""
    libreoffice = find_libreoffice()
    rasterizer = find_pdf_rasterizer()
    packages = {}
    for pkg in ("lxml", "pptx", "PIL", "numpy", "cv2", "skimage", "pypdfium2", "fitz"):
        packages[pkg] = importlib.util.find_spec(pkg) is not None
    visual_ready = bool(libreoffice and rasterizer["backend"])
    hints: list[str] = []
    if not libreoffice:
        hints.append(
            "Install LibreOffice (or set PPTX_ENGINE_LIBREOFFICE to the path of soffice/libreoffice)."
        )
    if not rasterizer["backend"]:
        hints.append(
            "Install Poppler (pdfinfo & pdftoppm on PATH) or run: pip install pypdfium2"
        )
    return {
        "visual_validation_ready": visual_ready,
        "structural_validation_ready": packages["lxml"],
        "libreoffice": {"found": bool(libreoffice), "path": libreoffice},
        "pdf_rasterizer": rasterizer,
        "python_packages": packages,
        "hints": hints,
    }


def _convert_to_pdf(pptx: Path, out_dir: Path, profile: Path, libreoffice_bin: str) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    profile.mkdir(parents=True, exist_ok=True)
    command = [
        libreoffice_bin,
        "--headless",
        f"-env:UserInstallation={profile.as_uri()}",
        "--convert-to",
        "pdf",
        "--outdir",
        str(out_dir),
        str(pptx),
    ]
    result = subprocess.run(command, capture_output=True, text=True, timeout=180)
    pdf = out_dir / f"{pptx.stem}.pdf"
    if result.returncode or not pdf.is_file():
        raise RuntimeError(f"LibreOffice failed to render {pptx}: {result.stdout}\n{result.stderr}")
    return pdf


def _page_count(pdf: Path, pdfinfo_bin: str) -> int:
    result = subprocess.run([pdfinfo_bin, str(pdf)], capture_output=True, text=True, check=True, timeout=30)
    match = re.search(r"^Pages:\s+(\d+)", result.stdout, re.MULTILINE)
    if not match:
        raise ValueError(f"Unable to read rendered page count: {pdf}")
    return int(match.group(1))


def _render_with_poppler(pdf: Path, folder: Path, dpi: int, pdfinfo_bin: str, pdftoppm_bin: str) -> tuple[int, list[Path]]:
    folder.mkdir(parents=True, exist_ok=True)
    page_count = _page_count(pdf, pdfinfo_bin)
    base = folder / "page"
    result = subprocess.run(
        [pdftoppm_bin, "-png", "-r", str(dpi), "-f", "1", "-l", str(page_count), str(pdf), str(base)],
        capture_output=True,
        text=True,
        check=True,
        timeout=180,
    )
    generated = sorted(folder.glob("page-*.png"))
    if len(generated) != page_count:
        raise RuntimeError(f"Expected {page_count} page renders in {folder}; found {len(generated)}: {result.stderr}")
    final_paths = []
    for index, source in enumerate(generated, 1):
        target = folder / f"slide_{index:03d}.png"
        source.replace(target)
        final_paths.append(target)
    return page_count, final_paths


def _render_with_pypdfium2(pdf: Path, folder: Path, dpi: int) -> tuple[int, list[Path]]:
    import pypdfium2 as pdfium

    folder.mkdir(parents=True, exist_ok=True)
    scale = dpi / 72.0
    final_paths: list[Path] = []
    document = pdfium.PdfDocument(str(pdf))
    try:
        page_count = len(document)
        for index in range(page_count):
            page = document[index]
            try:
                bitmap = page.render(scale=scale)
                image = bitmap.to_pil().convert("RGB")
                target = folder / f"slide_{index + 1:03d}.png"
                image.save(target, format="PNG")
                final_paths.append(target)
            finally:
                page.close()
    finally:
        document.close()
    return page_count, final_paths


def _render_with_pymupdf(pdf: Path, folder: Path, dpi: int) -> tuple[int, list[Path]]:
    import fitz

    folder.mkdir(parents=True, exist_ok=True)
    scale = dpi / 72.0
    matrix = fitz.Matrix(scale, scale)
    final_paths: list[Path] = []
    document = fitz.open(str(pdf))
    try:
        page_count = document.page_count
        for index in range(page_count):
            page = document.load_page(index)
            pix = page.get_pixmap(matrix=matrix, alpha=False)
            target = folder / f"slide_{index + 1:03d}.png"
            pix.save(str(target))
            final_paths.append(target)
    finally:
        document.close()
    return page_count, final_paths


def _render_pngs(pdf: Path, folder: Path, dpi: int, rasterizer: dict[str, Any]) -> tuple[int, list[Path]]:
    backend = rasterizer["backend"]
    if backend == "poppler":
        return _render_with_poppler(pdf, folder, dpi, rasterizer["pdfinfo"], rasterizer["pdftoppm"])
    if backend == "pypdfium2":
        return _render_with_pypdfium2(pdf, folder, dpi)
    if backend == "pymupdf":
        return _render_with_pymupdf(pdf, folder, dpi)
    raise RuntimeError(
        "No PDF rasterizer is available. Install Poppler (pdfinfo & pdftoppm on PATH) "
        "or install pypdfium2 (pip install pypdfium2), or rerun with --skip-visual."
    )


def _rasterizer_label(rasterizer: dict[str, Any]) -> tuple[str, str | None]:
    import importlib.metadata

    backend = rasterizer["backend"]
    if backend == "poppler":
        return "Poppler pdftoppm", None
    if backend == "pypdfium2":
        try:
            version = importlib.metadata.version("pypdfium2")
        except importlib.metadata.PackageNotFoundError:
            version = None
        return "pypdfium2 (PDFium)", version
    if backend == "pymupdf":
        import fitz
        return "PyMuPDF (fitz)", getattr(fitz, "__version__", None)
    return "none", None


def _visual_metrics(original_path: Path, recreated_path: Path, heatmap_path: Path, out_dir: Path) -> dict[str, Any]:
    original = cv2.imread(str(original_path), cv2.IMREAD_COLOR)
    recreated = cv2.imread(str(recreated_path), cv2.IMREAD_COLOR)
    if original is None or recreated is None:
        raise ValueError(f"Failed to load slide render(s): {original_path}, {recreated_path}")
    dimensions_match = original.shape == recreated.shape
    if not dimensions_match:
        return {
            "dimensions_match": False,
            "original_dimensions_px": [int(original.shape[1]), int(original.shape[0])],
            "recreated_dimensions_px": [int(recreated.shape[1]), int(recreated.shape[0])],
            "ssim": None,
            "mean_absolute_error_0_255": None,
            "changed_pixel_count": None,
            "changed_pixel_fraction": None,
            "pixel_identical": False,
            "difference_heatmap": None,
        }
    absdiff = cv2.absdiff(original, recreated)
    gray_diff = cv2.cvtColor(absdiff, cv2.COLOR_BGR2GRAY)
    heatmap = cv2.applyColorMap(gray_diff, cv2.COLORMAP_INFERNO)
    heatmap_path.parent.mkdir(parents=True, exist_ok=True)
    if not cv2.imwrite(str(heatmap_path), heatmap):
        raise IOError(f"Failed to save difference heatmap: {heatmap_path}")
    changed_pixels = int(np.count_nonzero(np.any(absdiff != 0, axis=2)))
    total_pixels = int(original.shape[0] * original.shape[1])
    score = float(structural_similarity(original, recreated, channel_axis=2, data_range=255))
    mae = float(np.mean(absdiff))
    return {
        "dimensions_match": True,
        "original_dimensions_px": [int(original.shape[1]), int(original.shape[0])],
        "recreated_dimensions_px": [int(recreated.shape[1]), int(recreated.shape[0])],
        "ssim": score,
        "mean_absolute_error_0_255": mae,
        "changed_pixel_count": changed_pixels,
        "changed_pixel_fraction": changed_pixels / total_pixels,
        "pixel_identical": changed_pixels == 0,
        "difference_heatmap": heatmap_path.relative_to(out_dir).as_posix(),
    }


def _relationship_integrity(path: Path) -> dict[str, Any]:
    with ZipFile(path) as archive:
        names = set(archive.namelist())
        missing = []
        external = 0
        ole_objects = 0
        for rel_part in sorted(name for name in names if name.endswith(".rels")):
            root = etree.fromstring(archive.read(rel_part))
            if rel_part == "_rels/.rels":
                source_part = ""
            else:
                directory, marker, filename = rel_part.rpartition("/_rels/")
                if not marker or not filename.endswith(".rels"):
                    raise ValueError(f"Invalid relationships part name: {rel_part}")
                source_part = posixpath.join(directory, filename[:-5])
            source_dir = posixpath.dirname(source_part)
            for rel in root.findall("rel:Relationship", NS):
                target = rel.get("Target", "")
                if (rel.get("Type") or "").endswith("/oleObject"):
                    ole_objects += 1
                if rel.get("TargetMode") == "External":
                    external += 1
                    continue
                resolved = posixpath.normpath(target.lstrip("/") if target.startswith("/") else posixpath.join(source_dir, target))
                if resolved not in names:
                    missing.append({"relationship_part": rel_part, "target": target, "resolved": resolved})
    return {"relationship_parts_checked": len([n for n in names if n.endswith(".rels")]), "missing_targets": missing, "external_relationship_count": external, "ole_object_relationship_count": ole_objects, "passed": not missing}


def _feature_inventory(path: Path) -> dict[str, Any]:
    """Detect common/advanced OOXML features without assuming a particular deck."""
    with ZipFile(path) as archive:
        names = set(archive.namelist())
        parts = ordered_slide_parts(archive)
        tables = animations = transitions = 0
        for part in parts:
            root = etree.fromstring(archive.read(part))
            tables += len(root.findall(".//a:tbl", NS))
            animations += len(root.findall(".//p:timing", NS))
            transitions += len(root.findall(".//p:transition", NS))
        rel_integrity = _relationship_integrity(path)
        counts = {
            "slide_count": len(parts),
            "chart_parts": sum(name.startswith("ppt/charts/") and name.endswith(".xml") for name in names),
            "tables": tables,
            "smartart_parts": sum(name.startswith("ppt/diagrams/") for name in names),
            "media_parts": sum(name.startswith("ppt/media/") for name in names),
            "ole_object_relationships": rel_integrity["ole_object_relationship_count"],
            "embedding_parts": sum(name.startswith("ppt/embeddings/") for name in names),
            "embedded_workbook_parts": sum(name.startswith("ppt/embeddings/") and name.lower().endswith((".xlsx", ".xlsm", ".xlsb")) for name in names),
            "notes_slide_parts": sum(name.startswith("ppt/notesSlides/notesSlide") and name.endswith(".xml") for name in names),
            "master_parts": sum(name.startswith("ppt/slideMasters/") and name.endswith(".xml") for name in names),
            "layout_parts": sum(name.startswith("ppt/slideLayouts/") and name.endswith(".xml") for name in names),
            "theme_parts": sum(name.startswith("ppt/theme/") and name.endswith(".xml") for name in names),
            "animation_slides": animations,
            "transition_slides": transitions,
            "external_relationships": rel_integrity["external_relationship_count"],
            "custom_xml_parts": sum(name.startswith("customXml/") for name in names),
            "activex_parts": sum(name.startswith("ppt/activeX/") for name in names),
            "embedded_font_parts": sum(name.startswith("ppt/fonts/") for name in names),
        }
        features = [
            {"feature": key, "count": value, "detected": value > 0,
             "preservation": "Retained in the original OOXML package; exact-copy mode preserves its part bytes and relationships."}
            for key, value in counts.items()
        ]
        return {"counts": counts, "features": features, "relationship_integrity": rel_integrity}


def _html_report(report: dict[str, Any]) -> str:
    summary = report["summary"]
    renderer_info = summary.get("renderer", {})
    skip_visual = summary.get("validation_mode") == "structural_only"
    cards = []
    for slide in report["slides"]:
        number = slide["slide"]
        visual = slide["visual"]
        issue_text = html.escape("No differences detected." if not slide["detected_issues"] else ", ".join(slide["detected_issues"]))
        correction_text = html.escape(slide["correction_status"])
        structural_json_html = html.escape(json.dumps(slide["structural"], indent=2, ensure_ascii=False))
        if visual is None:
            images_html = '<p class="muted">Visual rendering was skipped (--skip-visual); structural checks completed.</p>'
            ssim_label = "SKIPPED"
            metrics_html = f'<span>Structural checks: {"PASS" if slide["structural"]["all_structural_checks_passed"] else "DIFFERENCE"}</span>'
        else:
            heatmap = visual.get("difference_heatmap")
            heatmap_html = (f'<img src="{html.escape(heatmap)}" alt="Slide {number} absolute difference heatmap">' if heatmap else "Heatmap unavailable because render dimensions differ; no resizing applied.")
            ssim_label = "N/A" if visual["ssim"] is None else f"{visual['ssim']:.8f}"
            mae = "N/A" if visual["mean_absolute_error_0_255"] is None else f"{visual['mean_absolute_error_0_255']:.6f}"
            dims = html.escape(f"{visual['original_dimensions_px']} / {visual['recreated_dimensions_px']} px")
            metrics_html = f'''<span>Original / recreated render size: {dims}</span>
            <span>Changed pixels: {visual['changed_pixel_count']}</span>
            <span>Mean absolute error (0–255): {mae}</span>
            <span>Structural checks: {'PASS' if slide['structural']['all_structural_checks_passed'] else 'DIFFERENCE'}</span>'''
            images_html = f'''<div class="images">
            <figure><figcaption>Original slide</figcaption><a href="renders/original/slide_{number:03d}.png"><img src="renders/original/slide_{number:03d}.png" alt="Original slide {number}"></a></figure>
            <figure><figcaption>Recreated slide</figcaption><a href="renders/recreated/slide_{number:03d}.png"><img src="renders/recreated/slide_{number:03d}.png" alt="Recreated slide {number}"></a></figure>
            <figure><figcaption>Absolute difference heatmap</figcaption><a href="{html.escape(heatmap or '#')}">{heatmap_html}</a></figure>
          </div>'''
        status = "PASS" if slide["all_checks_passed"] else "DIFFERENCE"
        cards.append(f'''
        <details class="slide-card" open>
          <summary><strong>Slide {number:02d}</strong> — {status} — SSIM {ssim_label}</summary>
          <div class="metrics">
            {metrics_html}
          </div>
          {images_html}
          <p><b>Detected issues:</b> {issue_text}</p>
          <p><b>Correction status:</b> {correction_text}</p>
          <details><summary>Structural inspection</summary><pre>{structural_json_html}</pre></details>
        </details>''')
    feature_inventory_html = html.escape(json.dumps(report.get("feature_inventory", {}), indent=2, ensure_ascii=False))
    if skip_visual:
        header_renderer = "Visual rendering skipped (--skip-visual). OOXML package, relationships, and slide structure validated."
        overall_label = "STRUCTURAL PASS" if summary["passed"] else "DIFFERENCES FOUND"
        ssim_metric = "N/A"
        pixel_metric = "Skipped"
    else:
        header_renderer = html.escape(f"Renderer: {renderer_info.get('name', 'LibreOffice')} + {renderer_info.get('rasterizer', 'unknown')} at {renderer_info.get('dpi', RENDER_DPI)} DPI. Metrics use unscaled source pixels.")
        overall_label = "PASS" if summary["passed"] else "DIFFERENCES FOUND"
        ssim_metric = f"{summary['ssim_mean']:.8f}" if summary["ssim_mean"] is not None else "N/A"
        pixel_metric = f"{summary['pixel_identical_pages']}/{summary['slide_count']}"
    return f'''<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{html.escape(report['source']['filename'])} — Slide Comparison</title>
<style>
:root{{--ink:#172033;--muted:#566277;--line:#d9dfeb;--pass:#136b43;--bg:#f4f6fa;--card:#fff}}
*{{box-sizing:border-box}} body{{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 system-ui,-apple-system,"Segoe UI",sans-serif}}
header{{padding:28px max(24px,calc((100vw - 1440px)/2));background:#101c32;color:#fff}} header h1{{margin:0 0 8px;font-size:26px}} header p{{margin:4px 0;color:#d5dced}}
main{{max-width:1480px;margin:24px auto;padding:0 20px}} .summary{{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px;margin-bottom:20px}}
.metric{{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px}} .metric b{{display:block;font-size:21px}} .metric span{{color:var(--muted)}}
.notice{{background:#fff;border-left:4px solid #26724d;padding:16px;margin:16px 0;border-radius:6px}}
.muted{{color:var(--muted);font-style:italic}}
.slide-card{{background:var(--card);border:1px solid var(--line);border-radius:10px;margin:14px 0;padding:14px}} summary{{cursor:pointer}} .slide-card>summary{{font-size:18px}}
.images{{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;margin:12px 0}} figure{{margin:0;border:1px solid var(--line);border-radius:8px;overflow:hidden;background:#fff}} figcaption{{font-weight:700;padding:8px 10px;background:#eef1f7}} figure img{{display:block;width:100%;height:auto}}
.metrics{{display:flex;gap:8px 18px;flex-wrap:wrap;color:var(--muted);font-size:13px;margin:10px 0}} pre{{max-height:420px;overflow:auto;background:#101c32;color:#e8edf8;padding:12px;border-radius:6px;font-size:12px}}
footer{{color:var(--muted);padding:20px 0 42px}} @media(max-width:900px){{.images{{grid-template-columns:1fr}}}}
</style></head><body>
<header><h1>Original vs. Recreated PowerPoint</h1><p>Slide-by-slide visual and structural validation</p><p>{header_renderer}</p></header>
<main><section class="summary">
<div class="metric"><b>{overall_label}</b><span>Overall QA status</span></div>
<div class="metric"><b>{summary['slide_count']}</b><span>Slides compared</span></div>
<div class="metric"><b>{summary['package_parts_matched']}/{summary['package_parts_source']}</b><span>OOXML parts byte-identical</span></div>
<div class="metric"><b>{ssim_metric}</b><span>Mean SSIM (all pages)</span></div>
<div class="metric"><b>{pixel_metric}</b><span>Pixel-identical slide renders</span></div>
<div class="metric"><b>{summary['missing_relationship_targets']}</b><span>Missing relationship targets</span></div>
</section>
<div class="notice"><b>Interpretation:</b> Difference heatmaps show raw absolute channel differences without contrast stretching; black means zero difference. SSIM is calculated from the rendered source and output images with scikit-image. Structural checks parse original OOXML positions, dimensions, rotation, text runs, font attributes, color values, shape properties, picture crop and relationships. A score is never adjusted or normalized beyond SSIM's standard definition.</div>
<details><summary><strong>Detected source features and preservation assessment</strong></summary><pre>{feature_inventory_html}</pre></details>
<h2>Per-slide comparison</h2>
{''.join(cards)}
<footer>Generated by the reusable PPTX engine. Original and recreated render PNGs, raw difference heatmaps, metrics JSON, and this HTML file are colocated in this workspace.</footer>
</main></body></html>'''


def _run_comparison_impl(source: Path, recreated: Path, out_dir: Path, dpi: int, *, skip_visual: bool = False) -> int:
    if not source.is_file() or not recreated.is_file():
        raise FileNotFoundError("Both original and recreated PPTX files must exist")
    for owned_directory in (out_dir / "renders", out_dir / "heatmaps"):
        if owned_directory.exists():
            shutil.rmtree(owned_directory)
    for owned_file in (out_dir / "metrics.json", out_dir / "index.html"):
        owned_file.unlink(missing_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)

    comparison = structural_report(source, recreated)
    rel_source = _relationship_integrity(source)
    rel_recreated = _relationship_integrity(recreated)
    feature_inventory = _feature_inventory(source)

    source_page_count: int | None = None
    output_page_count: int | None = None
    slides: list[dict[str, Any]] = []
    renderer_info: dict[str, Any]

    if skip_visual:
        renderer_info = {"name": None, "rasterizer": None, "dpi": dpi, "skipped": True}
        for index, structure in enumerate(comparison["slides"], 1):
            detected = list(structure["detected_issues"])
            passed = not detected and structure["all_structural_checks_passed"]
            correction_status = (
                "No structural differences detected (visual rendering skipped)."
                if passed else
                "Difference documented; exact-source baseline was not modified automatically. Investigate before sign-off."
            )
            slides.append({
                "slide": index,
                "original_render": None,
                "recreated_render": None,
                "visual": None,
                "structural": structure,
                "detected_issues": detected,
                "correction_status": correction_status,
                "all_checks_passed": passed,
            })
    else:
        libreoffice_bin = find_libreoffice()
        if not libreoffice_bin:
            raise RuntimeError(
                "LibreOffice was not found on PATH or standard install locations. "
                "Install LibreOffice, set PPTX_ENGINE_LIBREOFFICE, or rerun with --skip-visual."
            )
        rasterizer = find_pdf_rasterizer()
        if not rasterizer["backend"]:
            raise RuntimeError(
                "No PDF rasterizer was found. Install Poppler (pdfinfo & pdftoppm on PATH) "
                "or install pypdfium2 (pip install pypdfium2), or rerun with --skip-visual."
            )
        (out_dir / "renders/original").mkdir(parents=True)
        (out_dir / "renders/recreated").mkdir(parents=True)
        (out_dir / "heatmaps").mkdir(parents=True)

        with tempfile.TemporaryDirectory(prefix="pptx-compare-lo-") as tmpdir:
            temp = Path(tmpdir)
            source_pdf = _convert_to_pdf(source, temp / "pdf-source", temp / "profile-source", libreoffice_bin)
            output_pdf = _convert_to_pdf(recreated, temp / "pdf-recreated", temp / "profile-recreated", libreoffice_bin)
            source_page_count, source_pngs = _render_pngs(source_pdf, out_dir / "renders/original", dpi, rasterizer)
            output_page_count, recreated_pngs = _render_pngs(output_pdf, out_dir / "renders/recreated", dpi, rasterizer)
        if source_page_count != len(source_pngs) or output_page_count != len(recreated_pngs):
            raise AssertionError("PDF page count and raster render count differ")
        if len(source_pngs) != len(recreated_pngs):
            raise AssertionError("Original and recreated slide counts differ")

        rasterizer_name, rasterizer_version = _rasterizer_label(rasterizer)
        renderer_info = {
            "name": "LibreOffice",
            "libreoffice_path": libreoffice_bin,
            "rasterizer": rasterizer_name,
            "rasterizer_version": rasterizer_version,
            "dpi": dpi,
            "opencv_version": cv2.__version__,
            "scikit_image_version": __import__("skimage").__version__,
            "numpy_version": np.__version__,
        }

        for index, (source_path, output_path, structure) in enumerate(zip(source_pngs, recreated_pngs, comparison["slides"]), 1):
            heatmap_path = out_dir / "heatmaps" / f"slide_{index:03d}_difference.png"
            visual = _visual_metrics(source_path, output_path, heatmap_path, out_dir)
            detected = list(structure["detected_issues"])
            if not visual["dimensions_match"]:
                detected.append("render_dimensions_differ")
            if not visual["pixel_identical"]:
                detected.append("render_pixels_differ")
            if visual["ssim"] is not None and visual["ssim"] < 1.0 and "render_pixels_differ" not in detected:
                detected.append("ssim_below_1")
            passed = not detected and structure["all_structural_checks_passed"]
            correction_status = (
                "No correction needed; exact source-package preservation produced no detectable difference."
                if passed else
                "Difference documented; exact-source baseline was not modified automatically. Investigate before sign-off."
            )
            slides.append({
                "slide": index,
                "original_render": source_path.relative_to(out_dir).as_posix(),
                "recreated_render": output_path.relative_to(out_dir).as_posix(),
                "visual": visual,
                "structural": structure,
                "detected_issues": detected,
                "correction_status": correction_status,
                "all_checks_passed": passed,
            })

    source_pkg, output_pkg = comparison["package"]["source_sha256"], comparison["package"]["recreated_sha256"]
    count_totals: dict[str, int] = {}
    for slide in comparison["slides"]:
        for kind, count in slide["object_counts"].items():
            count_totals[kind] = count_totals.get(kind, 0) + count
    structural_pass = all(slide["structural"]["all_structural_checks_passed"] for slide in slides)
    relationships_pass = rel_source["passed"] and rel_recreated["passed"]

    if skip_visual:
        ssim_mean: float | None = None
        ssim_min: float | None = None
        pixel_identical_pages: int | None = None
        visual_pass = True
        page_count_pass = True
    else:
        ssim_scores = [slide["visual"]["ssim"] for slide in slides if slide["visual"] is not None and slide["visual"]["ssim"] is not None]
        ssim_mean = float(np.mean(ssim_scores)) if ssim_scores else 0.0
        ssim_min = float(np.min(ssim_scores)) if ssim_scores else 0.0
        pixel_identical_pages = sum(bool(slide["visual"] and slide["visual"]["pixel_identical"]) for slide in slides)
        visual_pass = all(bool(slide["visual"] and slide["visual"]["pixel_identical"] and slide["visual"]["dimensions_match"]) for slide in slides)
        page_count_pass = source_page_count == len(slides) == output_page_count

    summary = {
        "passed": bool(
            comparison["package"]["all_parts_byte_identical"]
            and comparison["slide_order_matches"]
            and page_count_pass
            and structural_pass and visual_pass and relationships_pass
        ),
        "validation_mode": "structural_only" if skip_visual else "visual_and_structural",
        "slide_count": len(slides),
        "slide_order_matches": comparison["slide_order_matches"],
        "package_parts_source": comparison["package"]["part_count_source"],
        "package_parts_matched": comparison["package"]["part_count_source"] - len(comparison["package"]["missing_parts"]) - len(comparison["package"]["changed_parts"]),
        "package_sha256_source": source_pkg,
        "package_sha256_recreated": output_pkg,
        "package_byte_identical": comparison["package"]["all_parts_byte_identical"],
        "ssim_mean": ssim_mean,
        "ssim_min": ssim_min,
        "pixel_identical_pages": pixel_identical_pages,
        "structurally_identical_pages": sum(slide["structural"]["all_structural_checks_passed"] for slide in slides),
        "missing_relationship_targets": len(rel_source["missing_targets"]) + len(rel_recreated["missing_targets"]),
        "source_page_count": source_page_count,
        "recreated_page_count": output_page_count,
        "native_object_counts": count_totals,
        "font_sizes_hundredth_pt_unique": sorted({size for slide in comparison["slides"] for size in slide.get("font_size_hundredth_pt_values", [])}, key=lambda value: int(value)),
        "renderer": renderer_info,
    }
    report = {
        "summary": summary,
        "package_comparison": comparison["package"],
        "relationship_integrity": {"source": rel_source, "recreated": rel_recreated},
        "structural_editability": {
            "native_objects_detected": count_totals,
            "editable_text_nodes": sum(slide["structural"]["text_node_count"] for slide in slides),
            "picture_crops_and_transforms_compared": sum(slide["structural"]["image_count"] for slide in slides),
            "tables": feature_inventory["counts"]["tables"],
            "chart_parts": feature_inventory["counts"]["chart_parts"],
            "all_package_parts_match": comparison["package"]["all_parts_byte_identical"],
            "all_slide_object_signatures_match": structural_pass,
        },
        "source": {"filename": source.name, "sha256": source_pkg},
        "recreated": {"filename": recreated.name, "sha256": output_pkg},
        "feature_inventory": feature_inventory,
        "slides": slides,
        "limitations": [
            "The pipeline uses exact OOXML package preservation; it does not semantically reconstruct every detected feature.",
            "Detected charts, tables, notes, media, animations, transitions, embedded objects, or extension parts are preserved as source package components; editability is inherited from the source file.",
            "Visual comparisons are tied to the recorded LibreOffice/rasterizer renderer and settings.",
        ],
        "correction_summary": ("No differences detected; no correction needed." if summary["passed"] else "Differences were detected and recorded; no differences are hidden or normalized."),
    }
    metrics_path = out_dir / "metrics.json"
    metrics_path.write_text(json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    (out_dir / "index.html").write_text(_html_report(report), encoding="utf-8", newline="\n")
    print(f"Visual comparison report: {out_dir / 'index.html'}")
    print(f"Metrics: {metrics_path}")
    print(f"Status: {'PASS' if summary['passed'] else 'DIFFERENCES FOUND'} ({summary['validation_mode']})")
    if not skip_visual and ssim_mean is not None and ssim_min is not None:
        print(f"Slides: {summary['slide_count']}; pixel-identical: {summary['pixel_identical_pages']}; SSIM mean/min: {ssim_mean:.8f}/{ssim_min:.8f}")
    else:
        print(f"Slides: {summary['slide_count']}; structurally identical: {summary['structurally_identical_pages']}")
    print(f"OOXML parts byte-identical: {summary['package_parts_matched']}/{summary['package_parts_source']}")
    return 0 if summary["passed"] else 1


def run_comparison(source: Path, recreated: Path, output_dir: Path, *, dpi: int = 96, skip_visual: bool = False) -> int:
    """Run one comparison in a caller-selected presentation workspace (re-entrant)."""
    resolved_source = Path(source).resolve()
    resolved_recreated = Path(recreated).resolve()
    resolved_out = Path(output_dir).resolve()
    resolved_dpi = int(dpi)
    if resolved_dpi < 36 or resolved_dpi > 600:
        raise ValueError("DPI must be between 36 and 600")
    if resolved_source == resolved_recreated:
        raise ValueError("Source and recreated deck paths must be distinct")
    return _run_comparison_impl(resolved_source, resolved_recreated, resolved_out, resolved_dpi, skip_visual=skip_visual)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Compare any source and regenerated PPTX in a chosen report folder")
    parser.add_argument("--source", type=Path, required=True)
    parser.add_argument("--recreated", type=Path, required=True)
    parser.add_argument("--out", type=Path, required=True)
    parser.add_argument("--dpi", type=int, default=96)
    parser.add_argument("--skip-visual", action="store_true", help="skip rendering and run structural/package checks only")
    args = parser.parse_args(argv)
    return run_comparison(args.source, args.recreated, args.out, dpi=args.dpi, skip_visual=args.skip_visual)


if __name__ == "__main__":
    raise SystemExit(main())
