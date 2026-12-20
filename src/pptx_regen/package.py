"""Original OOXML package access and byte-identical preservation utilities."""
from __future__ import annotations

import hashlib
import os
import shutil
from pathlib import Path, PurePosixPath
from zipfile import BadZipFile, ZipFile

from .metadata import METADATA_ROOT, SOURCE_PPTX, read_json


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _safe_part_name(part_name: str) -> str:
    pure = PurePosixPath(part_name)
    if pure.is_absolute() or ".." in pure.parts or not pure.parts:
        raise ValueError(f"Unsafe OOXML part name: {part_name!r}")
    return str(pure)


def read_part(part_name: str, source: Path = SOURCE_PPTX) -> bytes:
    safe_name = _safe_part_name(part_name)
    try:
        with ZipFile(source, "r") as archive:
            return archive.read(safe_name)
    except (BadZipFile, KeyError) as exc:
        raise ValueError(f"Cannot read OOXML part {safe_name!r} from {source}") from exc


def source_hash() -> str:
    return sha256_file(SOURCE_PPTX)


def expected_source_hash() -> str:
    manifest = read_json(METADATA_ROOT / "package_manifest.json")
    return manifest["source_sha256"]


def verify_source_package(source: Path = SOURCE_PPTX) -> dict[str, object]:
    expected = expected_source_hash()
    actual = sha256_file(source)
    with ZipFile(source, "r") as archive:
        bad_member = archive.testzip()
        members = archive.namelist()
    if bad_member:
        raise ValueError(f"Corrupt ZIP member: {bad_member}")
    if actual != expected:
        raise ValueError(f"Source PPTX hash mismatch: expected {expected}, found {actual}")
    return {"sha256": actual, "member_count": len(members), "zip_integrity": True}


def copy_exact_package(destination: Path, source: Path = SOURCE_PPTX, *, overwrite: bool = False) -> str:
    """Copy original bytes without parsing/reserializing; return their SHA-256."""
    source = source.resolve()
    destination = destination.resolve()
    if destination == source:
        raise ValueError("Output path must differ from the bundled source PPTX")
    if destination.exists() and not overwrite:
        raise FileExistsError(f"Refusing to overwrite existing output: {destination}")
    if destination.is_dir():
        raise IsADirectoryError(destination)
    destination.parent.mkdir(parents=True, exist_ok=True)
    temporary = destination.with_name(destination.name + ".tmp")
    try:
        shutil.copyfile(source, temporary)
        if sha256_file(temporary) != sha256_file(source):
            raise IOError("Copied PPTX hash differs from the source package")
        os.replace(temporary, destination)
    finally:
        if temporary.exists():
            temporary.unlink()
    return sha256_file(destination)
