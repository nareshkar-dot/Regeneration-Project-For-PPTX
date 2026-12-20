"""Per-presentation run context and collision-safe workspace naming."""
from __future__ import annotations

import hashlib
import json
import re
import shutil
from dataclasses import dataclass
from pathlib import Path
from typing import Any

ENGINE_PROJECT_ROOT = Path(__file__).resolve().parents[2]


def file_sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def safe_slug(value: str) -> str:
    slug = re.sub(r"[^a-zA-Z0-9._-]+", "-", Path(value).stem).strip(".-_").lower()
    return (slug[:64] or "presentation")


@dataclass(frozen=True)
class ProjectContext:
    input_path: Path
    workspace: Path
    source_sha256: str

    @classmethod
    def resolve(
        cls,
        input_path: Path,
        workspace_root: Path | None = None,
        workspace: Path | None = None,
    ) -> "ProjectContext":
        source = Path(input_path).expanduser().resolve()
        if not source.is_file():
            raise FileNotFoundError(f"Input PPTX does not exist: {source}")
        digest = file_sha256(source)
        if workspace is not None:
            resolved_workspace = Path(workspace).expanduser()
            if not resolved_workspace.is_absolute():
                resolved_workspace = ENGINE_PROJECT_ROOT / resolved_workspace
            resolved_workspace = resolved_workspace.resolve()
        else:
            base = Path(workspace_root or (ENGINE_PROJECT_ROOT / "workspaces")).expanduser()
            if not base.is_absolute():
                base = ENGINE_PROJECT_ROOT / base
            base = base.resolve()
            resolved_workspace = base / f"{safe_slug(source.name)}-{digest[:12]}"
        manifest_path = resolved_workspace / "manifest.json"
        if manifest_path.is_file():
            manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
            existing_hash = manifest.get("source", {}).get("sha256")
            if existing_hash and existing_hash != digest:
                raise FileExistsError(
                    f"Workspace {resolved_workspace} belongs to a different PPTX hash. "
                    "Choose another --workspace; existing presentation data was not changed."
                )
        return cls(input_path=source, workspace=resolved_workspace, source_sha256=digest)

    @property
    def stored_input(self) -> Path:
        return self.workspace / "input" / "original.pptx"

    @property
    def metadata_dir(self) -> Path:
        return self.workspace / "data" / "metadata"

    @property
    def assets_dir(self) -> Path:
        return self.workspace / "data" / "assets" / "media"

    @property
    def output_dir(self) -> Path:
        return self.workspace / "output"

    def stage_input(self) -> Path:
        self.stored_input.parent.mkdir(parents=True, exist_ok=True)
        if self.input_path != self.stored_input.resolve():
            if self.stored_input.is_file() and file_sha256(self.stored_input) == self.source_sha256:
                return self.stored_input
            temporary = self.stored_input.with_suffix(".pptx.tmp")
            shutil.copyfile(self.input_path, temporary)
            if file_sha256(temporary) != self.source_sha256:
                temporary.unlink(missing_ok=True)
                raise IOError("Staged input hash changed while copying")
            temporary.replace(self.stored_input)
        return self.stored_input

    def write_manifest(self, extraction_summary: dict[str, Any] | None = None) -> Path:
        self.workspace.mkdir(parents=True, exist_ok=True)
        path = self.workspace / "manifest.json"
        existing: dict[str, Any] = {}
        if path.is_file():
            existing = json.loads(path.read_text(encoding="utf-8"))
            old_hash = existing.get("source", {}).get("sha256")
            if old_hash and old_hash != self.source_sha256:
                raise FileExistsError(f"Refusing to replace workspace for another presentation: {self.workspace}")
        manifest = {
            "schema_version": 1,
            "engine": "pptx-reverse-engineering-engine",
            "source": {
                "filename": self.input_path.name,
                "stored_path": "input/original.pptx",
                "sha256": self.source_sha256,
            },
            "workspace": ".",
            "extraction": extraction_summary or existing.get("extraction"),
            "generation": existing.get("generation"),
            "validation": existing.get("validation"),
        }
        path.write_text(json.dumps(manifest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        return path
