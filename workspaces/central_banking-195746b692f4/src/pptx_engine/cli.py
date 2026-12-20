"""Command-line interface for arbitrary PPTX files and isolated workspaces."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Sequence

from .context import ENGINE_PROJECT_ROOT, ProjectContext
from .pipeline import build, prepare, run_pipeline, validate


def main(
    argv: Sequence[str] | None = None,
    *,
    default_input: Path | None = None,
    default_workspace: Path | None = None,
) -> int:
    parser = argparse.ArgumentParser(
        prog="python main.py",
        description="Inspect and preserve arbitrary PPTX presentations in separate hash-isolated source projects.",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)
    commands = {
        "extract": "Inspect OOXML, extract media/metadata, and generate slide-specific source modules.",
        "build": "Create output/recreated.pptx with exact OOXML package preservation.",
        "validate": "Render and compare the input and regenerated deck slide by slide.",
        "report": "Refresh validation and create the HTML gallery and machine-readable report.",
        "pipeline": "Run extraction, source generation, build, validation, and report end to end.",
    }
    for name, help_text in commands.items():
        command_parser = subparsers.add_parser(name, help=help_text)
        if default_input is None:
            command_parser.add_argument("--input", type=Path, required=True, help="PPTX file to process")
        else:
            command_parser.add_argument("--input", type=Path, default=default_input, help="PPTX file to process")
        default_root = default_workspace or (ENGINE_PROJECT_ROOT / "workspaces")
        command_parser.add_argument("--workspace-root", type=Path, default=default_root, help="root for isolated presentation workspaces")
        command_parser.add_argument("--workspace", type=Path, default=default_workspace, help="explicit workspace path (must belong to this input hash)")
        command_parser.add_argument("--dpi", type=int, default=96, help="consistent render DPI for visual validation")
    args = parser.parse_args(argv)
    context = ProjectContext.resolve(args.input, args.workspace_root, args.workspace)

    if args.command == "extract":
        result = prepare(context)
    elif args.command == "build":
        result = {"workspace": str(context.workspace), "build": build(context, refresh=True)}
    elif args.command in ("validate", "report"):
        prepare(context)
        result = {"workspace": str(context.workspace), "validation": validate(context, dpi=args.dpi, refresh=False)}
    elif args.command == "pipeline":
        result = run_pipeline(context, dpi=args.dpi)
    else:
        parser.error(f"Unknown command: {args.command}")
        return 2
    print(json.dumps(result, indent=2, ensure_ascii=False))
    return 0
