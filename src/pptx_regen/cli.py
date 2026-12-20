"""CLI: validate project sources or explicitly regenerate a PPTX."""
from __future__ import annotations

import argparse
import json
from pathlib import Path

from .metadata import PROJECT_ROOT, SOURCE_PPTX
from .quality import run_quality_checks
from .regenerate import regenerate_exact


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="pptx-regenerate")
    parser.add_argument("--validate-only", action="store_true", help="run read-only code/data checks; do not write a PPTX")
    parser.add_argument("--source", type=Path, default=SOURCE_PPTX, help="source PPTX; must match bundled metadata hash")
    parser.add_argument("--output", type=Path, default=PROJECT_ROOT / "output" / "recreated.pptx")
    parser.add_argument("--force", action="store_true", help="allow replacing the chosen output file")
    args = parser.parse_args(argv)

    if args.validate_only:
        result = run_quality_checks()
        print(json.dumps(result, indent=2, ensure_ascii=False))
        return 0

    result = regenerate_exact(args.output, overwrite=args.force, source_path=args.source)
    print(json.dumps(result, indent=2, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
