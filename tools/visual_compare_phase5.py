"""Backward-compatible entry point to the generic visual comparison engine.

Example:
  python tools/visual_compare_phase5.py --source input/original.pptx \
      --recreated output/recreated.pptx --out output/validation
"""
from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from pptx_engine.visual_compare import main

if __name__ == "__main__":
    raise SystemExit(main())
