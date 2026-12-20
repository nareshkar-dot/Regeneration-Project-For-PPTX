"""Entry point for this generated, presentation-specific source project."""
from __future__ import annotations
import sys
from pathlib import Path
PROJECT_ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(PROJECT_ROOT / "src"))
from pptx_engine.project_cli import main
if __name__ == "__main__":
    raise SystemExit(main(project_root=PROJECT_ROOT))
