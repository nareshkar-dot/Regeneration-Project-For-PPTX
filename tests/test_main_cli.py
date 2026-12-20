"""CLI smoke and multi-input workspace isolation tests for the universal engine."""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DECKS = [ROOT / "data/source/central_banking.pptx", ROOT / "tests/fixtures/second_design.pptx"]


class MainCliTests(unittest.TestCase):
    def run_cli(self, *args: str) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            [sys.executable, str(ROOT / "main.py"), *args],
            cwd=ROOT,
            check=True,
            capture_output=True,
            text=True,
            timeout=180,
        )

    def test_help_lists_dynamic_commands(self):
        result = self.run_cli("--help")
        for command in ("extract", "build", "validate", "report", "pipeline"):
            self.assertIn(command, result.stdout)
        extract_help = self.run_cli("extract", "--help")
        self.assertIn("--input", extract_help.stdout)

    def test_extract_creates_distinct_adaptive_workspaces(self):
        with tempfile.TemporaryDirectory(prefix="pptx-engine-tests-") as temp:
            workspace_root = Path(temp) / "workspaces"
            summaries = []
            for deck in DECKS:
                result = self.run_cli("extract", "--input", str(deck), "--workspace-root", str(workspace_root))
                summaries.append(json.loads(result.stdout))

            first = summaries[0]
            second = summaries[1]
            self.assertNotEqual(first["extraction"]["workspace"], second["extraction"]["workspace"])
            self.assertEqual(first["extraction"]["slide_count"], 27)
            self.assertEqual(second["extraction"]["slide_count"], 3)
            self.assertNotEqual(first["extraction"]["slide_size"], second["extraction"]["slide_size"])
            self.assertEqual(first["generation"]["generated_slide_modules"], 27)
            self.assertEqual(second["generation"]["generated_slide_modules"], 3)
            self.assertEqual(second["extraction"]["feature_counts"]["tables"], 1)
            self.assertEqual(second["extraction"]["feature_counts"]["chart_parts"], 1)

            for summary, expected in zip(summaries, (27, 3)):
                workspace = Path(summary["extraction"]["workspace"])
                modules = sorted((workspace / "src/presentation/slides").glob("slide_*.py"))
                self.assertEqual(len(modules), expected)
                self.assertTrue((workspace / "input/original.pptx").is_file())
                self.assertTrue((workspace / "data/metadata/features.json").is_file())
                self.assertTrue((workspace / "data/metadata/extraction_report.md").is_file())
                self.assertTrue((workspace / "src/pptx_engine/cli.py").is_file())


if __name__ == "__main__":
    unittest.main()
