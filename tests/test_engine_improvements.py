"""Tests for usability, cross-platform discovery, table extraction, and HTML escaping."""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from pptx_engine import __version__
from pptx_engine.context import ProjectContext
from pptx_engine.extractor import extract_presentation
from pptx_engine.visual_compare import environment_report, find_libreoffice, run_comparison

DEMO3 = ROOT / "input" / "demo-3.pptx"


class EngineImprovementTests(unittest.TestCase):
    def run_cli(self, *args: str, check: bool = True) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            [sys.executable, str(ROOT / "main.py"), *args],
            cwd=ROOT,
            check=check,
            capture_output=True,
            text=True,
            timeout=180,
        )

    def test_version_matches_pyproject(self):
        pyproject = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
        self.assertIn(f'version = "{__version__}"', pyproject)

    def test_doctor_command_runs_without_input(self):
        result = self.run_cli("doctor")
        payload = json.loads(result.stdout)
        self.assertIn("visual_validation_ready", payload)
        self.assertIn("structural_validation_ready", payload)
        self.assertIn("libreoffice", payload)
        self.assertIn("pdf_rasterizer", payload)
        self.assertTrue(payload["structural_validation_ready"])

    def test_demo3_pipeline_skip_visual_and_table_extraction(self):
        with tempfile.TemporaryDirectory(prefix="pptx-demo3-test-") as temp:
            ws_root = Path(temp) / "workspaces"
            result = self.run_cli(
                "pipeline",
                "--input",
                str(DEMO3),
                "--workspace-root",
                str(ws_root),
                "--skip-visual",
            )
            payload = json.loads(result.stdout)
            self.assertEqual(payload["extraction"]["slide_count"], 10)
            self.assertEqual(payload["extraction"]["feature_counts"]["tables"], 1)
            self.assertEqual(payload["extraction"]["feature_counts"]["notes_slides"], 8)
            self.assertTrue(payload["build"]["byte_identical_to_input"])
            self.assertEqual(payload["validation"]["status"], "structural_only")
            self.assertEqual(payload["validation"]["validation_mode"], "structural_only")
            self.assertIsNone(payload["validation"]["ssim_mean"])
            self.assertIsNone(payload["validation"]["pixel_identical_pages"])

            workspace = Path(payload["workspace"])
            slide7 = json.loads((workspace / "data/metadata/slides/slide_007.json").read_text(encoding="utf-8"))
            tables = [obj["table"] for obj in slide7["objects"] if obj.get("table")]
            self.assertEqual(len(tables), 1)
            self.assertEqual(tables[0]["row_count"], 7)
            self.assertEqual(tables[0]["column_count"], 2)
            self.assertEqual(tables[0]["rows"][0], ["Noise source", "How it is reduced"])

            html_text = (workspace / "output/validation/index.html").read_text(encoding="utf-8")
            self.assertIn("STRUCTURAL PASS", html_text)
            self.assertIn("&quot;source_part&quot;: &quot;ppt/slides/slide1.xml&quot;", html_text)
            self.assertNotIn('"source_part": "ppt/slides/slide1.xml"', html_text)

    def test_cli_reports_clean_error_for_missing_input(self):
        result = self.run_cli("extract", "--input", "does_not_exist.pptx", check=False)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("error:", result.stderr)
        self.assertNotIn("Traceback", result.stderr)

    def test_libreoffice_env_override(self):
        with mock.patch.dict("os.environ", {"PPTX_ENGINE_LIBREOFFICE": str(DEMO3)}):
            self.assertEqual(find_libreoffice(), str(DEMO3.resolve()))

    def test_broken_relationship_does_not_write_manifest(self):
        with tempfile.TemporaryDirectory(prefix="pptx-broken-rel-") as temp:
            broken = Path(temp) / "broken.pptx"
            with ZipFile(DEMO3, "r") as src, ZipFile(broken, "w") as dst:
                for info in src.infolist():
                    data = src.read(info.filename)
                    if info.filename == "ppt/slides/_rels/slide1.xml.rels":
                        text = data.decode("utf-8").replace("slideLayout2.xml", "missingLayout.xml")
                        data = text.encode("utf-8")
                    dst.writestr(info, data)
            ws = Path(temp) / "ws"
            ctx = ProjectContext.resolve(broken, workspace=ws)
            with self.assertRaises(ValueError):
                extract_presentation(ctx)
            self.assertFalse((ws / "manifest.json").exists())

    def test_run_comparison_rejects_same_path_and_invalid_dpi(self):
        with tempfile.TemporaryDirectory(prefix="pptx-cmp-") as temp:
            out = Path(temp) / "out"
            with self.assertRaises(ValueError):
                run_comparison(DEMO3, DEMO3, out)
            with self.assertRaises(ValueError):
                run_comparison(DEMO3, ROOT / "tests/fixtures/second_design.pptx", out, dpi=10)

    def test_environment_report_missing_rasterizer_hint(self):
        with mock.patch("pptx_engine.visual_compare.find_pdf_rasterizer", return_value={"backend": None}):
            report = environment_report()
            self.assertFalse(report["visual_validation_ready"])
            self.assertTrue(any("pypdfium2" in hint for hint in report["hints"]))


if __name__ == "__main__":
    unittest.main()
