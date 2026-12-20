"""Unit tests for input identity, collision prevention, and fixture diversity."""
from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
from pptx_engine.context import ProjectContext


class GenericEngineTests(unittest.TestCase):
    def test_different_inputs_resolve_to_distinct_hash_isolated_workspaces(self):
        first = ROOT / "data/source/central_banking.pptx"
        second = ROOT / "tests/fixtures/second_design.pptx"
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp) / "workspaces"
            context_a = ProjectContext.resolve(first, root)
            context_b = ProjectContext.resolve(second, root)
            self.assertNotEqual(context_a.workspace, context_b.workspace)
            self.assertNotEqual(context_a.source_sha256, context_b.source_sha256)

    def test_explicit_workspace_hash_conflict_is_refused(self):
        with tempfile.TemporaryDirectory() as temp:
            workspace = Path(temp) / "one-workspace"
            first = ProjectContext.resolve(ROOT / "data/source/central_banking.pptx", workspace=workspace)
            first.write_manifest()
            with self.assertRaises(FileExistsError):
                ProjectContext.resolve(ROOT / "tests/fixtures/second_design.pptx", workspace=workspace)
            self.assertEqual(ProjectContext.resolve(ROOT / "data/source/central_banking.pptx", workspace=workspace).source_sha256, first.source_sha256)

    def test_second_fixture_is_structurally_distinct_and_valid(self):
        source = ROOT / "tests/fixtures/second_design.pptx"
        prs = Presentation(source)
        self.assertEqual(len(prs.slides), 3)
        self.assertEqual((prs.slide_width / 914400, prs.slide_height / 914400), (10.0, 7.5))
        table_count = sum(shape.has_table for slide in prs.slides for shape in slide.shapes)
        chart_count = sum(shape.has_chart for slide in prs.slides for shape in slide.shapes)
        picture_count = sum(shape.shape_type == 13 for slide in prs.slides for shape in slide.shapes)
        self.assertEqual((table_count, chart_count, picture_count), (1, 1, 1))


if __name__ == "__main__":
    unittest.main()
