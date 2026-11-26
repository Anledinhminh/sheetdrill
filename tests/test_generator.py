"""Tests for deterministic starter workbook and source file generation."""

from __future__ import annotations

import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from sheetdrill.catalog import EXAMS
from sheetdrill.generator import generate_all


class TestGenerator(unittest.TestCase):
    def test_generate_all_creates_every_template_cleanly(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            out_dir = generate_all(Path(tmp))
            self.assertEqual(out_dir, Path(tmp))

            for exam in EXAMS:
                for proj in exam["projects"]:
                    wb_path = out_dir / proj["workbook"]
                    self.assertTrue(wb_path.exists(), f"Missing generated workbook: {wb_path}")
                    wb = openpyxl.load_workbook(wb_path)
                    try:
                        self.assertGreaterEqual(len(wb.sheetnames), 1)
                    finally:
                        wb.close()
                    for extra in proj.get("extra_files", []):
                        ef_path = out_dir / extra
                        self.assertTrue(ef_path.exists(), f"Missing external file: {ef_path}")
                        self.assertGreater(ef_path.stat().st_size, 10)


if __name__ == "__main__":
    unittest.main()
