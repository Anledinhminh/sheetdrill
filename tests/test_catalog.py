"""Tests for exam catalog integrity, MO-210 domain coverage, and clean-room legal compliance."""

from __future__ import annotations

import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from sheetdrill.catalog import DOMAINS, EXAMS


class TestCatalog(unittest.TestCase):
    def test_exam_counts_and_unique_ids(self) -> None:
        self.assertEqual(len(EXAMS), 4)
        exam_ids = [e["id"] for e in EXAMS]
        self.assertEqual(len(exam_ids), len(set(exam_ids)))

        project_ids = []
        total_tasks = 0
        for exam in EXAMS:
            self.assertGreater(exam["duration_minutes"], 0)
            self.assertEqual(exam["passing_score"], 700)
            for proj in exam["projects"]:
                project_ids.append(proj["id"])
                self.assertEqual(len(proj["tasks"]), 5)
                task_ids = [t["id"] for t in proj["tasks"]]
                self.assertEqual(len(task_ids), len(set(task_ids)))
                for task in proj["tasks"]:
                    total_tasks += 1
                    self.assertIn(task["domain"], DOMAINS)
                    self.assertTrue(task["prompt"].strip())
                    self.assertTrue(len(task["help_steps"]) >= 1)
                    self.assertTrue(len(task["checks"]) >= 1)

        self.assertEqual(len(project_ids), 25)
        self.assertEqual(len(project_ids), len(set(project_ids)))
        self.assertEqual(total_tasks, 125)

    def test_all_five_domains_covered_in_full_exams(self) -> None:
        for exam in EXAMS[:3]:
            domains_seen = {
                task["domain"]
                for proj in exam["projects"]
                for task in proj["tasks"]
            }
            self.assertEqual(domains_seen, set(DOMAINS.keys()))

    def test_clean_room_no_vendor_leaks(self) -> None:
        forbidden = ["northwind", "gmetrix", "certiport"]
        blob = str(EXAMS).lower()
        for word in forbidden:
            self.assertNotIn(word, blob, f"Forbidden vendor/sample term found in catalog: {word}")


if __name__ == "__main__":
    unittest.main()
