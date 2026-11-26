"""Tests for the automated OpenXML + openpyxl MO-210 grading engine."""

from __future__ import annotations

import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl
from openpyxl.workbook.defined_name import DefinedName

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from sheetdrill.catalog import EXAMS
from sheetdrill.generator import generate_all
from sheetdrill.grader import compute_exam_summary, export_html_report, grade_project, save_history


class TestGrader(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls._tmp = tempfile.TemporaryDirectory()
        cls.tpl_dir = generate_all(Path(cls._tmp.name) / "templates")

    @classmethod
    def tearDownClass(cls) -> None:
        cls._tmp.cleanup()

    def test_all_90_baseline_tasks_fail_cleanly_with_zero_errors(self) -> None:
        for exam in EXAMS:
            for proj in exam["projects"]:
                res = grade_project(proj, self.tpl_dir / proj["workbook"])
                self.assertEqual(len(res["tasks"]), len(proj["tasks"]))
                for task_res in res["tasks"]:
                    for line in task_res["details"]:
                        self.assertNotIn("Evaluation error", line)
                        self.assertNotIn("Unknown check type", line)
                    self.assertFalse(
                        task_res["passed"],
                        f"Starter workbook unexpectedly pre-passed {proj['id']} {task_res['task_id']}",
                    )

    def test_positive_grading_exam1_project1(self) -> None:
        proj = EXAMS[0]["projects"][0]
        work_file = Path(self._tmp.name) / "p1_solved.xlsx"
        shutil.copy2(self.tpl_dir / proj["workbook"], work_file)

        wb = openpyxl.load_workbook(work_file)
        # T2: Tab color Blue & move Summary to index 0
        wb["Summary"].sheet_properties.tabColor = "0070C0"
        wb._sheets.insert(0, wb._sheets.pop(wb._sheets.index(wb["Summary"])))
        # T3: Named range TourPrices -> Tours!$C$2:$C$11
        wb.defined_names.add(DefinedName("TourPrices", attr_text="Tours!$C$2:$C$11"))
        # T5: Landscape + Fit Width 1
        wb["Tours"].page_setup.orientation = "landscape"
        wb["Tours"].sheet_properties.pageSetUpPr.fitToPage = True
        wb["Tours"].page_setup.fitToWidth = 1
        wb.save(work_file)
        wb.close()

        res = grade_project(proj, work_file)
        passed_ids = [t["task_id"] for t in res["tasks"] if t["passed"]]
        self.assertEqual(passed_ids, ["T2", "T3", "T5"])

    def test_positive_grading_properties_comments_freeze_and_clear_formats(self) -> None:
        # Skill Review Project 3: T3 (Status/Category), T4 (delete comments + unhide), T5 (Freeze C3)
        proj = EXAMS[2]["projects"][2]
        work_file = Path(self._tmp.name) / "sr3_solved.xlsx"
        shutil.copy2(self.tpl_dir / proj["workbook"], work_file)

        wb = openpyxl.load_workbook(work_file)
        wb.properties.contentStatus = "Final"
        wb.properties.category = "Finance"
        wb["Audit"]["B2"].comment = None
        wb["Audit"]["C3"].comment = None
        wb["Confidential"].sheet_state = "visible"
        wb["Ledger"].freeze_panes = "C3"
        wb.save(work_file)
        wb.close()

        res = grade_project(proj, work_file)
        passed_ids = [t["task_id"] for t in res["tasks"] if t["passed"]]
        self.assertEqual(passed_ids, ["T3", "T4", "T5"])

    def test_table_name_case_insensitive_and_named_range_hint(self) -> None:
        from openpyxl.worksheet.table import Table

        proj = EXAMS[0]["projects"][1]  # P2 CoffeeOrders
        # 1) Case-insensitive table name should PASS
        wf1 = Path(self._tmp.name) / "p2_case.xlsx"
        shutil.copy2(self.tpl_dir / proj["workbook"], wf1)
        wb = openpyxl.load_workbook(wf1)
        wb["Q1_Sales"].add_table(Table(displayName="coffeeorders", ref="A3:F18"))
        wb.save(wf1)
        wb.close()
        res1 = grade_project(proj, wf1)
        self.assertTrue(res1["tasks"][0]["passed"])

        # 2) Named range instead of table name should FAIL with helpful hint
        wf2 = Path(self._tmp.name) / "p2_hint.xlsx"
        shutil.copy2(self.tpl_dir / proj["workbook"], wf2)
        wb = openpyxl.load_workbook(wf2)
        wb["Q1_Sales"].add_table(Table(displayName="Table1", ref="A3:F18"))
        wb.defined_names.add(DefinedName("CoffeeOrders", attr_text="Q1_Sales!$A$3:$F$18"))
        wb.save(wf2)
        wb.close()
        res2 = grade_project(proj, wf2)
        self.assertFalse(res2["tasks"][0]["passed"])
        self.assertIn("Table Design > Table Name", res2["tasks"][0]["details"][0])

    def test_html_report_export_and_history_persistence(self) -> None:
        exam = EXAMS[2]
        proj_results = [
            grade_project(p, self.tpl_dir / p["workbook"]) for p in exam["projects"]
        ]
        summary = compute_exam_summary(exam, proj_results, elapsed_sec=125, mode="testing")
        self.assertEqual(summary["total_tasks"], 20)
        self.assertEqual(summary["scaled_score"], 0)
        self.assertFalse(summary["passed_exam"])

        rep_dir = Path(self._tmp.name) / "reports"
        html_path = export_html_report(summary, rep_dir)
        save_history(summary, rep_dir, html_path)

        self.assertTrue(html_path.exists())
        content = html_path.read_text(encoding="utf-8")
        self.assertIn("SheetDrill Score Report", content)
        self.assertIn("not affiliated with or endorsed by Microsoft", content)

        hist = json.loads((rep_dir / "history.json").read_text(encoding="utf-8"))
        self.assertEqual(len(hist), 1)
        self.assertEqual(hist[0]["exam_id"], exam["id"])


if __name__ == "__main__":
    unittest.main()
