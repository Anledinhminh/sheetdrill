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
from sheetdrill.grader import (
    compute_exam_summary,
    export_html_report,
    grade_project,
    grade_single_task,
    save_history,
)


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
        sr_exam = next(e for e in EXAMS if e["id"] == "skill_review_traps")
        proj = sr_exam["projects"][2]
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

    def test_openxml_fit_width_default_and_array_formula_and_table_print_area(self) -> None:
        from openpyxl.worksheet.formula import ArrayFormula

        # 1) OpenXML default fitToWidth=None when fitToPage=True + fitToHeight=0 (Excel's exact output)
        proj1 = EXAMS[0]["projects"][0]
        wf1 = Path(self._tmp.name) / "p1_fit_default.xlsx"
        shutil.copy2(self.tpl_dir / proj1["workbook"], wf1)
        wb = openpyxl.load_workbook(wf1)
        wb["Tours"].page_setup.orientation = "landscape"
        wb["Tours"].sheet_properties.pageSetUpPr.fitToPage = True
        wb["Tours"].page_setup.fitToWidth = None
        wb["Tours"].page_setup.fitToHeight = 0
        wb.save(wf1)
        wb.close()
        res1 = grade_project(proj1, wf1)
        self.assertTrue(res1["tasks"][4]["passed"], res1["tasks"][4]["details"])

        # 2) Dynamic array formula (openpyxl ArrayFormula) for SEQUENCE(10)
        proj_e2p1 = EXAMS[1]["projects"][0]
        wf2 = Path(self._tmp.name) / "e2p1_seq.xlsx"
        shutil.copy2(self.tpl_dir / proj_e2p1["workbook"], wf2)
        wb = openpyxl.load_workbook(wf2)
        wb["Rates"]["A2"] = ArrayFormula("A2:A11", "=_xlfn.SEQUENCE(10)")
        wb.save(wf2)
        wb.close()
        # Verify formula extraction recognizes ArrayFormula without failing 'does not contain a formula'
        res2 = grade_project(proj_e2p1, wf2)
        self.assertNotIn("does not contain a formula", res2["tasks"][1]["details"][0])

        # 3) Print Area saved by Excel as CourseList[#All]
        proj6 = EXAMS[0]["projects"][5]
        wf6 = Path(self._tmp.name) / "p6_print_area_table.xlsx"
        shutil.copy2(self.tpl_dir / proj6["workbook"], wf6)
        wb = openpyxl.load_workbook(wf6)
        wb["Courses"].print_title_rows = "1:1"
        wb.defined_names.add(
            DefinedName("_xlnm.Print_Area", attr_text="CourseList[#All]", localSheetId=0)
        )
        wb.save(wf6)
        wb.close()
        res6 = grade_project(proj6, wf6)
        self.assertTrue(res6["tasks"][2]["passed"], res6["tasks"][2]["details"])

    def test_html_report_export_and_history_persistence(self) -> None:
        exam = next(e for e in EXAMS if e["id"] == "skill_review_traps")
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

    def test_root_relative_opc_targets_for_sparklines_and_charts(self) -> None:
        import zipfile
        from sheetdrill.grader import _get_rels_for_part, _get_sheet_xml_map

        buf_path = Path(self._tmp.name) / "root_rel_spark.xlsx"
        shutil.copy2(self.tpl_dir / EXAMS[1]["projects"][2]["workbook"], buf_path)

        # Rewrite workbook.xml.rels to use root-relative '/xl/...' targets and inject sparklines
        spark_xml = (
            '<extLst xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'
            ' xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
            '<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}">'
            '<x14:sparklineGroups>'
            '<x14:sparklineGroup type="column">'
            '<x14:sparklines>'
            '<x14:sparkline><xm:f>Grades!B3:D3</xm:f><xm:sqref>G3:G12</xm:sqref></x14:sparkline>'
            '</x14:sparklines>'
            '</x14:sparklineGroup>'
            '</x14:sparklineGroups>'
            '</ext></extLst>'
        )
        with zipfile.ZipFile(buf_path, "r") as zin:
            items = {n: zin.read(n) for n in zin.namelist()}
        items["xl/_rels/workbook.xml.rels"] = items["xl/_rels/workbook.xml.rels"].replace(
            b'Target="worksheets/sheet1.xml"',
            b'Target="/xl/worksheets/sheet1.xml"',
        )
        items["xl/worksheets/sheet1.xml"] = items["xl/worksheets/sheet1.xml"].replace(
            b"</worksheet>",
            spark_xml.encode("utf-8") + b"</worksheet>",
        )
        items["xl/worksheets/_rels/sheet1.xml.rels"] = (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"'
            b' Target="/xl/drawings/drawing1.xml"/>'
            b"</Relationships>"
        )
        items["xl/drawings/drawing1.xml"] = (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>'
        )
        with zipfile.ZipFile(buf_path, "w") as zout:
            for k, v in items.items():
                zout.writestr(k, v)

        with zipfile.ZipFile(buf_path, "r") as zf:
            smap = _get_sheet_xml_map(zf)
            self.assertEqual(smap["Grades"], "xl/worksheets/sheet1.xml")
            srels = _get_rels_for_part(zf, "xl/worksheets/sheet1.xml")
            self.assertEqual(srels["rId99"], "xl/drawings/drawing1.xml")

        res = grade_single_task(EXAMS[1]["projects"][2], 4, buf_path)
        self.assertTrue(res["passed"], res["details"])

    def test_tab_color_dark_blue_and_aptos_theme_and_rejects_red(self) -> None:
        import zipfile
        from openpyxl.styles.colors import Color

        proj = EXAMS[0]["projects"][0]
        # 1) Standard Dark Blue RGB (002060) passes
        wf_dark = Path(self._tmp.name) / "p1_darkblue.xlsx"
        shutil.copy2(self.tpl_dir / proj["workbook"], wf_dark)
        wb = openpyxl.load_workbook(wf_dark)
        wb["Summary"].sheet_properties.tabColor = "002060"
        wb._sheets.insert(0, wb._sheets.pop(wb._sheets.index(wb["Summary"])))
        wb.save(wf_dark)
        wb.close()
        self.assertTrue(grade_single_task(proj, 1, wf_dark)["passed"])

        # 2) Red RGB (FF0000) fails
        wf_red = Path(self._tmp.name) / "p1_red.xlsx"
        shutil.copy2(self.tpl_dir / proj["workbook"], wf_red)
        wb = openpyxl.load_workbook(wf_red)
        wb["Summary"].sheet_properties.tabColor = "FF0000"
        wb._sheets.insert(0, wb._sheets.pop(wb._sheets.index(wb["Summary"])))
        wb.save(wf_red)
        wb.close()
        self.assertFalse(grade_single_task(proj, 1, wf_red)["passed"])

        # 3) Excel 365 Aptos theme index 7 (#0F9ED5) resolved via theme1.xml passes
        wf_aptos = Path(self._tmp.name) / "p1_aptos_theme.xlsx"
        shutil.copy2(self.tpl_dir / proj["workbook"], wf_aptos)
        wb = openpyxl.load_workbook(wf_aptos)
        wb["Summary"].sheet_properties.tabColor = Color(theme=7)
        wb._sheets.insert(0, wb._sheets.pop(wb._sheets.index(wb["Summary"])))
        wb.save(wf_aptos)
        wb.close()
        with zipfile.ZipFile(wf_aptos, "r") as zin:
            items = {n: zin.read(n) for n in zin.namelist()}
        items["xl/theme/theme1.xml"] = (
            b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            b'<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">'
            b'<a:themeElements><a:clrScheme name="Office">'
            b'<a:dk1><a:srgbClr val="000000"/></a:dk1>'
            b'<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
            b'<a:dk2><a:srgbClr val="0E2841"/></a:dk2>'
            b'<a:lt2><a:srgbClr val="E8E8E8"/></a:lt2>'
            b'<a:accent1><a:srgbClr val="156082"/></a:accent1>'
            b'<a:accent2><a:srgbClr val="E97132"/></a:accent2>'
            b'<a:accent3><a:srgbClr val="196B24"/></a:accent3>'
            b'<a:accent4><a:srgbClr val="0F9ED5"/></a:accent4>'
            b'<a:accent5><a:srgbClr val="A02B93"/></a:accent5>'
            b'<a:accent6><a:srgbClr val="4EA72E"/></a:accent6>'
            b'<a:hlink><a:srgbClr val="467886"/></a:hlink>'
            b'<a:folHlink><a:srgbClr val="96607D"/></a:folHlink>'
            b'</a:clrScheme></a:themeElements></a:theme>'
        )
        with zipfile.ZipFile(wf_aptos, "w") as zout:
            for k, v in items.items():
                zout.writestr(k, v)
        self.assertTrue(grade_single_task(proj, 1, wf_aptos)["passed"])

    def test_x14_conditional_formatting_and_partial_clear_rejection(self) -> None:
        import zipfile
        from openpyxl.formatting.rule import CellIsRule
        from openpyxl.styles import PatternFill

        # 1) x14:conditionalFormatting DataBar with split sqref E3:E6 E7:E12 passes
        proj_e2p3 = EXAMS[1]["projects"][2]
        wf_cf = Path(self._tmp.name) / "e2p3_x14_databar.xlsx"
        shutil.copy2(self.tpl_dir / proj_e2p3["workbook"], wf_cf)
        x14_block = (
            '<extLst xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"'
            ' xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
            '<ext uri="{78C0D931-6438-402c-BBB9-F0230156D876}">'
            '<x14:conditionalFormattings>'
            '<x14:conditionalFormatting>'
            '<x14:cfRule type="dataBar" id="{11111111-1111-1111-1111-111111111111}">'
            '<x14:dataBar minLength="0" maxLength="100" gradient="1"/>'
            '</x14:cfRule>'
            '<xm:sqref>E3:E6 E7:E12</xm:sqref>'
            '</x14:conditionalFormatting>'
            '</x14:conditionalFormattings>'
            '</ext></extLst>'
        )
        with zipfile.ZipFile(wf_cf, "r") as zin:
            items = {n: zin.read(n) for n in zin.namelist()}
        items["xl/worksheets/sheet1.xml"] = items["xl/worksheets/sheet1.xml"].replace(
            b"</worksheet>",
            x14_block.encode("utf-8") + b"</worksheet>",
        )
        with zipfile.ZipFile(wf_cf, "w") as zout:
            for k, v in items.items():
                zout.writestr(k, v)
        self.assertTrue(grade_single_task(proj_e2p3, 1, wf_cf)["passed"])

        # 2) Partial clearing (leaving C6:C13) must FAIL no_conditional_formatting on C2:C13
        proj_e1p7 = EXAMS[0]["projects"][6]
        wf_part = Path(self._tmp.name) / "e1p7_partial_cf.xlsx"
        shutil.copy2(self.tpl_dir / proj_e1p7["workbook"], wf_part)
        wb = openpyxl.load_workbook(wf_part)
        wb["Monthly"].conditional_formatting._cf_rules.clear()
        wb["Monthly"].conditional_formatting.add(
            "C6:C13",
            CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor="FFC7CE")),
        )
        wb.save(wf_part)
        wb.close()
        self.assertFalse(grade_single_task(proj_e1p7, 3, wf_part)["passed"])

    def test_filter_active_exclusive_match_and_rejects_multi_select(self) -> None:
        import zipfile

        proj = EXAMS[1]["projects"][1]  # e2_p2: GuestBookings filtered to Suite only
        wf_multi = Path(self._tmp.name) / "e2p2_multi_filter.xlsx"
        shutil.copy2(self.tpl_dir / proj["workbook"], wf_multi)
        wb = openpyxl.load_workbook(wf_multi)
        from openpyxl.worksheet.table import Table
        wb["Bookings"].add_table(Table(displayName="GuestBookings", ref="A1:G16"))
        wb.save(wf_multi)
        wb.close()

        with zipfile.ZipFile(wf_multi, "r") as zin:
            items = {n: zin.read(n) for n in zin.namelist()}

        # Multi-select (Suite + Deluxe) must FAIL
        multi_af = (
            b'<autoFilter ref="A1:G16">'
            b'<filterColumn colId="2"><filters>'
            b'<filter val="Suite"/><filter val="Deluxe"/>'
            b'</filters></filterColumn></autoFilter>'
        )
        tbl_xml = items["xl/tables/table1.xml"]
        if b"<autoFilter" in tbl_xml:
            import re as _re
            tbl_xml = _re.sub(rb"<autoFilter[^>]*/>", multi_af, tbl_xml)
        else:
            tbl_xml = tbl_xml.replace(b"</table>", multi_af + b"</table>")
        items["xl/tables/table1.xml"] = tbl_xml
        with zipfile.ZipFile(wf_multi, "w") as zout:
            for k, v in items.items():
                zout.writestr(k, v)
        self.assertFalse(grade_single_task(proj, 1, wf_multi)["passed"])

        # Exclusive Suite must PASS
        wf_one = Path(self._tmp.name) / "e2p2_one_filter.xlsx"
        items["xl/tables/table1.xml"] = items["xl/tables/table1.xml"].replace(
            b'<filter val="Suite"/><filter val="Deluxe"/>',
            b'<filter val="Suite"/>',
        )
        with zipfile.ZipFile(wf_one, "w") as zout:
            for k, v in items.items():
                zout.writestr(k, v)
        self.assertTrue(grade_single_task(proj, 1, wf_one)["passed"])

    def test_exam3_new_check_types_and_domain_history(self) -> None:
        from openpyxl.styles import Alignment, Font, PatternFill

        exam3 = next(e for e in EXAMS if e["id"] == "practice_exam_3")
        # 1) P1: no_hyperlink, col_width, header_check, sheet_view(show_formulas)
        p1 = exam3["projects"][0]
        wf1 = Path(self._tmp.name) / "e3_p1_solved.xlsx"
        shutil.copy2(self.tpl_dir / p1["workbook"], wf1)
        wb = openpyxl.load_workbook(wf1)
        wb["Contacts"]["B3"].hyperlink = None
        wb["Staff"].column_dimensions["D"].width = 24.0
        wb["Staff"].oddHeader.left.text = "&F"
        wb["Staff"].oddHeader.right.text = "&D"
        wb["Staff"].views.sheetView[0].showFormulas = True
        wb.save(wf1)
        wb.close()
        res1 = grade_project(p1, wf1)
        self.assertEqual([t["task_id"] for t in res1["tasks"] if t["passed"]], ["T2", "T3", "T4", "T5"])

        # 2) P4: unmerged_and_indent, accounting_2, date_short, Landscape grouping
        p4 = exam3["projects"][3]
        wf4 = Path(self._tmp.name) / "e3_p4_solved.xlsx"
        shutil.copy2(self.tpl_dir / p4["workbook"], wf4)
        wb = openpyxl.load_workbook(wf4)
        wb["Q1_Budget"].unmerge_cells("A1:E1")
        for r in range(3, 9):
            wb["Q1_Budget"][f"A{r}"].alignment = Alignment(indent=2)
            wb["Q1_Budget"][f"C{r}"].number_format = '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'
            wb["Q1_Budget"][f"B{r}"].number_format = "m/d/yyyy"
        wb["Q2_Draft"].page_setup.orientation = "landscape"
        wb["Q3_Draft"].page_setup.orientation = "landscape"
        wb.save(wf4)
        wb.close()
        res4 = grade_project(p4, wf4)
        self.assertEqual([t["task_id"] for t in res4["tasks"] if t["passed"]], ["T1", "T2", "T3", "T5"])

        # 3) P3 T5: cell_format_match
        p3 = exam3["projects"][2]
        wf3 = Path(self._tmp.name) / "e3_p3_fmt.xlsx"
        shutil.copy2(self.tpl_dir / p3["workbook"], wf3)
        wb = openpyxl.load_workbook(wf3)
        wb["Summary"]["D1"].font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        wb["Summary"]["D1"].fill = PatternFill("solid", fgColor="1F4E78")
        wb.save(wf3)
        wb.close()
        self.assertTrue(grade_single_task(p3, 4, wf3)["passed"])

    def test_exam4_new_check_types_and_open_xml_extensions(self) -> None:
        from openpyxl.styles import Alignment

        exam4 = next(e for e in EXAMS if e["id"] == "practice_exam_4")
        # 1) P1: sheet_absent, sheet_exists, print_headings, print_title_cols, pageLayout+zoom, mailto
        p1 = exam4["projects"][0]
        wf1 = Path(self._tmp.name) / "e4_p1_solved.xlsx"
        shutil.copy2(self.tpl_dir / p1["workbook"], wf1)
        wb = openpyxl.load_workbook(wf1)
        wb.remove(wb["TempNotes"])
        wb["SheetOld"].title = "ArchiveLog"
        wb["Inventory"].print_options.headings = True
        wb["Inventory"].print_title_cols = "A:A"
        wb["Inventory"].views.sheetView[0].view = "pageLayout"
        wb["Inventory"].views.sheetView[0].zoomScale = 85
        wb["Summary"]["B3"].hyperlink = "mailto:ops@northport.example"
        wb.save(wf1)
        wb.close()
        res1 = grade_project(p1, wf1)
        self.assertEqual([t["task_id"] for t in res1["tasks"] if t["passed"]], ["T2", "T3", "T4", "T5"])

        # 2) P2: custom_contains, cell_align_and_style
        p2 = exam4["projects"][1]
        wf2 = Path(self._tmp.name) / "e4_p2_solved.xlsx"
        shutil.copy2(self.tpl_dir / p2["workbook"], wf2)
        wb = openpyxl.load_workbook(wf2)
        for r in range(2, 12):
            wb["Patients"][f"A{r}"].number_format = "00000"
        for col in ("A", "B", "C", "D", "E", "F"):
            wb["Patients"][f"{col}1"].style = "Accent1"
            wb["Patients"][f"{col}1"].alignment = Alignment(horizontal="center", vertical="center")
        wb.save(wf2)
        wb.close()
        res2 = grade_project(p2, wf2)
        self.assertEqual([t["task_id"] for t in res2["tasks"] if t["passed"]], ["T1", "T2"])

        # 3) P7: Good style + shrink_to_fit + Notes last + description
        p7 = exam4["projects"][6]
        wf7 = Path(self._tmp.name) / "e4_p7_solved.xlsx"
        shutil.copy2(self.tpl_dir / p7["workbook"], wf7)
        wb = openpyxl.load_workbook(wf7)
        wb["Executive"]["B2"].style = "Good"
        wb["Executive"]["A4"].alignment = Alignment(shrink_to_fit=True)
        wb["Executive"]["B4"].alignment = Alignment(shrink_to_fit=True)
        wb.create_sheet("Notes")
        wb.properties.description = "Q4 Executive Review"
        wb.save(wf7)
        wb.close()
        res7 = grade_project(p7, wf7)
        self.assertEqual([t["task_id"] for t in res7["tasks"] if t["passed"]], ["T4", "T5"])


if __name__ == "__main__":
    unittest.main()
