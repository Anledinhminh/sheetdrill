"""
Automated Live-Excel 90-Task Round-Trip Verification Test.

Drives a real headless Microsoft Excel 365 desktop instance via Windows COM (win32com),
programmatically solves every single task across all 18 projects (90 tasks total),
saves each workbook through real Excel, and asserts 90/90 tasks PASS in grader.py.

Opt-in via environment variable so cross-platform CI (ubuntu-latest / Excel-less runners)
skips safely:
    SHEETDRILL_LIVE_EXCEL=1 PYTHONPATH=src python -m unittest tests/test_live_excel_roundtrip.py -v
"""

from __future__ import annotations

import os
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from sheetdrill.catalog import EXAMS
from sheetdrill.generator import generate_all
from sheetdrill.grader import grade_project

RUN_LIVE = sys.platform == "win32" and os.environ.get("SHEETDRILL_LIVE_EXCEL") == "1"


def _import_delimited_file(ws, src_path: Path, comma: bool = False, tab: bool = False) -> None:
    qt = ws.QueryTables.Add(Connection=f"TEXT;{src_path}", Destination=ws.Range("A1"))
    qt.TextFileParseType = 1  # xlDelimited
    qt.TextFileCommaDelimiter = comma
    qt.TextFileTabDelimiter = tab
    qt.Refresh(BackgroundQuery=False)
    qt.Delete()


def _solve_e1_p1(app, wb, proj_dir: Path) -> None:
    # T1: Import P1_NewBookings.csv starting at Imported!A1
    _import_delimited_file(wb.Sheets("Imported"), proj_dir / "P1_NewBookings.csv", comma=True)
    # T2: Tab color Blue & move Summary to first position
    ws_sum = wb.Sheets("Summary")
    ws_sum.Tab.Color = 0xC07000  # RGB #0070C0 in Win32 COLORREF (0xBBGGRR)
    ws_sum.Move(Before=wb.Sheets(1))
    # T3: Named range TourPrices -> Tours!C2:C11
    wb.Names.Add("TourPrices", "=Tours!$C$2:$C$11")
    # T4: Summary!B4 = AVERAGE(TourPrices)
    ws_sum.Range("B4").Formula = "=AVERAGE(TourPrices)"
    # T5: Tours Landscape + Fit Width 1 page
    ps = wb.Sheets("Tours").PageSetup
    ps.Orientation = 2  # xlLandscape
    ps.Zoom = False
    ps.FitToPagesWide = 1
    ps.FitToPagesTall = False


def _solve_e1_p2(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Q1_Sales")
    # T1: Convert A3:F18 to Table named CoffeeOrders
    lo = ws.ListObjects.Add(1, ws.Range("A3:F18"), None, 1)  # xlSrcRange=1, xlYes=1
    lo.Name = "CoffeeOrders"
    # T2: Apply TableStyleMedium9 and First Column
    lo.TableStyle = "TableStyleMedium9"
    lo.ShowTableStyleFirstColumn = True
    # T3: Enable Total Row with SUM in Revenue (F19)
    lo.ShowTotals = True
    lo.ListColumns("Revenue").TotalsCalculation = 1  # xlTotalsCalculationSum = 1
    # T4: KPIs!B3 SUMIFS
    ws_k = wb.Sheets("KPIs")
    ws_k.Range("B3").Formula = '=SUMIFS(Q1_Sales!F4:F18,Q1_Sales!B4:B18,"West",Q1_Sales!C4:C18,"Dark")'
    # T5: Clustered Column chart on KPIs from A7:B11
    co = ws_k.ChartObjects().Add(200, 50, 400, 260)
    ch = co.Chart
    ch.ChartType = 51  # xlColumnClustered
    ch.SetSourceData(ws_k.Range("A7:B11"))
    ch.HasTitle = True
    ch.ChartTitle.Text = "Regional Revenue"
    ch.ApplyDataLabels()


def _solve_e1_p3(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Stock")
    # T1: Line Sparklines in G2:G9 from C2:F9 with High Point
    sg = ws.Range("G2:G9").SparklineGroups.Add(1, "C2:F9")  # xlSparkLine
    sg.Points.Highpoint.Visible = True
    # T2: Highlight Cells > 500 on H2:H9
    fc = ws.Range("H2:H9").FormatConditions.Add(1, 5, "500")  # xlCellValue, xlGreater
    fc.Interior.Color = 0xCEEFC6
    # T3: IF formula in I2:I9
    ws.Range("I2:I9").Formula = '=IF(H2<100,"Reorder","OK")'
    # T4: Remove duplicates on SupplierTbl based on SupplierID (col 1)
    wb.Sheets("Suppliers").ListObjects("SupplierTbl").Range.RemoveDuplicates(Columns=(1,), Header=1)
    # T5: Title & Subject properties
    wb.BuiltinDocumentProperties("Title").Value = "MetroTech Annual Inventory"
    wb.BuiltinDocumentProperties("Subject").Value = "Operations"


def _solve_e1_p4(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Members")
    # T1: CONCAT in D2:D11
    ws.Range("D2:D11").Formula2 = '=CONCAT(B2," ",C2)'
    # T2: UPPER(LEFT(A2,3)) in E2:E11
    ws.Range("E2:E11").Formula = "=UPPER(LEFT(A2,3))"
    # T3: Heading 1 style + Wrap Text on A1:G1
    ws.Range("A1:G1").Style = "Heading 1"
    ws.Range("A1:G1").WrapText = True
    # T4: Freeze Row 1
    ws.Activate()
    app.ActiveWindow.SplitRow = 1
    app.ActiveWindow.FreezePanes = True
    # T5: Hyperlink on Overview!B2
    ws_ov = wb.Sheets("Overview")
    ws_ov.Hyperlinks.Add(Anchor=ws_ov.Range("B2"), Address="https://www.apexfitness.example")


def _solve_e1_p5(app, wb, _proj_dir: Path) -> None:
    # T1: Copy Rates!A2:E2 transposed to Estimates!A2:A6
    wb.Sheets("Rates").Range("A2:E2").Copy()
    wb.Sheets("Estimates").Range("A2").PasteSpecial(-4104, -4142, False, True)
    app.CutCopyMode = False
    # T2: Projects!E2:E11 = C2*D2*$H$2
    ws_p = wb.Sheets("Projects")
    ws_p.Range("E2:E11").Formula = "=C2*D2*$H$2"
    # T3: H5 COUNTIF Completed
    ws_p.Range("H5").Formula = '=COUNTIF(F2:F11,"Completed")'
    # T4: H6 COUNTBLANK Notes
    ws_p.Range("H6").Formula = "=COUNTBLANK(G2:G11)"
    # T5: Move chart to Chart Sheet ProjectChart
    ws_p.ChartObjects(1).Chart.Location(Where=1, Name="ProjectChart")


def _solve_e1_p6(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Courses")
    # T1: Sort CourseList by Department (A-Z), then Credits (Largest to Smallest)
    lo = ws.ListObjects("CourseList")
    lo.Sort.SortFields.Clear()
    lo.Sort.SortFields.Add(ws.Range("C2:C13"), 0, 1)
    lo.Sort.SortFields.Add(ws.Range("D2:D13"), 0, 2)
    lo.Sort.Header = 1
    lo.Sort.Apply()
    # T2: Convert OldCourses to range
    wb.Sheets("Archive").ListObjects("OldCourses").Unlist()
    # T3: Print Area A1:E13 and Print Title Rows 1:1
    ws.PageSetup.PrintArea = "$A$1:$E$13"
    ws.PageSetup.PrintTitleRows = "$1:$1"
    # T4: Clear Formats on G2:G5
    ws.Range("G2:G5").ClearFormats()
    # T5: Unhide EnrollmentStats
    wb.Sheets("EnrollmentStats").Visible = -1


def _solve_e1_p7(app, wb, _proj_dir: Path) -> None:
    ws_d = wb.Sheets("Dashboard")
    ws_m = wb.Sheets("Monthly")
    # T1: MAX & MIN
    ws_d.Range("B2").Formula = "=MAX(Monthly!B2:B13)"
    ws_d.Range("B3").Formula = "=MIN(Monthly!B2:B13)"
    # T2: Currency 0 decimals on Monthly!B2:B13
    ws_m.Range("B2:B13").NumberFormat = "$#,##0"
    # T3: Legend bottom + Alt Text
    co = ws_d.ChartObjects(1)
    ch = co.Chart
    ch.HasLegend = True
    ch.Legend.Position = -4107  # xlLegendPositionBottom
    co.ShapeRange.AlternativeText = "Monthly retail sales trend for 2026"
    # T4: Clear CF on Monthly!C2:C13
    ws_m.Range("C2:C13").FormatConditions.Delete()
    # T5: Delete all comments on Dashboard
    for c in list(ws_d.Comments):
        c.Delete()


def _solve_e2_p1(app, wb, proj_dir: Path) -> None:
    # T1: Import P1_Shipments.txt (tab-delimited) into RawImport!A1
    _import_delimited_file(wb.Sheets("RawImport"), proj_dir / "P1_Shipments.txt", tab=True)
    # T2: SEQUENCE(10) in Rates!A2
    wb.Sheets("Rates").Range("A2").Formula2 = "=SEQUENCE(10)"
    # T3: COUNTA in Summary!C2
    wb.Sheets("Summary").Range("C2").Formula = "=COUNTA(Dispatch!A2:A16)"
    # T4: Print Gridlines and Center Horizontally on Dispatch
    ps = wb.Sheets("Dispatch").PageSetup
    ps.PrintGridlines = True
    ps.CenterHorizontally = True
    # T5: Copy Summary to end as Summary_Backup
    wb.Sheets("Summary").Copy(None, wb.Sheets(wb.Sheets.Count))
    wb.Sheets(wb.Sheets.Count).Name = "Summary_Backup"


def _solve_e2_p2(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Bookings")
    # T1: Table GuestBookings with TableStyleMedium2
    lo = ws.ListObjects.Add(1, ws.Range("A1:G16"), None, 1)
    lo.Name = "GuestBookings"
    lo.TableStyle = "TableStyleMedium2"
    # T2: Filter RoomType = 'Suite'
    lo.Range.AutoFilter(Field=3, Criteria1="Suite")
    # T3 & T4: AVERAGEIF & SUMIF on Metrics
    ws_m = wb.Sheets("Metrics")
    ws_m.Range("B2").Formula = '=AVERAGEIF(Bookings!C2:C16,"Deluxe",Bookings!E2:E16)'
    ws_m.Range("B3").Formula = '=SUMIF(Bookings!D2:D16,">3",Bookings!G2:G16)'
    # T5: 2-D Pie chart from A6:B9 with Data Labels
    co = ws_m.ChartObjects().Add(200, 50, 380, 260)
    ch = co.Chart
    ch.ChartType = 5  # xlPie
    ch.SetSourceData(ws_m.Range("A6:B9"))
    ch.HasTitle = True
    ch.ChartTitle.Text = "Bookings by Room Type"
    ch.ApplyDataLabels()


def _solve_e2_p3(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Grades")
    # T1: Merge & Center A1:G1 and Row 1 height = 30
    ws.Range("A1:G1").Merge()
    ws.Range("A1:G1").HorizontalAlignment = -4108
    ws.Rows(1).RowHeight = 30
    # T2: Data Bars on E3:E12
    ws.Range("E3:E12").FormatConditions.AddDatabar()
    # T3: IF Pass/Retake in F3:F12
    ws.Range("F3:F12").Formula = '=IF(E3>=70,"Pass","Retake")'
    # T4: AVERAGE & COUNTIF in B14 & B15
    ws.Range("B14").Formula = "=AVERAGE(E3:E12)"
    ws.Range("B15").Formula = '=COUNTIF(E3:E12,">=85")'
    # T5: Column Sparklines in G3:G12 from B3:D12
    ws.Range("G3:G12").SparklineGroups.Add(2, "B3:D12")  # xlSparkColumn


def _solve_e2_p4(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Products")
    # T1-T3: RIGHT, MID, LEN
    ws.Range("E2:E11").Formula = "=RIGHT(A2,4)"
    ws.Range("F2:F11").Formula = "=MID(A2,5,3)"
    ws.Range("G2:G11").Formula = "=LEN(B2)"
    # T4: Percentage 1 decimal on D2:D11
    ws.Range("D2:D11").NumberFormatLocal = f"0{app.DecimalSeparator}0%"
    # T5: Internal hyperlink Cover!B4 -> Products!A1
    ws_cov = wb.Sheets("Cover")
    ws_cov.Hyperlinks.Add(Anchor=ws_cov.Range("B4"), Address="", SubAddress="Products!A1")


def _solve_e2_p5(app, wb, _proj_dir: Path) -> None:
    # T1: Insert 2 blank rows above Row 4 on Menu
    wb.Sheets("Menu").Rows("4:5").Insert(Shift=-4121)
    # T2: Paste Values D2:D9 -> F2:F9 on Orders
    ws_o = wb.Sheets("Orders")
    ws_o.Range("D2:D9").Copy()
    ws_o.Range("F2").PasteSpecial(Paste=-4163)  # xlPasteValues
    app.CutCopyMode = False
    # T3: TEXTJOIN in E2:E9
    ws_o.Range("E2:E9").Formula2 = '=TEXTJOIN(", ",TRUE,B2,C2)'
    # T4: Total Row on CateringOrders with AVERAGE in D10
    lo = ws_o.ListObjects("CateringOrders")
    lo.ShowTotals = True
    lo.ListColumns(4).TotalsCalculation = 2  # xlTotalsCalculationAverage = 2
    # T5: Summary chart -> Line, title, Alt Text
    ws_s = wb.Sheets("Summary")
    co = ws_s.ChartObjects(1)
    ch = co.Chart
    ch.ChartType = 4  # xlLine
    ch.HasTitle = True
    ch.ChartTitle.Text = "Quarterly Catering Sales"
    co.ShapeRange.AlternativeText = "Quarterly catering revenue line chart"


def _solve_e2_p6(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Sites")
    # T1: Custom footer &P center, &A right
    ws.PageSetup.CenterFooter = "&P"
    ws.PageSetup.RightFooter = "&A"
    # T2: Freeze Row 1 and Col A (B2)
    ws.Activate()
    ws.Range("B2").Select()
    app.ActiveWindow.FreezePanes = True
    # T3: Rotate A1:F1 45 deg
    ws.Range("A1:F1").Orientation = 45
    # T4: SUMIFS in H2
    ws.Range("H2").Formula = '=SUMIFS(D2:D13,B2:B13,"CA",E2:E13,"Active")'
    # T5: Remove Document Properties and Personal Information
    wb.RemoveDocumentInformation(8)


def _solve_e2_p7(app, wb, _proj_dir: Path) -> None:
    # T1: Named range AnnualMileage + Report!B2 = SUM(AnnualMileage)
    wb.Names.Add("AnnualMileage", "=Fleet!$D$2:$D$11")
    wb.Sheets("Report").Range("B2").Formula = "=SUM(AnnualMileage)"
    # T2 & T3: LOWER & IF with $J$2
    ws_f = wb.Sheets("Fleet")
    ws_f.Range("F2:F11").Formula = "=LOWER(E2)"
    ws_f.Range("G2:G11").Formula = '=IF(D2>$J$2,"Over","Within")'
    # T4: Clustered Bar chart on Report from A5:B9
    ws_r = wb.Sheets("Report")
    co = ws_r.ChartObjects().Add(200, 50, 380, 260)
    ch = co.Chart
    ch.ChartType = 57  # xlBarClustered
    ch.SetSourceData(ws_r.Range("A5:B9"))
    ch.HasTitle = True
    ch.ChartTitle.Text = "Average Maintenance Cost"
    ch.HasLegend = True
    ch.Legend.Position = -4152  # xlLegendPositionRight
    # T5: Hide InternalNotes
    wb.Sheets("InternalNotes").Visible = 0


def _solve_sr_p1(app, wb, _proj_dir: Path) -> None:
    # T1: RANDBETWEEN(100,500)
    wb.Sheets("RandomIDs").Range("A2:A11").Formula = "=RANDBETWEEN(100,500)"
    # T2: UNIQUE
    ws_d = wb.Sheets("Departments")
    ws_d.Range("E2").Formula2 = "=UNIQUE(B2:B13)"
    # T3: COUNTIFS
    ws_d.Range("H2").Formula = '=COUNTIFS(C2:C13,"North",D2:D13,">=500")'
    # T4: Mixed reference matrix
    wb.Sheets("Matrix").Range("B2:E5").Formula = "=$A2*B$1"
    # T5: TEXTJOIN ignoring blanks
    wb.Sheets("Codes").Range("E2:E6").Formula2 = '=TEXTJOIN("-",TRUE,A2:C2)'


def _solve_sr_p2(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Q4")
    # T1: Convert A4:E13 to SalesQ4
    lo = ws.ListObjects.Add(1, ws.Range("A4:E13"), None, 1)
    lo.Name = "SalesQ4"
    # T2: Total Row AVERAGE in E14
    lo.ShowTotals = True
    lo.ListColumns(5).TotalsCalculation = 2  # xlTotalsCalculationAverage = 2
    # T3: Dedupe OrderLog on OrderID + Region (cols 1, 2)
    wb.Sheets("Dedupe").ListObjects("OrderLog").Range.RemoveDuplicates(Columns=(1, 2), Header=1)
    # T4: Sort SalesQ4 by Region A-Z, Amount Largest to Smallest
    lo.Sort.SortFields.Clear()
    lo.Sort.SortFields.Add(ws.Range("B5:B13"), 0, 1)
    lo.Sort.SortFields.Add(ws.Range("E5:E13"), 0, 2)
    lo.Sort.Header = 1
    lo.Sort.Apply()
    # T5: Convert OldTable to range
    wb.Sheets("LegacyData").ListObjects("OldTable").Unlist()


def _solve_sr_p3(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Ledger")
    # T1: Print Area + 2-row Print Titles
    ws.PageSetup.PrintArea = "$A$1:$F$18"
    ws.PageSetup.PrintTitleRows = "$1:$2"
    # T2: Fit Width = 1, Height = Automatic
    ws.PageSetup.Zoom = False
    ws.PageSetup.FitToPagesWide = 1
    ws.PageSetup.FitToPagesTall = False
    # T3: Content status = Final, Category = Finance
    wb.BuiltinDocumentProperties("Content status").Value = "Final"
    wb.BuiltinDocumentProperties("Category").Value = "Finance"
    # T4: Delete comments on Audit & unhide Confidential
    ws_a = wb.Sheets("Audit")
    for c in list(ws_a.Comments):
        c.Delete()
    wb.Sheets("Confidential").Visible = -1
    # T5: Freeze C3 (first 2 rows + first 2 cols)
    ws.Activate()
    ws.Range("C3").Select()
    app.ActiveWindow.FreezePanes = True


def _solve_sr_p4(app, wb, _proj_dir: Path) -> None:
    ws_r = wb.Sheets("Revenue")
    # T1 & T2: Non-adjacent chart A1:A7,D1:D7 -> move to RevenueChart + Alt Text
    co = ws_r.ChartObjects().Add(200, 50, 420, 280)
    ch = co.Chart
    ch.ChartType = 51
    ch.SetSourceData(app.Union(ws_r.Range("A1:A7"), ws_r.Range("D1:D7")))
    ch.HasTitle = True
    ch.ChartTitle.Text = "Branch Net Profit"
    co.ShapeRange.AlternativeText = "Annual revenue comparison"
    ch.Location(Where=1, Name="RevenueChart")
    # T3: Above Average CF on Metrics!B2:B11
    ws_m = wb.Sheets("Metrics")
    ws_m.Range("B2:B11").FormatConditions.AddAboveAverage()
    # T4: Win/Loss Sparklines in Variance!E2:E9 with Negative Points
    ws_v = wb.Sheets("Variance")
    ws_v.Activate()
    sg = ws_v.Range("E2:E9").SparklineGroups.Add(3, "B2:D9")  # xlSparkColumnStacked100 = 3
    sg.Points.Negative.Visible = True
    # T5: Clear Formats on Metrics!A13:D13
    ws_m.Range("A13:D13").ClearFormats()


SOLVERS = {
    "e1_p1": _solve_e1_p1,
    "e1_p2": _solve_e1_p2,
    "e1_p3": _solve_e1_p3,
    "e1_p4": _solve_e1_p4,
    "e1_p5": _solve_e1_p5,
    "e1_p6": _solve_e1_p6,
    "e1_p7": _solve_e1_p7,
    "e2_p1": _solve_e2_p1,
    "e2_p2": _solve_e2_p2,
    "e2_p3": _solve_e2_p3,
    "e2_p4": _solve_e2_p4,
    "e2_p5": _solve_e2_p5,
    "e2_p6": _solve_e2_p6,
    "e2_p7": _solve_e2_p7,
    "sr_p1": _solve_sr_p1,
    "sr_p2": _solve_sr_p2,
    "sr_p3": _solve_sr_p3,
    "sr_p4": _solve_sr_p4,
}


@unittest.skipUnless(
    RUN_LIVE,
    "Set SHEETDRILL_LIVE_EXCEL=1 on Windows with Microsoft Excel installed to run live COM round-trip.",
)
class TestLiveExcelRoundTrip(unittest.TestCase):
    def test_all_90_tasks_pass_through_real_excel_365(self) -> None:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        app = win32com.client.DispatchEx("Excel.Application")
        app.Visible = False
        app.DisplayAlerts = False
        app.ScreenUpdating = False

        tmp_dir = tempfile.TemporaryDirectory()
        try:
            root = Path(tmp_dir.name)
            tpl_dir = generate_all(root / "templates")
            work_root = root / "work"
            work_root.mkdir(parents=True, exist_ok=True)

            total_passed = 0
            total_tasks = 0
            failures = []

            for exam in EXAMS:
                exam_dir = work_root / exam["id"]
                exam_dir.mkdir(parents=True, exist_ok=True)
                for proj in exam["projects"]:
                    for rel in [proj["workbook"]] + list(proj.get("extra_files", [])):
                        shutil.copy2(tpl_dir / rel, exam_dir / Path(rel).name)

                    wb_path = exam_dir / Path(proj["workbook"]).name
                    wb = app.Workbooks.Open(str(wb_path.resolve()))
                    try:
                        SOLVERS[proj["id"]](app, wb, exam_dir)
                        app.CalculateFull()
                        wb.Save()
                    finally:
                        wb.Close(SaveChanges=False)

                    res = grade_project(proj, wb_path)
                    for task_res in res["tasks"]:
                        total_tasks += 1
                        if task_res["passed"]:
                            total_passed += 1
                        else:
                            failures.append(
                                f"{proj['id']} {task_res['task_id']}: {task_res['details']}"
                            )

            self.assertEqual(total_tasks, 90)
            self.assertEqual(
                total_passed,
                90,
                "Live Excel round-trip failures:\n" + "\n".join(failures),
            )
        finally:
            try:
                app.Quit()
            except Exception:
                pass
            tmp_dir.cleanup()


if __name__ == "__main__":
    unittest.main()
