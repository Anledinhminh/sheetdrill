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


def _solve_e3_p1(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Staff")
    # T1: PROPER(TRIM(B2))
    ws.Range("D2:D9").Formula = "=PROPER(TRIM(B2))"
    # T2: Remove hyperlink on Contacts!B3 keeping text
    wb.Sheets("Contacts").Range("B3").Hyperlinks.Delete()
    # T3: Set Column D width to 24
    ws.Columns("D").ColumnWidth = 24
    # T4: Header left &F, right &D
    ws.PageSetup.LeftHeader = "&F"
    ws.PageSetup.RightHeader = "&D"
    # T5: Enable Show Formulas
    ws.Activate()
    app.ActiveWindow.DisplayFormulas = True


def _solve_e3_p2(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Plans")
    lo = ws.ListObjects("PlanTbl")
    # T1: Banded Columns & Last Column on; Banded Rows & Filter Button off
    lo.ShowTableStyleColumnStripes = True
    lo.ShowTableStyleLastColumn = True
    lo.ShowTableStyleRowStripes = False
    lo.ShowAutoFilterDropDown = False
    # T2: Add AnnualValue column in F1 with structured ref formula
    ws.Range("F1").Value = "AnnualValue"
    lo.Resize(ws.Range("A1:F11"))
    ws.Range("F2:F11").Formula = "=[@Seats]*[@MonthlyFee]*12"
    # T3: Total Row with COUNT in B12 and MAX in F12
    lo.ShowTotals = True
    lo.ListColumns(2).TotalsCalculation = 3  # xlTotalsCalculationCount
    lo.ListColumns(6).TotalsCalculation = 6  # xlTotalsCalculationMax
    # T4: Filter ActiveAccounts Seats > 100
    lo_act = wb.Sheets("ActiveAccounts").ListObjects("AcctTbl")
    lo_act.Range.AutoFilter(3, ">100")
    # T5: Summary!B2 = SUM(PlanTbl[Seats])
    wb.Sheets("Summary").Range("B2").Formula = "=SUM(PlanTbl[Seats])"


def _solve_e3_p3(app, wb, _proj_dir: Path) -> None:
    ws_s = wb.Sheets("Summary")
    ws_e = wb.Sheets("Employees")
    # T1: COUNT numeric scores
    ws_s.Range("B2").Formula = "=COUNT(Employees!C2:C13)"
    # T2: AVERAGEIFS
    ws_s.Range("B3").Formula = '=AVERAGEIFS(Employees!D2:D13,Employees!B2:B13,"Engineering",Employees!E2:E13,"Yes")'
    # T3: IF(AND(...))
    ws_e.Range("F2:F13").Formula = '=IF(AND(C2>=85,E2="Yes"),"Eligible","Standard")'
    # T4: SORT(UNIQUE(...))
    ws_s.Range("D2").Formula2 = "=SORT(UNIQUE(Employees!B2:B13))"
    # T5: Format Painter A1 -> D1
    ws_s.Range("A1").Copy()
    ws_s.Range("D1").PasteSpecial(-4122)  # xlPasteFormats
    app.CutCopyMode = False


def _solve_e3_p4(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Q1_Budget")
    # T1: Unmerge A1:E1 and indent A3:A8 = 2
    ws.Range("A1:E1").UnMerge()
    ws.Range("A3:A8").IndentLevel = 2
    # T2: Accounting 2 decimals on C3:C8
    dec = app.DecimalSeparator
    thou = app.ThousandsSeparator
    ws.Range("C3:C8").NumberFormatLocal = (
        f'_($* #{thou}##0{dec}00_);_($* (#{thou}##0{dec}00);_($* "-"??_);_(@_)'
    )
    # T3: Short Date on B3:B8
    ws.Range("B3:B8").NumberFormatLocal = "m/d/yyyy"
    # T4: Delete rows 10:11
    ws.Rows("10:11").Delete()
    # T5: Landscape on Q2_Draft and Q3_Draft
    wb.Sheets("Q2_Draft").PageSetup.Orientation = 2
    wb.Sheets("Q3_Draft").PageSetup.Orientation = 2


def _solve_e3_p5(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Batches")
    # T1: 3-Color Scale on C2:C13
    ws.Range("C2:C13").FormatConditions.AddColorScale(3)
    # T2: Icon Sets on D2:D13
    ws.Range("D2:D13").FormatConditions.AddIconSetCondition()
    # T3: Top 5 on E2:E13 and Duplicate Values on B2:B13
    top_cf = ws.Range("E2:E13").FormatConditions.AddTop10()
    top_cf.Rank = 5
    dup_cf = ws.Range("B2:B13").FormatConditions.AddUniqueValues()
    dup_cf.DupeUnique = 1  # xlDuplicate
    # T4: Fit 1x1
    ws.PageSetup.Zoom = False
    ws.PageSetup.FitToPagesWide = 1
    ws.PageSetup.FitToPagesTall = 1
    # T5: Page Break Preview
    ws.Activate()
    app.ActiveWindow.View = 2  # xlPageBreakPreview


def _solve_e3_p6(app, wb, _proj_dir: Path) -> None:
    ws_c = wb.Sheets("Channels")
    # T1: Switch Row/Column on Channels chart
    ws_c.ChartObjects(1).Chart.PlotBy = 1  # xlRows
    # T2: Add Profit series C1:C5 to Growth chart
    ws_g = wb.Sheets("Growth")
    ch2 = ws_g.ChartObjects(1).Chart
    s = ch2.SeriesCollection().NewSeries()
    s.Name = ws_g.Range("C1")
    s.Values = ws_g.Range("C2:C5")
    # T3: Axis titles Quarter (X) and USD (Y)
    ax_x = ch2.Axes(1)
    ax_x.HasTitle = True
    ax_x.AxisTitle.Text = "Quarter"
    ax_y = ch2.Axes(2)
    ax_y.HasTitle = True
    ax_y.AxisTitle.Text = "USD"
    # T4: Chart Style + Alt Text
    ch2.ChartStyle = 203
    ws_g.ChartObjects(1).ShapeRange.AlternativeText = "Quarterly revenue and profit comparison"
    # T5: Named range ChannelSpend + Growth!F2 = SUM(ChannelSpend)
    wb.Names.Add("ChannelSpend", "=Channels!$B$2:$D$5")
    ws_g.Range("F2").Formula = "=SUM(ChannelSpend)"


def _solve_e3_p7(app, wb, _proj_dir: Path) -> None:
    # T1: Stacked Column chart on Regions
    ws_r = wb.Sheets("Regions")
    co1 = ws_r.ChartObjects().Add(200, 50, 380, 260)
    ch1 = co1.Chart
    ch1.ChartType = 52  # xlColumnStacked
    ch1.SetSourceData(ws_r.Range("A1:C5"))
    ch1.HasTitle = True
    ch1.ChartTitle.Text = "Regional Shipments"
    # T2: 3-D Pie chart on Modes with Percentage Data Labels
    ws_m = wb.Sheets("Modes")
    co2 = ws_m.ChartObjects().Add(200, 50, 380, 260)
    ch2 = co2.Chart
    ch2.ChartType = -4102  # xl3DPie
    ch2.SetSourceData(ws_m.Range("A1:B5"))
    ch2.HasTitle = True
    ch2.ChartTitle.Text = "Freight Mode Share"
    ch2.ApplyDataLabels()
    ch2.SeriesCollection(1).DataLabels().ShowPercentage = True
    # T3: IF(OR(...)) on Orders!E2:E9
    ws_o = wb.Sheets("Orders")
    ws_o.Range("E2:E9").Formula = '=IF(OR(B2="Express",C2>500),"Priority","Standard")'
    # T4: RANDBETWEEN + Paste Values on SampleAudit!A2:A7
    ws_a = wb.Sheets("SampleAudit")
    ws_a.Range("A2:A7").Formula = "=RANDBETWEEN(1000,9999)"
    app.CalculateFull()
    ws_a.Range("A2:A7").Copy()
    ws_a.Range("A2").PasteSpecial(-4163)  # xlPasteValues
    app.CutCopyMode = False
    # T5: Delete comments on Orders & clear Document Properties
    for c in list(ws_o.Comments):
        c.Delete()
    wb.RemoveDocumentInformation(8)


def _solve_e4_p1(app, wb, proj_dir: Path) -> None:
    # T1: Import P1_Restock.csv starting at Receiving!A4
    ws_rec = wb.Sheets("Receiving")
    qt = ws_rec.QueryTables.Add(Connection=f"TEXT;{proj_dir / 'P1_Restock.csv'}", Destination=ws_rec.Range("A4"))
    qt.TextFileParseType = 1
    qt.TextFileCommaDelimiter = True
    qt.Refresh(BackgroundQuery=False)
    qt.Delete()
    # T2: Delete TempNotes & rename SheetOld -> ArchiveLog
    wb.Sheets("TempNotes").Delete()
    wb.Sheets("SheetOld").Name = "ArchiveLog"
    # T3: Print Headings & Print Title Cols $A:$A
    ws_inv = wb.Sheets("Inventory")
    ws_inv.PageSetup.PrintHeadings = True
    ws_inv.PageSetup.PrintTitleColumns = "$A:$A"
    # T4: Page Layout view & Zoom 85%
    ws_inv.Activate()
    app.ActiveWindow.View = 3  # xlPageLayoutView
    app.ActiveWindow.Zoom = 85
    # T5: Email hyperlink on Summary!B3
    ws_sum = wb.Sheets("Summary")
    ws_sum.Hyperlinks.Add(Anchor=ws_sum.Range("B3"), Address="mailto:ops@northport.example")


def _solve_e4_p2(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Patients")
    # T1: Custom 00000 format
    ws.Range("A2:A11").NumberFormatLocal = "00000"
    # T2: Accent1 + Center + Middle
    ws.Range("A1:F1").Style = "Accent1"
    ws.Range("A1:F1").HorizontalAlignment = -4108
    ws.Range("A1:F1").VerticalAlignment = -4108
    # T3: Between 30 and 60 CF
    ws.Range("D2:D11").FormatConditions.Add(1, 1, "30", "60")
    # T4: Text contains 'Urgent'
    ws.Range("E2:E11").FormatConditions.Add(9, None, None, None, "Urgent", 0)
    # T5: Line Sparklines with Low Point & Markers
    ws_v = wb.Sheets("Vitals")
    ws_v.Activate()
    sg = ws_v.Range("F2:F9").SparklineGroups.Add(1, "B2:E9")
    sg.Points.Lowpoint.Visible = True
    sg.Points.Markers.Visible = True


def _solve_e4_p3(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Catalog")
    # T1: Table BookTbl with TableStyleDark2
    lo = ws.ListObjects.Add(1, ws.Range("A1:F13"), None, 1)
    lo.Name = "BookTbl"
    lo.TableStyle = "TableStyleDark2"
    # T2: 3-level sort
    lo.Sort.SortFields.Clear()
    lo.Sort.SortFields.Add(ws.Range("C2:C13"), 0, 1)
    lo.Sort.SortFields.Add(ws.Range("D2:D13"), 0, 1)
    lo.Sort.SortFields.Add(ws.Range("E2:E13"), 0, 2)
    lo.Sort.Header = 1
    lo.Sort.Apply()
    # T3: Total Row MIN in E14 and SUM in F14
    lo.ShowTotals = True
    lo.ListColumns(5).TotalsCalculation = 5  # xlTotalsCalculationMin
    lo.ListColumns(6).TotalsCalculation = 1  # xlTotalsCalculationSum
    # T4 & T5: Wildcard SUMIF & COUNTIF
    ws_k = wb.Sheets("KPIs")
    ws_k.Range("B2").Formula = '=SUMIF(Catalog!B2:B13,"Guide*",Catalog!F2:F13)'
    ws_k.Range("B3").Formula = '=COUNTIF(Catalog!B2:B13,"*Python*")'


def _solve_e4_p4(app, wb, _proj_dir: Path) -> None:
    ws = wb.Sheets("Tickets")
    # T1: Nested IF
    ws.Range("E2:E11").Formula = '=IF(D2>=500,"VIP",IF(D2>=200,"Plus","Basic"))'
    # T2: IF(NOT(...))
    ws.Range("F2:F11").Formula = '=IF(NOT(C2="Cancelled"),"Active","Closed")'
    # T3: Stepped SEQUENCE
    wb.Sheets("BatchIDs").Range("A2").Formula2 = "=SEQUENCE(8,1,100,25)"
    # T4: COUNTIFS range
    wb.Sheets("Summary").Range("B2").Formula = '=COUNTIFS(Tickets!D2:D11,">=150",Tickets!D2:D11,"<=450")'
    # T5: Delete A4:C4 shift up
    wb.Sheets("Archive").Range("A4:C4").Delete(-4162)


def _solve_e4_p5(app, wb, _proj_dir: Path) -> None:
    ws_l = wb.Sheets("Lines")
    # T1: CONCAT(A2:C2)
    ws_l.Range("E2:E9").Formula2 = "=CONCAT(A2:C2)"
    # T2: Named ranges + SUMIF
    wb.Names.Add("PlantList", "=Lines!$A$2:$A$9")
    wb.Names.Add("LineOutput", "=Lines!$D$2:$D$9")
    wb.Sheets("Summary").Range("B2").Formula = '=SUMIF(PlantList,"P1",LineOutput)'
    # T3: Bottom 10% + Clear LegacyCF
    top_cf = wb.Sheets("Quality").Range("B2:B16").FormatConditions.AddTop10()
    top_cf.TopBottom = 0  # xlTop10Bottom
    top_cf.Percent = True
    wb.Sheets("LegacyCF").Range("A2:D10").FormatConditions.Delete()
    # T4: Transpose Rates!A1:D2 -> Summary!A5
    wb.Sheets("Rates").Range("A1:D2").Copy()
    wb.Sheets("Summary").Range("A5").PasteSpecial(-4104, -4142, False, True)
    app.CutCopyMode = False
    # T5: Center H/V + Top/Bottom margins 0.5 in
    ps = ws_l.PageSetup
    ps.CenterHorizontally = True
    ps.CenterVertically = True
    ps.TopMargin = app.InchesToPoints(0.5)
    ps.BottomMargin = app.InchesToPoints(0.5)


def _solve_e4_p6(app, wb, _proj_dir: Path) -> None:
    # T1: 2-D Area chart on Output
    ws_o = wb.Sheets("Output")
    co1 = ws_o.ChartObjects().Add(200, 50, 380, 260)
    ch1 = co1.Chart
    ch1.ChartType = 1  # xlArea
    ch1.SetSourceData(ws_o.Range("A1:C7"))
    ch1.HasTitle = True
    ch1.ChartTitle.Text = "Monthly Clean Energy"
    ch1.HasLegend = True
    ch1.Legend.Position = -4160  # xlLegendPositionTop
    # T2: XY Scatter chart on Efficiency
    ws_e = wb.Sheets("Efficiency")
    co2 = ws_e.ChartObjects().Add(200, 50, 380, 260)
    ch2 = co2.Chart
    ch2.ChartType = -4169  # xlXYScatter
    ch2.SetSourceData(ws_e.Range("A1:B9"))
    ch2.HasTitle = True
    ch2.ChartTitle.Text = "Temp vs Efficiency"
    # T3 & T4: Move chart from DraftChart -> Dashboard, remove legend & set Alt Text
    ch3 = wb.Sheets("DraftChart").ChartObjects(1).Chart
    ch3.Location(2, "Dashboard")  # xlLocationAsObject
    co_d = wb.Sheets("Dashboard").ChartObjects(1)
    co_d.Chart.HasLegend = False
    co_d.ShapeRange.AlternativeText = "Annual grid storage capacity"
    # T5: Line Sparklines with First Point & Last Point
    ws_o.Activate()
    sg = ws_o.Range("D2:D7").SparklineGroups.Add(1, "B2:C7")
    sg.Points.Firstpoint.Visible = True
    sg.Points.Lastpoint.Visible = True


def _solve_e4_p7(app, wb, _proj_dir: Path) -> None:
    # T1: Append DL-11 to DealTbl
    ws_d = wb.Sheets("Deals")
    ws_d.Range("A12:E12").Value = ("DL-11", "APAC", "Cloud", 42000, "Won")
    ws_d.ListObjects("DealTbl").Resize(ws_d.Range("A1:E12"))
    # T2: Filter Region = 'APAC'
    ws_d.ListObjects("DealTbl").Range.AutoFilter(2, "APAC")
    # T3: AVERAGEIF >= 30000
    ws_ex = wb.Sheets("Executive")
    ws_ex.Range("B2").Formula = '=AVERAGEIF(Deals!D2:D12,">=30000")'
    # T4: Good style + Shrink to Fit
    ws_ex.Range("B2").Style = "Good"
    ws_ex.Range("A4:B4").ShrinkToFit = True
    # T5: New sheet Notes at end + Description property
    ws_n = wb.Sheets.Add(None, wb.Sheets(wb.Sheets.Count))
    ws_n.Name = "Notes"
    wb.BuiltinDocumentProperties("Comments").Value = "Q4 Executive Review"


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
    "e3_p1": _solve_e3_p1,
    "e3_p2": _solve_e3_p2,
    "e3_p3": _solve_e3_p3,
    "e3_p4": _solve_e3_p4,
    "e3_p5": _solve_e3_p5,
    "e3_p6": _solve_e3_p6,
    "e3_p7": _solve_e3_p7,
    "e4_p1": _solve_e4_p1,
    "e4_p2": _solve_e4_p2,
    "e4_p3": _solve_e4_p3,
    "e4_p4": _solve_e4_p4,
    "e4_p5": _solve_e4_p5,
    "e4_p6": _solve_e4_p6,
    "e4_p7": _solve_e4_p7,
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

            self.assertEqual(total_tasks, 160)
            self.assertEqual(
                total_passed,
                160,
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
