"""
Generates all pristine starter .xlsx workbooks and external .csv/.txt import sources
for the SheetDrill — MO-210 Practice Simulator.
"""

from __future__ import annotations

import datetime
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

BASE_DIR = Path(__file__).resolve().parents[2]
TEMPLATE_DIR = BASE_DIR / "assets" / "templates"

HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
SUBHEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="1F4E78")
BOLD_FONT = Font(name="Calibri", size=11, bold=True)
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


def _style_header(ws, row: int, max_col: int) -> None:
    for col in range(1, max_col + 1):
        c = ws.cell(row=row, column=col)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center", vertical="center")


def _autofit(ws, extra: int = 4) -> None:
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val = "" if cell.value is None else str(cell.value)
            if val.startswith("="):
                val = "12345678"
            max_len = max(max_len, len(val))
        ws.column_dimensions[col_letter].width = max(11, min(36, max_len + extra))


def _add_table(ws, name: str, ref: str, style: str = "TableStyleMedium2") -> None:
    tbl = Table(displayName=name, ref=ref)
    tbl.tableStyleInfo = TableStyleInfo(
        name=style,
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    ws.add_table(tbl)


def _save(wb: openpyxl.Workbook, rel_path: str) -> None:
    target = TEMPLATE_DIR / rel_path
    target.parent.mkdir(parents=True, exist_ok=True)
    wb.save(target)


# =============================================================================
# PRACTICE EXAM 1 WORKBOOKS
# =============================================================================
def build_exam1() -> None:
    # --- P1: Cascade Adventure Tours ---
    wb = openpyxl.Workbook()
    ws_tours = wb.active
    ws_tours.title = "Tours"
    ws_tours.append(["TourID", "TourName", "Price", "DurationDays", "Difficulty", "Guide"])
    tours_data = [
        ["T01", "Glacier Kayak Expedition", 280, 2, "Moderate", "Elena"],
        ["T02", "Redwood Canopy Trek", 190, 1, "Easy", "Marcus"],
        ["T03", "Alpine Ridge Summit", 340, 3, "Hard", "Sonia"],
        ["T04", "Coastal Cliff Cycling", 210, 1, "Moderate", "David"],
        ["T05", "Canyon Rafting Rush", 260, 2, "Hard", "Elena"],
        ["T06", "Wildflower Valley Walk", 150, 1, "Easy", "Hannah"],
        ["T07", "Volcano Crater Overnight", 320, 2, "Hard", "Marcus"],
        ["T08", "Emerald Lake Paddle", 180, 1, "Easy", "Sonia"],
        ["T09", "Desert Starlight Camp", 230, 2, "Moderate", "David"],
        ["T10", "Fjord Sea Explorer", 290, 3, "Moderate", "Hannah"],
    ]  # Sum of prices = 2450 -> Avg = 245.0
    for r in tours_data:
        ws_tours.append(r)
    _style_header(ws_tours, 1, 6)
    _autofit(ws_tours)

    ws_imp = wb.create_sheet("Imported")
    ws_imp.column_dimensions["A"].width = 16

    ws_sum = wb.create_sheet("Summary")
    ws_sum["A1"] = "Cascade Adventure Tours — Executive Summary"
    ws_sum["A1"].font = TITLE_FONT
    ws_sum["A3"] = "Metric"
    ws_sum["B3"] = "Value"
    _style_header(ws_sum, 3, 2)
    ws_sum["A4"] = "Average Tour Price"
    ws_sum["B4"] = None
    ws_sum["A5"] = "Total Tours Offered"
    ws_sum["B5"] = 10
    _autofit(ws_sum)
    _save(wb, "exam1/P1_Adventure_Tours.xlsx")

    csv_path = TEMPLATE_DIR / "exam1" / "P1_NewBookings.csv"
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    csv_path.write_text(
        "BookingID,Customer,TourType,Guests,TotalUSD\n"
        "BK101,Olivia Reed,Kayak,2,560\n"
        "BK102,Ethan Cole,Trek,4,760\n"
        "BK103,Sophia Ward,Summit,1,340\n"
        "BK104,Lucas Gray,Cycling,3,630\n"
        "BK105,Ava Brooks,Rafting,2,520\n",
        encoding="utf-8",
    )

    # --- P2: Pacific Roasters Coffee ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Q1_Sales"
    ws["A1"] = "Pacific Roasters — Q1 Wholesale Orders"
    ws["A1"].font = TITLE_FONT
    headers = ["OrderID", "Region", "Roast", "Bags", "UnitPrice", "Revenue"]
    for idx, h in enumerate(headers, 1):
        ws.cell(row=3, column=idx, value=h)
    _style_header(ws, 3, 6)
    orders = [
        ["OR-101", "West", "Dark", 80, 14, 1120],
        ["OR-102", "East", "Medium", 60, 13, 780],
        ["OR-103", "West", "Light", 50, 15, 750],
        ["OR-104", "North", "Dark", 90, 14, 1260],
        ["OR-105", "West", "Dark", 100, 14, 1400],
        ["OR-106", "South", "Medium", 70, 13, 910],
        ["OR-107", "East", "Dark", 85, 14, 1190],
        ["OR-108", "West", "Medium", 65, 13, 845],
        ["OR-109", "North", "Light", 55, 15, 825],
        ["OR-110", "West", "Dark", 125, 16, 2000],
        ["OR-111", "South", "Dark", 60, 14, 840],
        ["OR-112", "East", "Light", 40, 15, 600],
        ["OR-113", "North", "Medium", 95, 13, 1235],
        ["OR-114", "South", "Light", 55, 15, 825],
        ["OR-115", "East", "Medium", 110, 12.8181818, 1410],
    ]
    # Note: Revenue column stored as clean numbers: sum = 15990; West+Dark = 1120+1400+2000 = 4520
    for r_idx, row in enumerate(orders, 4):
        row[4] = round(row[5] / row[3], 2)
        for c_idx, val in enumerate(row, 1):
            ws.cell(row=r_idx, column=c_idx, value=val)
    _autofit(ws)

    ws_kpi = wb.create_sheet("KPIs")
    ws_kpi["A1"] = "Pacific Roasters KPI Summary"
    ws_kpi["A1"].font = TITLE_FONT
    ws_kpi["A3"] = "West Region Dark Roast Revenue"
    ws_kpi["B3"] = None
    ws_kpi["A7"] = "Region"
    ws_kpi["B7"] = "Total Sales"
    _style_header(ws_kpi, 7, 2)
    for r in [["West", 6115], ["East", 3980], ["North", 3320], ["South", 2575]]:
        ws_kpi.append(r)
    _autofit(ws_kpi)
    _save(wb, "exam1/P2_Coffee_Sales.xlsx")

    # --- P3: MetroTech Inventory ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Stock"
    ws.append(["SKU", "Item", "Q1", "Q2", "Q3", "Q4", "Trend", "OnHand", "Status"])
    stock_rows = [
        ["MT-01", "USB-C Dock", 420, 480, 510, 560, None, 560, None],
        ["MT-02", "Mechanical Keyboard", 150, 120, 95, 80, None, 80, None],
        ["MT-03", "27in 4K Monitor", 300, 340, 310, 390, None, 390, None],
        ["MT-04", "NVMe SSD 1TB", 210, 160, 110, 65, None, 65, None],
        ["MT-05", "Wireless Mouse", 510, 540, 590, 620, None, 620, None],
        ["MT-06", "Webcam Pro", 280, 290, 310, 330, None, 330, None],
        ["MT-07", "Thunderbolt Cable", 190, 140, 105, 72, None, 72, None],
        ["MT-08", "Noise Cancel Headset", 450, 490, 520, 545, None, 545, None],
    ]
    for r in stock_rows:
        ws.append(r)
    _style_header(ws, 1, 9)
    _autofit(ws)

    ws_sup = wb.create_sheet("Suppliers")
    ws_sup.append(["SupplierID", "Company", "Country", "LeadDays"])
    sup_rows = [
        ["SUP-01", "Apex Silicon", "Taiwan", 14],
        ["SUP-02", "Nordic Optics", "Sweden", 10],
        ["SUP-01", "Apex Silicon (Branch)", "Taiwan", 16],
        ["SUP-03", "Kanto Circuits", "Japan", 12],
        ["SUP-04", "Bavaria Precision", "Germany", 15],
        ["SUP-03", "Kanto Circuits West", "Japan", 11],
        ["SUP-05", "Pacific Assembly", "Vietnam", 9],
        ["SUP-06", "Summit Logistics", "USA", 7],
    ]
    for r in sup_rows:
        ws_sup.append(r)
    _add_table(ws_sup, "SupplierTbl", "A1:D9")
    _autofit(ws_sup)
    _save(wb, "exam1/P3_Tech_Inventory.xlsx")

    # --- P4: Apex Fitness Membership ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Members"
    ws.append(["MemberCode", "FirstName", "LastName", "FullName", "TierPrefix", "JoinYear", "MonthlyFee"])
    members = [
        ["apx-1042", "Liam", "Nguyen", None, None, 2023, 55],
        ["vip-2088", "Emma", "Tran", None, None, 2022, 95],
        ["std-3105", "Noah", "Le", None, None, 2024, 39],
        ["apx-1190", "Olivia", "Pham", None, None, 2023, 55],
        ["vip-2214", "Lucas", "Hoang", None, None, 2021, 95],
        ["std-3320", "Ava", "Vu", None, None, 2024, 39],
        ["apx-1455", "Mason", "Vo", None, None, 2023, 55],
        ["vip-2510", "Sophia", "Dang", None, None, 2022, 95],
        ["apx-1602", "Ethan", "Do", None, None, 2024, 55],
        ["std-3799", "Mia", "Bui", None, None, 2025, 39],
    ]
    for r in members:
        ws.append(r)
    _autofit(ws)

    ws_ov = wb.create_sheet("Overview")
    ws_ov["A1"] = "Apex Fitness Club Portal"
    ws_ov["A1"].font = TITLE_FONT
    ws_ov["A2"] = "Website:"
    ws_ov["B2"] = "Visit Apex Fitness"
    _autofit(ws_ov)
    _save(wb, "exam1/P4_Fitness_Club.xlsx")

    # --- P5: GreenLeaf Landscaping ---
    wb = openpyxl.Workbook()
    ws_rates = wb.create_sheet("Rates")
    ws_est = wb.active
    ws_est.title = "Estimates"
    ws_est["A1"] = "Service Category"
    ws_est["A1"].font = BOLD_FONT
    ws_rates.append(["Svc1", "Svc2", "Svc3", "Svc4", "Svc5"])
    ws_rates.append(["Lawn Care", "Tree Pruning", "Irrigation", "Stone Patio", "Lighting"])
    _style_header(ws_rates, 1, 5)
    _autofit(ws_rates)
    _autofit(ws_est)

    ws_proj = wb.create_sheet("Projects")
    ws_proj.append(["ProjectID", "Client", "Hours", "Rate", "TotalWithTax", "Status", "Notes"])
    proj_rows = [
        ["GL-01", "Oakridge Park", 20, 60, None, "Completed", "On schedule"],
        ["GL-02", "Riverbend HOA", 35, 55, None, "In Progress", None],
        ["GL-03", "Cedar Clinic", 15, 70, None, "Completed", "Needs follow-up"],
        ["GL-04", "Maple Estates", 30, 70, None, "Completed", None],
        ["GL-05", "Sunset Hotel", 40, 65, None, "In Progress", "Pending approval"],
        ["GL-06", "Willow Plaza", 25, 60, None, "Completed", "Paid"],
        ["GL-07", "Pinehurst School", 18, 50, None, "Pending", None],
        ["GL-08", "Harbor View", 28, 65, None, "Completed", "VIP client"],
        ["GL-09", "Meadowbrook", 22, 55, None, "In Progress", None],
        ["GL-10", "Crestview Mall", 25, 60, None, "Completed", "Completed early"],
    ]
    # Tax multiplier in H2 = 1.08:
    # E2 = 20*60*1.08 = 1296.0; E5 = 30*70*1.08 = 2268.0; E11 = 25*60*1.08 = 1620.0
    # Completed count = 6; Blank notes = 4
    for r in proj_rows:
        ws_proj.append(r)
    _style_header(ws_proj, 1, 7)
    ws_proj["H1"] = "TaxMultiplier"
    ws_proj["H1"].font = BOLD_FONT
    ws_proj["H2"] = 1.08
    ws_proj["G5"] = None
    ws_proj["H4"] = "Summary KPIs"
    ws_proj["H4"].font = BOLD_FONT
    ws_proj["G14"] = None
    ws_proj["I5"] = "Completed Count"
    ws_proj["I6"] = "Blank Notes"

    # Embedded chart to move to ProjectChart
    chart = BarChart()
    chart.type = "col"
    chart.title = "Project Hours"
    data = Reference(ws_proj, min_col=3, min_row=1, max_row=11)
    cats = Reference(ws_proj, min_col=1, min_row=2, max_row=11)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    ws_proj.add_chart(chart, "J2")
    _autofit(ws_proj)
    _save(wb, "exam1/P5_Landscaping.xlsx")

    # --- P6: Horizon University Courses ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Courses"
    ws.append(["CourseCode", "Title", "Department", "Credits", "Instructor"])
    courses = [
        ["ME201", "Thermodynamics", "Mechanical", 3, "Dr. Lin"],
        ["CS305", "Algorithms", "Computer Science", 4, "Dr. Patel"],
        ["EE210", "Circuit Analysis", "Electrical", 4, "Dr. Novak"],
        ["CS101", "Intro to Programming", "Computer Science", 3, "Dr. Chen"],
        ["ME310", "Fluid Mechanics", "Mechanical", 4, "Dr. Ross"],
        ["CE204", "Structural Design", "Civil", 3, "Dr. Gomez"],
        ["EE102", "Digital Logic", "Electrical", 3, "Dr. Kim"],
        ["CS410", "Machine Learning", "Computer Science", 4, "Dr. Adams"],
        ["CE315", "Geotechnical Eng", "Civil", 4, "Dr. Brooks"],
        ["ME105", "CAD Fundamentals", "Mechanical", 2, "Dr. Silva"],
        ["EE350", "Power Systems", "Electrical", 3, "Dr. Nair"],
        ["CE110", "Surveying", "Civil", 2, "Dr. Hall"],
    ]
    for r in courses:
        ws.append(r)
    _add_table(ws, "CourseList", "A1:E13")
    # Stray formatting in G2:G5
    ws["G1"] = "Notes"
    for r_i, txt in enumerate(["Fall Term", "Spring Term", "Lab Required", "Online Option"], 2):
        cell = ws.cell(row=r_i, column=7, value=txt)
        cell.fill = PatternFill("solid", fgColor="FFF2CC")
        cell.font = Font(name="Calibri", size=12, bold=True, italic=True, color="C00000")
        cell.border = THIN_BORDER
    _autofit(ws)

    ws_arch = wb.create_sheet("Archive")
    ws_arch.append(["Code", "OldTitle", "Year"])
    ws_arch.append(["CS099", "Pascal Basics", 2015])
    ws_arch.append(["EE088", "Analog Radio", 2014])
    ws_arch.append(["ME077", "Manual Drafting", 2013])
    _add_table(ws_arch, "OldCourses", "A1:C4")
    _autofit(ws_arch)

    ws_hid = wb.create_sheet("EnrollmentStats")
    ws_hid.append(["Department", "Enrolled"])
    ws_hid.append(["Computer Science", 420])
    ws_hid.append(["Electrical", 310])
    ws_hid.append(["Mechanical", 285])
    ws_hid.append(["Civil", 195])
    ws_hid.sheet_state = "hidden"
    _autofit(ws_hid)
    _save(wb, "exam1/P6_University.xlsx")

    # --- P7: Skyline Retail Analytics ---
    wb = openpyxl.Workbook()
    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_dash["A1"] = "Skyline Retail — 2026 KPIs"
    ws_dash["A1"].font = TITLE_FONT
    ws_dash["A2"] = "Highest Monthly Sales"
    ws_dash["A3"] = "Lowest Monthly Sales"
    ws_dash["A2"].comment = Comment("Remember to verify Q4 peak sales.", "Reviewer")
    ws_dash["B3"].comment = Comment("Check February holiday dip.", "Reviewer")

    ws_mon = wb.create_sheet("Monthly")
    ws_mon.append(["Month", "Sales", "GrowthPct"])
    months = [
        ["Jan", 52400, 0.04],
        ["Feb", 41200, -0.02],
        ["Mar", 61800, 0.07],
        ["Apr", 58900, 0.03],
        ["May", 67400, 0.09],
        ["Jun", 72100, 0.11],
        ["Jul", 69500, 0.05],
        ["Aug", 74800, 0.08],
        ["Sep", 71300, 0.04],
        ["Oct", 81600, 0.12],
        ["Nov", 89400, 0.15],
        ["Dec", 98500, 0.19],
    ]
    for r in months:
        ws_mon.append(r)
    _style_header(ws_mon, 1, 3)
    red_fill = PatternFill("solid", fgColor="FFC7CE")
    ws_mon.conditional_formatting.add(
        "C2:C13",
        CellIsRule(operator="lessThan", formula=["0"], fill=red_fill),
    )
    _autofit(ws_mon)

    ch = BarChart()
    ch.type = "col"
    ch.title = "Monthly Retail Sales"
    ch.legend.position = "r"
    ch.add_data(Reference(ws_mon, min_col=2, min_row=1, max_row=13), titles_from_data=True)
    ch.set_categories(Reference(ws_mon, min_col=1, min_row=2, max_row=13))
    ws_dash.add_chart(ch, "D2")
    _autofit(ws_dash)
    _save(wb, "exam1/P7_Retail_Analytics.xlsx")


# =============================================================================
# PRACTICE EXAM 2 WORKBOOKS
# =============================================================================
def build_exam2() -> None:
    # --- P1: BlueWave Logistics ---
    wb = openpyxl.Workbook()
    ws_raw = wb.active
    ws_raw.title = "RawImport"

    ws_rates = wb.create_sheet("Rates")
    ws_rates.append(["TierIndex", "WeightBand", "BaseFee"])
    bands = ["0-5kg", "5-10kg", "10-20kg", "20-30kg", "30-50kg", "50-75kg", "75-100kg", "100-150kg", "150-250kg", "250kg+"]
    for i, b in enumerate(bands, 2):
        ws_rates.cell(row=i, column=2, value=b)
        ws_rates.cell(row=i, column=3, value=15 + i * 5)
    _style_header(ws_rates, 1, 3)
    _autofit(ws_rates)

    ws_disp = wb.create_sheet("Dispatch")
    ws_disp.append(["ShipmentID", "Origin", "Destination", "WeightKg", "Carrier"])
    disp_rows = [
        ["BW-01", "Los Angeles", "Dallas", 42, "FreightOne"],
        ["BW-02", "Seattle", "Denver", 18, "SwiftAir"],
        [None, "Chicago", "Miami", 65, "FreightOne"],
        ["BW-04", "New York", "Boston", 12, "MetroVan"],
        ["BW-05", "Houston", "Atlanta", 88, "FreightOne"],
        ["BW-06", "Phoenix", "San Jose", 29, "SwiftAir"],
        ["BW-07", "Portland", "Salt Lake", 53, "MetroVan"],
        [None, "Austin", "Tampa", 31, "SwiftAir"],
        ["BW-09", "Detroit", "Newark", 74, "FreightOne"],
        ["BW-10", "San Diego", "Las Vegas", 22, "MetroVan"],
        ["BW-11", "Orlando", "Charlotte", 47, "SwiftAir"],
        ["BW-12", "Columbus", "Nashville", 39, "MetroVan"],
        ["BW-13", "Memphis", "St Louis", 61, "FreightOne"],
        ["BW-14", "Raleigh", "Richmond", 19, "MetroVan"],
        ["BW-15", "Omaha", "Kansas City", 55, "SwiftAir"],
    ]  # 13 non-empty ShipmentIDs in A2:A16
    for r in disp_rows:
        ws_disp.append(r)
    _style_header(ws_disp, 1, 5)
    _autofit(ws_disp)

    ws_sum = wb.create_sheet("Summary")
    ws_sum["A1"] = "BlueWave Dispatch Overview"
    ws_sum["A1"].font = TITLE_FONT
    ws_sum["A2"] = "Total Active Shipments"
    ws_sum["C2"] = None
    _autofit(ws_sum)
    _save(wb, "exam2/P1_Logistics.xlsx")

    txt_path = TEMPLATE_DIR / "exam2" / "P1_Shipments.txt"
    txt_path.parent.mkdir(parents=True, exist_ok=True)
    txt_path.write_text(
        "Code\tHub\tBoxes\tStatus\n"
        "SHP-01\tSeattle\t14\tDelivered\n"
        "SHP-02\tDenver\t9\tInTransit\n"
        "SHP-03\tDallas\t22\tDelivered\n"
        "SHP-04\tMiami\t7\tPending\n"
        "SHP-05\tBoston\t16\tDelivered\n",
        encoding="utf-8",
    )

    # --- P2: Solstice Hotel Group ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bookings"
    ws.append(["BookingID", "Guest", "RoomType", "Nights", "NightlyRate", "Season", "TotalCharge"])
    b_rows = [
        ["HB-01", "A. Carter", "Deluxe", 2, 220, "Peak", 440],
        ["HB-02", "B. Morales", "Suite", 4, 380, "Peak", 1520],
        ["HB-03", "C. Nguyen", "Standard", 3, 140, "Regular", 420],
        ["HB-04", "D. Patel", "Deluxe", 5, 240, "Peak", 1200],
        ["HB-05", "E. Rossi", "Suite", 2, 360, "Regular", 720],
        ["HB-06", "F. Tanaka", "Standard", 4, 150, "Peak", 600],
        ["HB-07", "G. Evans", "Deluxe", 3, 210, "Regular", 630],
        ["HB-08", "H. Park", "Suite", 5, 400, "Peak", 2000],
        ["HB-09", "I. Meyer", "Standard", 2, 135, "Regular", 270],
        ["HB-10", "J. Silva", "Deluxe", 4, 230, "Peak", 920],
        ["HB-11", "K. Brooks", "Suite", 6, 390, "Peak", 2340],
        ["HB-12", "L. Adams", "Standard", 1, 140, "Regular", 140],
        ["HB-13", "M. Reed", "Deluxe", 2, 230, "Regular", 460],
        ["HB-14", "N. Diaz", "Suite", 4, 365, "Regular", 1460],
        ["HB-15", "O. Novak", "Standard", 3, 145, "Peak", 435],
    ]
    # Deluxe rates: 220, 240, 210, 230, 230 -> avg = 1130/5 = 226.0
    # Nights > 3 TotalCharge: 1520 + 1200 + 600 + 2000 + 920 + 2340 + 1460 = 10040.0
    for r in b_rows:
        ws.append(r)
    _style_header(ws, 1, 7)
    _autofit(ws)

    ws_m = wb.create_sheet("Metrics")
    ws_m["A1"] = "Solstice Hotel Metrics"
    ws_m["A1"].font = TITLE_FONT
    ws_m["A2"] = "Average Deluxe Nightly Rate"
    ws_m["A3"] = "Total Revenue (Nights > 3)"
    ws_m["A6"] = "Room Type"
    ws_m["B6"] = "Bookings Count"
    _style_header(ws_m, 6, 2)
    for r in [["Standard", 5], ["Deluxe", 5], ["Suite", 5]]:
        ws_m.append(r)
    _autofit(ws_m)
    _save(wb, "exam2/P2_Hotel_Bookings.xlsx")

    # --- P3: BrightPath Academy ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Grades"
    ws["A1"] = "BrightPath Academy — Spring Assessment Results"
    ws["A1"].font = TITLE_FONT
    ws.append(["Student", "Quiz1", "Quiz2", "Quiz3", "FinalScore", "Status", "QuizTrend"])
    _style_header(ws, 2, 7)
    students = [
        ["Hannah Lee", 82, 88, 91, 87, None, None],
        ["Daniel Cho", 60, 64, 68, 64, None, None],
        ["Chloe Martin", 75, 78, 81, 78, None, None],
        ["Samuel Ortiz", 90, 92, 95, 92, None, None],
        ["Grace Kim", 70, 74, 72, 72, None, None],
        ["Ryan Brooks", 58, 62, 65, 62, None, None],
        ["Zoe Bennett", 86, 84, 90, 87, None, None],
        ["Nathan Cole", 77, 80, 79, 79, None, None],
        ["Maya Rivera", 93, 95, 97, 95, None, None],
        ["Owen Price", 68, 70, 75, 71, None, None],  # Wait let's make F12 Retake (<70)!
    ]
    students[-1] = ["Owen Price", 62, 66, 68, 65, None, None]
    # FinalScores: 87, 64, 78, 92, 72, 62, 87, 79, 95, 65 -> sum=781? Wait:
    # Let's adjust Owen Price to 69 and Nathan Cole to 81 -> 87+64+78+92+72+62+87+81+95+69 = 787 -> Avg = 78.7!
    # >= 85: 87, 92, 87, 95 -> 4 students!
    # F3=Pass(87), F4=Retake(64), F5=Pass(78), F6=Pass(92), F12=Retake(69)
    students[7] = ["Nathan Cole", 79, 82, 82, 81, None, None]
    students[9] = ["Owen Price", 65, 68, 69, 69, None, None]
    for r in students:
        ws.append(r)
    ws["A14"] = "Class Average"
    ws["A15"] = "Honors Count (>=85)"
    _autofit(ws)
    _save(wb, "exam2/P3_Student_Scores.xlsx")

    # --- P4: NovaCare Pharmacy ---
    wb = openpyxl.Workbook()
    ws_cov = wb.active
    ws_cov.title = "Cover"
    ws_cov["A1"] = "NovaCare Pharmacy Catalog"
    ws_cov["A1"].font = TITLE_FONT
    ws_cov["A4"] = "Jump to Products:"
    ws_cov["B4"] = "Open Product List"
    _autofit(ws_cov)

    ws = wb.create_sheet("Products")
    ws.append(["SKU", "ProductName", "Price", "Margin", "Code4", "Category3", "NameLen"])
    prods = [
        ["MED-OTC-1001", "Relief Plus Tab", 12.5, 0.325, None, None, None],  # len=15
        ["MED-RXP-1002", "CardioGuard 10mg", 45.0, 0.412, None, None, None],
        ["MED-VIT-1003", "Daily Vitamin D3", 18.0, 0.285, None, None, None],
        ["MED-VIT-1004", "Omega 3 Softgels", 24.0, 0.350, None, None, None],  # len=16
        ["MED-OTC-1005", "Allergy Clear 24", 15.5, 0.305, None, None, None],
        ["MED-RXP-1006", "GlucoBalance XR", 52.0, 0.440, None, None, None],
        ["MED-OTC-1007", "Cough Relief Gel", 11.0, 0.275, None, None, None],
        ["MED-VIT-1008", "Magnesium Complex", 19.5, 0.318, None, None, None],
        ["MED-OTC-1009", "Sinus Mist Spray", 14.0, 0.290, None, None, None],
        ["MED-RXP-1010", "DermCalm Cream 50", 38.0, 0.395, None, None, None],  # len=17
    ]
    for r in prods:
        ws.append(r)
    _style_header(ws, 1, 7)
    _autofit(ws)
    _save(wb, "exam2/P4_Pharmacy.xlsx")

    # --- P5: UrbanBite Catering ---
    wb = openpyxl.Workbook()
    ws_menu = wb.active
    ws_menu.title = "Menu"
    ws_menu.append(["Dish", "Course", "PricePerGuest"])
    for r in [
        ["Bruschetta Trio", "Starter", 8],
        ["Caesar Salad", "Starter", 7],
        ["Grilled Salmon", "Main", 24],
        ["Herb Chicken", "Main", 19],
        ["Tiramisu Cup", "Dessert", 9],
    ]:
        ws_menu.append(r)
    _style_header(ws_menu, 1, 3)
    _autofit(ws_menu)

    ws_ord = wb.create_sheet("Orders")
    ws_ord.append(["OrderID", "Category", "Item", "Amount", "FullLabel", "StaticAmount"])
    ord_rows = [
        ["UB-01", "Corporate", "Buffet", "=40*30", None, None],   # 1200
        ["UB-02", "Private", "Boxed", "=30*35", None, None],      # 1050
        ["UB-03", "Corporate", "Plated", "=50*40", None, None],   # 2000
        ["UB-04", "Wedding", "Plated", "=37*50", None, None],     # 1850
        ["UB-05", "Charity", "Buffet", "=45*30", None, None],     # 1350
        ["UB-06", "Corporate", "Canapes", "=60*25", None, None],  # 1500
        ["UB-07", "Wedding", "Buffet", "=55*39.0909", None, None],# wait make clean integers!
        ["UB-08", "Gala", "Canapes", "=40*35", None, None],       # 1400
    ]
    # Make clean integers whose average is 1562.5 (sum = 12500):
    # 1200 + 1050 + 2000 + 1850 + 1350 + 1500 + 2150 + 1400 = 12500 -> avg = 1562.5!
    ord_rows[6] = ["UB-07", "Wedding", "Buffet", "=50*43", None, None]  # 2150
    for r in ord_rows:
        ws_ord.append(r)
    _add_table(ws_ord, "CateringOrders", "A1:F9")
    _autofit(ws_ord)

    ws_sum = wb.create_sheet("Summary")
    ws_sum.append(["Quarter", "Revenue"])
    for r in [["Q1", 18500], ["Q2", 24200], ["Q3", 21900], ["Q4", 31400]]:
        ws_sum.append(r)
    _style_header(ws_sum, 1, 2)
    ch = BarChart()
    ch.type = "col"
    ch.title = "Sales"
    ch.add_data(Reference(ws_sum, min_col=2, min_row=1, max_row=5), titles_from_data=True)
    ch.set_categories(Reference(ws_sum, min_col=1, min_row=2, max_row=5))
    ws_sum.add_chart(ch, "D2")
    _autofit(ws_sum)
    _save(wb, "exam2/P5_Catering.xlsx")

    # --- P6: TerraSolar Energy ---
    wb = openpyxl.Workbook()
    wb.properties.creator = "Confidential Analyst"
    wb.properties.title = "Internal Solar Draft"
    wb.properties.subject = "Sensitive Portfolio"
    wb.properties.keywords = "solar,draft,internal"

    ws = wb.active
    ws.title = "Sites"
    ws.append(["SiteID", "State", "Region", "Capacity_kW", "Status", "InstallYear"])
    sites = [
        ["TS-01", "CA", "West", 420, "Active", 2022],
        ["TS-02", "TX", "South", 510, "Active", 2023],
        ["TS-03", "CA", "West", 310, "Maintenance", 2021],
        ["TS-04", "AZ", "West", 390, "Active", 2024],
        ["TS-05", "CA", "West", 540, "Active", 2024],
        ["TS-06", "NV", "West", 280, "Active", 2022],
        ["TS-07", "TX", "South", 460, "Planned", 2025],
        ["TS-08", "CA", "West", 520, "Active", 2025],
        ["TS-09", "CO", "Mountain", 330, "Active", 2023],
        ["TS-10", "CA", "West", 250, "Planned", 2026],
        ["TS-11", "AZ", "West", 410, "Maintenance", 2022],
        ["TS-12", "NV", "West", 360, "Active", 2024],
    ]  # CA + Active: 420 + 540 + 520 = 1480
    for r in sites:
        ws.append(r)
    _style_header(ws, 1, 6)
    ws["H1"] = "CA Active kW"
    ws["H1"].font = BOLD_FONT
    _autofit(ws)
    _save(wb, "exam2/P6_Solar_Projects.xlsx")

    # --- P7: Velocity Motors Fleet ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Fleet"
    ws.append(["VehicleID", "Type", "Driver", "Mileage", "DriverEmail", "LowerEmail", "LimitStatus"])
    fleet = [
        ["VM-01", "Van", "Alex Kim", 18500, "Alex.Kim@Velocity.EXAMPLE", None, None],
        ["VM-02", "Truck", "Maria Cruz", 31200, "MARIA.CRUZ@Velocity.example", None, None],
        ["VM-03", "Sedan", "John Park", 21400, "John.Park@VELOCITY.example", None, None],
        ["VM-04", "SUV", "Sara Chen", 27800, "Sara.Chen@Velocity.Example", None, None],
        ["VM-05", "Van", "Priya Patel", 22100, "PRIYA.PATEL@VELOCITY.EXAMPLE", None, None],
        ["VM-06", "Truck", "Liam Ford", 34600, "Liam.Ford@Velocity.example", None, None],
        ["VM-07", "Sedan", "Noah Ward", 19800, "Noah.Ward@VELOCITY.Example", None, None],
        ["VM-08", "SUV", "Emma Ross", 26500, "EMMA.ROSS@Velocity.example", None, None],
        ["VM-09", "Van", "Omar Diaz", 24300, "Omar.Diaz@Velocity.example", None, None],
        ["VM-10", "Sedan", "David Cho", 20800, "DAVID.CHO@Velocity.EXAMPLE", None, None],
    ]
    # Sum of Mileage: 18500+31200+21400+27800+22100+34600+19800+26500+24300+20800 = 247000
    # J2 = 25000 -> G2=Within(18500), G3=Over(31200), G7=Over(34600), G11=Within(20800)
    for r in fleet:
        ws.append(r)
    _style_header(ws, 1, 7)
    ws["J1"] = "MileageLimit"
    ws["J1"].font = BOLD_FONT
    ws["J2"] = 25000
    _autofit(ws)

    ws_rep = wb.create_sheet("Report")
    ws_rep["A1"] = "Fleet Maintenance Summary"
    ws_rep["A1"].font = TITLE_FONT
    ws_rep["A2"] = "Total Fleet Mileage"
    ws_rep["A5"] = "Vehicle Type"
    ws_rep["B5"] = "Avg Cost"
    _style_header(ws_rep, 5, 2)
    for r in [["Sedan", 620], ["SUV", 890], ["Van", 1140], ["Truck", 1680]]:
        ws_rep.append(r)
    _autofit(ws_rep)

    ws_notes = wb.create_sheet("InternalNotes")
    ws_notes["A1"] = "Confidential internal audit memos — hide before distribution."
    _autofit(ws_notes)
    _save(wb, "exam2/P7_Fleet_Report.xlsx")


# =============================================================================
# PRACTICE EXAM 3 WORKBOOKS
# =============================================================================
def build_exam3() -> None:
    # --- P1: Summit Retail Operations ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Staff"
    ws.append(["EmpID", "MessyName", "Role", "CleanName"])
    staff_rows = [
        ["E101", "  maya   chen  ", "Store Lead", None],
        ["E102", "liam  o'connor ", "Cashier", None],
        ["E103", "  SOFIA   PATEL", "Supervisor", None],
        ["E104", "noah   kim", "Associate", None],
        ["E105", "  AVA  MORALES ", "Associate", None],
        ["E106", "ethan   brooks", "Stock Clerk", None],
        ["E107", " chloe  nguyen ", "Cashier", None],
        ["E108", "mason   diaz", "Supervisor", None],
    ]
    for r in staff_rows:
        ws.append(r)
    _style_header(ws, 1, 4)
    _autofit(ws)
    ws.column_dimensions["D"].width = 14

    ws_con = wb.create_sheet("Contacts")
    ws_con.append(["Location", "SupportEmail", "Portal"])
    ws_con.append(["Seattle HQ", "support@summitretail.example", "Internal"])
    ws_con.append(["Online Help", "https://support.summitretail.example", "Public"])
    ws_con["B3"].hyperlink = "https://support.summitretail.example"
    ws_con["B3"].style = "Hyperlink"
    _style_header(ws_con, 1, 3)
    _autofit(ws_con)
    _save(wb, "exam3/P1_Retail_Ops.xlsx")

    # --- P2: CloudPulse Subscriptions ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Plans"
    ws.append(["PlanID", "Client", "Seats", "MonthlyFee", "Tier"])
    plan_rows = [
        ["PL-01", "NorthStar Labs", 15, 20, "Pro"],
        ["PL-02", "Vanguard Media", 40, 25, "Enterprise"],
        ["PL-03", "Oakwood Clinic", 10, 20, "Starter"],
        ["PL-04", "Beacon Logistics", 50, 30, "Enterprise"],
        ["PL-05", "Redwood Studio", 20, 20, "Pro"],
        ["PL-06", "Harbor Finance", 35, 25, "Enterprise"],
        ["PL-07", "Crest Design", 12, 20, "Starter"],
        ["PL-08", "Atlas Robotics", 45, 30, "Enterprise"],
        ["PL-09", "Maple Retail", 18, 20, "Pro"],
        ["PL-10", "Pacific Bio", 25, 25, "Pro"],
    ]  # Total Seats = 270; AnnualValue max = 50*30*12 = 18000
    for r in plan_rows:
        ws.append(r)
    _add_table(ws, "PlanTbl", "A1:E11")
    _autofit(ws)

    ws_act = wb.create_sheet("ActiveAccounts")
    ws_act.append(["AccountID", "Company", "Seats", "Plan"])
    for r in [
        ["AC-01", "BluePeak Corp", 45, "Pro"],
        ["AC-02", "MetroHealth", 120, "Enterprise"],
        ["AC-03", "Solis Energy", 85, "Pro"],
        ["AC-04", "Summit Bank", 210, "Enterprise"],
        ["AC-05", "Alder Systems", 60, "Starter"],
        ["AC-06", "Orion Freight", 150, "Enterprise"],
        ["AC-07", "Canyon Bio", 95, "Pro"],
        ["AC-08", "Vertex Media", 180, "Enterprise"],
    ]:
        ws_act.append(r)
    _add_table(ws_act, "AcctTbl", "A1:D9")
    _autofit(ws_act)

    ws_sum = wb.create_sheet("Summary")
    ws_sum.append(["Metric", "Value"])
    _style_header(ws_sum, 1, 2)
    ws_sum["A2"] = "Total Plan Seats"
    ws_sum["B2"] = None
    _autofit(ws_sum)
    _save(wb, "exam3/P2_SaaS_Plans.xlsx")

    # --- P3: Meridian HR Analytics ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Employees"
    ws.append(["EmpID", "Department", "Score", "Salary", "Remote", "BonusStatus"])
    emp_rows = [
        ["EMP-01", "Engineering", 92, 110000, "Yes", None],
        ["EMP-02", "Marketing", 88, 78000, "No", None],
        ["EMP-03", "Engineering", "N/A", 95000, "No", None],
        ["EMP-04", "Finance", 79, 86000, "Yes", None],
        ["EMP-05", "Engineering", 86, 120000, "Yes", None],
        ["EMP-06", "Sales", 91, 82000, "Yes", None],
        ["EMP-07", "Marketing", 81, 74000, "Yes", None],
        ["EMP-08", "Engineering", 90, 115000, "Yes", None],
        ["EMP-09", "Finance", "N/A", 84000, "No", None],
        ["EMP-10", "Sales", 84, 79000, "No", None],
        ["EMP-11", "Operations", 87, 92000, "Yes", None],
        ["EMP-12", "Operations", 76, 88000, "No", None],
    ]
    for r in emp_rows:
        ws.append(r)
    _style_header(ws, 1, 6)
    _autofit(ws)

    ws_sum = wb.create_sheet("Summary")
    ws_sum["A1"] = "Metric"
    ws_sum["B1"] = "Value"
    _style_header(ws_sum, 1, 2)
    ws_sum["A2"] = "Numeric Score Count"
    ws_sum["A3"] = "Avg Remote Engineering Salary"
    ws_sum["D1"] = "Departments"
    _autofit(ws_sum)
    _save(wb, "exam3/P3_HR_Analytics.xlsx")

    # --- P4: Crestline Quarterly Budget ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Q1_Budget"
    ws["A1"] = "Crestline Q1 Departmental Budget"
    ws["A1"].font = TITLE_FONT
    ws.merge_cells("A1:E1")
    ws.append(["Department", "ReviewDate", "AllocatedUSD", "Owner", "Notes"])
    _style_header(ws, 2, 5)
    budget_rows = [
        ["Engineering", datetime.date(2026, 1, 15), 145000, "A. Patel", "Approved"],
        ["Marketing", datetime.date(2026, 1, 18), 68500, "M. Brooks", "Approved"],
        ["Operations", datetime.date(2026, 1, 22), 92000, "C. Nguyen", "Approved"],
        ["Finance", datetime.date(2026, 1, 25), 54200, "D. Kim", "Approved"],
        ["Customer Care", datetime.date(2026, 1, 28), 61800, "E. Rossi", "Approved"],
        ["IT Security", datetime.date(2026, 1, 30), 79500, "L. Chen", "Approved"],
    ]
    for r_idx, r in enumerate(budget_rows, 3):
        ws.append(r)
        ws.cell(row=r_idx, column=2).number_format = "mmmm d, yyyy"
    ws["A10"] = "Obsolete Draft Line A"
    ws["C10"] = 1200
    ws["A11"] = "Obsolete Draft Line B"
    ws["C11"] = 800
    ws["A12"] = "Total Reserve"
    ws["A12"].font = BOLD_FONT
    ws["C12"] = 25000
    _autofit(ws)

    for sh_name in ("Q2_Draft", "Q3_Draft"):
        ws_d = wb.create_sheet(sh_name)
        ws_d.append(["Category", "PlannedAmount", "Quarter", "Status"])
        ws_d.append(["Cloud Infrastructure", 48000, sh_name[:2], "Draft"])
        ws_d.append(["Staff Training", 19500, sh_name[:2], "Draft"])
        _style_header(ws_d, 1, 4)
        _autofit(ws_d)
    _save(wb, "exam3/P4_Budget_Prep.xlsx")

    # --- P5: Vertex Quality Assurance ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Batches"
    ws.append(["BatchID", "LotCode", "DefectRate", "PassScore", "OutputUnits"])
    qa_rows = [
        ["B-01", "LOT-10", 0.02, 96, 840],
        ["B-02", "LOT-20", 0.08, 82, 510],
        ["B-03", "LOT-30", 0.01, 99, 980],
        ["B-04", "LOT-10", 0.05, 89, 720],
        ["B-05", "LOT-40", 0.11, 74, 430],
        ["B-06", "LOT-50", 0.03, 94, 890],
        ["B-07", "LOT-60", 0.07, 85, 640],
        ["B-08", "LOT-20", 0.04, 91, 760],
        ["B-09", "LOT-70", 0.12, 72, 420],
        ["B-10", "LOT-80", 0.02, 97, 930],
        ["B-11", "LOT-90", 0.06, 88, 690],
        ["B-12", "LOT-95", 0.09, 79, 550],
    ]
    for r in qa_rows:
        ws.append(r)
    _style_header(ws, 1, 5)
    _autofit(ws)
    _save(wb, "exam3/P5_Quality_Audit.xlsx")

    # --- P6: Lumina Marketing Campaigns ---
    wb = openpyxl.Workbook()
    ws_ch = wb.active
    ws_ch.title = "Channels"
    ws_ch.append(["Quarter", "Email", "Social", "Search"])
    for r in [
        ["Q1", 1000, 1500, 2000],
        ["Q2", 1200, 1600, 2200],
        ["Q3", 1100, 1700, 2100],
        ["Q4", 1400, 1900, 2500],
    ]:  # Total B2:D5 = 20200
        ws_ch.append(r)
    _style_header(ws_ch, 1, 4)
    ch1 = BarChart()
    ch1.type = "col"
    ch1.title = "Campaign Spend by Channel"
    ch1.add_data(Reference(ws_ch, min_col=2, max_col=4, min_row=1, max_row=5), titles_from_data=True)
    ch1.set_categories(Reference(ws_ch, min_col=1, min_row=2, max_row=5))
    ws_ch.add_chart(ch1, "F2")
    _autofit(ws_ch)

    ws_gr = wb.create_sheet("Growth")
    ws_gr.append(["Quarter", "Revenue", "Profit", "", "Metric", "Value"])
    for r in [
        ["Q1", 42000, 12000],
        ["Q2", 48000, 15500],
        ["Q3", 53000, 17200],
        ["Q4", 64000, 22400],
    ]:
        ws_gr.append(r)
    ws_gr["E2"] = "Total Channel Spend"
    ws_gr["F2"] = None
    _style_header(ws_gr, 1, 3)
    ch2 = BarChart()
    ch2.type = "col"
    ch2.title = "Quarterly Growth"
    ch2.add_data(Reference(ws_gr, min_col=2, min_row=1, max_row=5), titles_from_data=True)
    ch2.set_categories(Reference(ws_gr, min_col=1, min_row=2, max_row=5))
    ws_gr.add_chart(ch2, "E5")
    _autofit(ws_gr)
    _save(wb, "exam3/P6_Marketing_Charts.xlsx")

    # --- P7: HarborLine Supply Chain ---
    wb = openpyxl.Workbook()
    wb.properties.creator = "Supply Draft"
    wb.properties.title = "HarborLine Draft"
    wb.properties.subject = "Internal Logistics"

    ws_reg = wb.active
    ws_reg.title = "Regions"
    ws_reg.append(["Region", "Air", "Sea"])
    for r in [
        ["North", 120, 340],
        ["South", 95, 280],
        ["East", 160, 410],
        ["West", 140, 360],
    ]:
        ws_reg.append(r)
    _style_header(ws_reg, 1, 3)
    _autofit(ws_reg)

    ws_mod = wb.create_sheet("Modes")
    ws_mod.append(["Mode", "Shipments"])
    for r in [["Ocean", 520], ["Air", 210], ["Rail", 165], ["Truck", 305]]:
        ws_mod.append(r)
    _style_header(ws_mod, 1, 2)
    _autofit(ws_mod)

    ws_ord = wb.create_sheet("Orders")
    ws_ord.append(["OrderID", "Region", "WeightKg", "Carrier", "PriorityFlag"])
    for r in [
        ["HL-101", "Express", 180, "AeroJet", None],
        ["HL-102", "Standard", 240, "BlueSea", None],
        ["HL-103", "Standard", 620, "BlueSea", None],
        ["HL-104", "Express", 540, "AeroJet", None],
        ["HL-105", "Standard", 310, "RailLink", None],
        ["HL-106", "Express", 95, "AeroJet", None],
        ["HL-107", "Standard", 780, "BlueSea", None],
        ["HL-108", "Standard", 495, "RailLink", None],
    ]:
        ws_ord.append(r)
    _style_header(ws_ord, 1, 5)
    ws_ord["A2"].comment = Comment("Check priority cutoff.", "LogisticsLead")
    ws_ord["D4"].comment = Comment("Confirm carrier slot.", "LogisticsLead")
    _autofit(ws_ord)

    ws_aud = wb.create_sheet("SampleAudit")
    ws_aud["A1"] = "AuditTicketID"
    _style_header(ws_aud, 1, 1)
    _autofit(ws_aud)
    _save(wb, "exam3/P7_Supply_Chain.xlsx")


# =============================================================================
# PRACTICE EXAM 4 WORKBOOKS
# =============================================================================
def build_exam4() -> None:
    # --- P1: NorthPort Warehouse Ops ---
    wb = openpyxl.Workbook()
    ws_rec = wb.active
    ws_rec.title = "Receiving"
    ws_rec["A1"] = "NorthPort Warehouse — Incoming Restock Log"
    ws_rec["A1"].font = TITLE_FONT
    ws_rec["A2"] = "Import CSV records starting at cell A4."
    _autofit(ws_rec)

    ws_inv = wb.create_sheet("Inventory")
    ws_inv.append(["SKU", "Product", "OnHand", "Location", "ReorderMin", "Supplier"])
    for i in range(1, 9):
        ws_inv.append([f"NP-{200+i}", f"Hardware Item {i}", i * 25, f"Bay-{i}", 30, f"Vendor-{i%3+1}"])
    _style_header(ws_inv, 1, 6)
    _autofit(ws_inv)

    ws_tmp = wb.create_sheet("TempNotes")
    ws_tmp["A1"] = "Temporary scratch notes — delete this worksheet."
    _autofit(ws_tmp)

    ws_old = wb.create_sheet("SheetOld")
    ws_old.append(["ArchiveDate", "Note"])
    ws_old.append(["2026-01-01", "Baseline audit archive"])
    _style_header(ws_old, 1, 2)
    _autofit(ws_old)

    ws_sum = wb.create_sheet("Summary")
    ws_sum["A1"] = "NorthPort Operations Summary"
    ws_sum["A1"].font = TITLE_FONT
    ws_sum["A3"] = "Operations Email:"
    ws_sum["B3"] = "ops@northport.example"
    _autofit(ws_sum)
    _save(wb, "exam4/P1_Warehouse_Ops.xlsx")

    csv_path = TEMPLATE_DIR / "exam4" / "P1_Restock.csv"
    csv_path.parent.mkdir(parents=True, exist_ok=True)
    csv_path.write_text(
        "ItemCode,ItemName,Qty,Aisle\n"
        "WH-201,Pallet Jack,6,A1\n"
        "WH-202,Safety Vest,40,B3\n"
        "WH-203,Barcode Scanner,12,C2\n"
        "WH-204,Stretch Wrap,30,A4\n"
        "WH-205,Thermal Labels,80,C1\n",
        encoding="utf-8",
    )

    # --- P2: ClearView Clinic Scheduling ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Patients"
    ws.append(["PatientCode", "PatientName", "VisitType", "WaitMinutes", "PriorityNote", "Provider"])
    p_rows = [
        [412, "Hannah Ward", "Checkup", 25, "Routine", "Dr. Cho"],
        [1085, "David Cole", "Follow-up", 45, "Urgent Follow-up", "Dr. Patel"],
        [73, "Chloe Kim", "Lab", 55, "Standard", "Dr. Lin"],
        [2190, "Ryan Ortiz", "Triage", 18, "Urgent Lab", "Dr. Cho"],
        [504, "Maya Singh", "Checkup", 35, "Routine", "Dr. Patel"],
        [88, "Liam Ford", "Consult", 62, "Routine", "Dr. Lin"],
        [3015, "Sophia Diaz", "Triage", 48, "Urgent Consult", "Dr. Cho"],
        [619, "Noah Brooks", "Lab", 22, "Standard", "Dr. Patel"],
        [42, "Ava Meyer", "Checkup", 58, "Routine", "Dr. Lin"],
        [1540, "Ethan Ross", "Follow-up", 70, "Follow-up", "Dr. Cho"],
    ]
    for r in p_rows:
        ws.append(r)
    _autofit(ws)

    ws_vit = wb.create_sheet("Vitals")
    ws_vit.append(["PatientID", "Q1_BP", "Q2_BP", "Q3_BP", "Q4_BP", "Trend"])
    for idx, vals in enumerate([
        [118, 122, 119, 121],
        [130, 128, 134, 126],
        [114, 112, 116, 115],
        [140, 136, 132, 129],
        [120, 124, 122, 125],
        [116, 118, 115, 117],
        [135, 138, 131, 133],
        [122, 119, 121, 120],
    ], 1):
        ws_vit.append([f"P-0{idx}"] + vals + [None])
    _style_header(ws_vit, 1, 6)
    _autofit(ws_vit)
    _save(wb, "exam4/P2_Clinic_Schedule.xlsx")

    # --- P3: PineStreet Bookstore Catalog ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Catalog"
    ws.append(["BookID", "Title", "Genre", "Format", "Price", "Sold"])
    books = [
        ["BK-01", "Guide to SQL", "Tech", "Paperback", 28, 120],
        ["BK-02", "Learn Python Fast", "Tech", "Hardcover", 42, 95],
        ["BK-03", "Alpine Trails", "Travel", "Paperback", 22, 60],
        ["BK-04", "Guide to Python", "Tech", "Paperback", 34, 140],
        ["BK-05", "Nordic Baking", "Cooking", "Hardcover", 38, 85],
        ["BK-06", "Desert Stars", "Travel", "Hardcover", 45, 40],
        ["BK-07", "Python Data Lab", "Tech", "eBook", 29, 160],
        ["BK-08", "Guide to Baking", "Cooking", "Paperback", 24, 110],
        ["BK-09", "Modern Pastry", "Cooking", "Paperback", 26, 75],
        ["BK-10", "Coastal Walks", "Travel", "Paperback", 19, 90],
        ["BK-11", "Python Automation", "Tech", "Hardcover", 49, 130],
        ["BK-12", "Garden Basics", "Lifestyle", "Paperback", 18, 55],
    ]  # Min Price = 18; Total Sold = 1160; Guide* Sold = 370; *Python* Count = 4
    for r in books:
        ws.append(r)
    _style_header(ws, 1, 6)
    _autofit(ws)

    ws_k = wb.create_sheet("KPIs")
    ws_k.append(["Metric", "Value"])
    _style_header(ws_k, 1, 2)
    ws_k["A2"] = "Guide Books Sold"
    ws_k["A3"] = "Python Titles Count"
    _autofit(ws_k)
    _save(wb, "exam4/P3_Bookstore_Catalog.xlsx")

    # --- P4: Starlight Event Ticketing ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Tickets"
    ws.append(["OrderID", "Event", "Status", "Spend", "Tier", "ActiveFlag"])
    t_rows = [
        ["TK-01", "Gala Night", "Confirmed", 560, None, None],
        ["TK-02", "Jazz Live", "Cancelled", 180, None, None],
        ["TK-03", "Tech Summit", "Confirmed", 320, None, None],
        ["TK-04", "Film Fest", "Confirmed", 120, None, None],
        ["TK-05", "Symphony", "Confirmed", 640, None, None],
        ["TK-06", "Food Expo", "Cancelled", 240, None, None],
        ["TK-07", "Art Show", "Confirmed", 150, None, None],
        ["TK-08", "Design Conf", "Confirmed", 450, None, None],
        ["TK-09", "Comedy Hour", "Pending", 90, None, None],
        ["TK-10", "Opera Gala", "Confirmed", 510, None, None],
    ]  # [150, 450] count = 5
    for r in t_rows:
        ws.append(r)
    _style_header(ws, 1, 6)
    _autofit(ws)

    ws_b = wb.create_sheet("BatchIDs")
    ws_b["A1"] = "BatchCode"
    _style_header(ws_b, 1, 1)
    _autofit(ws_b)

    ws_s = wb.create_sheet("Summary")
    ws_s.append(["Metric", "Value"])
    _style_header(ws_s, 1, 2)
    ws_s["A2"] = "Mid-Range Orders (150-450)"
    _autofit(ws_s)

    ws_a = wb.create_sheet("Archive")
    ws_a.append(["Code", "Item", "Year", "", "KeepNote"])
    _style_header(ws_a, 1, 5)
    for i in range(1, 6):
        ws_a.append([f"AR-{i}", f"Legacy Event {i}", 2020 + i, None, f"Keep-{i}"])
    _autofit(ws_a)
    _save(wb, "exam4/P4_Event_Tickets.xlsx")

    # --- P5: IronPeak Manufacturing KPIs ---
    wb = openpyxl.Workbook()
    ws_l = wb.active
    ws_l.title = "Lines"
    ws_l.append(["Plant", "Line", "Shift", "Output", "LineCode"])
    for r in [
        ["P1", "L1", "D", 420, None],
        ["P2", "L1", "N", 380, None],
        ["P1", "L2", "D", 510, None],
        ["P3", "L1", "D", 290, None],
        ["P1", "L3", "N", 470, None],
        ["P2", "L2", "D", 410, None],
        ["P3", "L2", "N", 350, None],
        ["P1", "L4", "D", 600, None],
    ]:  # P1 output sum = 2000
        ws_l.append(r)
    _style_header(ws_l, 1, 5)
    _autofit(ws_l)

    ws_q = wb.create_sheet("Quality")
    ws_q.append(["SampleID", "Score"])
    for i, sc in enumerate([94, 88, 72, 96, 81, 68, 91, 85, 79, 98, 75, 89, 92, 65, 84], 1):
        ws_q.append([f"Q-{i:02d}", sc])
    _style_header(ws_q, 1, 2)
    _autofit(ws_q)

    ws_leg = wb.create_sheet("LegacyCF")
    ws_leg.append(["Col1", "Col2", "Col3", "Col4"])
    for i in range(1, 10):
        ws_leg.append([i * 10, i * 20, i * 30, i * 40])
    _style_header(ws_leg, 1, 4)
    ws_leg.conditional_formatting.add(
        "A2:D10",
        CellIsRule(operator="greaterThan", formula=["0"], fill=PatternFill("solid", fgColor="FFF2CC")),
    )
    _autofit(ws_leg)

    ws_r = wb.create_sheet("Rates")
    ws_r.append(["ShiftA", "ShiftB", "ShiftC", "ShiftD"])
    ws_r.append([45, 52, 48, 55])
    _style_header(ws_r, 1, 4)
    _autofit(ws_r)

    ws_sum = wb.create_sheet("Summary")
    ws_sum.append(["Metric", "Value"])
    _style_header(ws_sum, 1, 2)
    ws_sum["A2"] = "Plant P1 Output"
    ws_sum["A4"] = "Transposed Shift Rates"
    ws_sum["A4"].font = BOLD_FONT
    _autofit(ws_sum)
    _save(wb, "exam4/P5_Manufacturing_KPIs.xlsx")

    # --- P6: AeroGrid Energy Trends ---
    wb = openpyxl.Workbook()
    ws_out = wb.active
    ws_out.title = "Output"
    ws_out.append(["Month", "Solar_MWh", "Wind_MWh", "Trend"])
    for r in [
        ["Jan", 210, 340, None],
        ["Feb", 250, 320, None],
        ["Mar", 310, 360, None],
        ["Apr", 380, 310, None],
        ["May", 420, 290, None],
        ["Jun", 460, 275, None],
    ]:
        ws_out.append(r)
    _style_header(ws_out, 1, 4)
    _autofit(ws_out)

    ws_eff = wb.create_sheet("Efficiency")
    ws_eff.append(["TempC", "EfficiencyPct"])
    for r in [[15, 92], [18, 94], [22, 95], [25, 93], [28, 90], [32, 87], [36, 83], [40, 79]]:
        ws_eff.append(r)
    _style_header(ws_eff, 1, 2)
    _autofit(ws_eff)

    ws_dc = wb.create_sheet("DraftChart")
    ws_dc.append(["Year", "Capacity_MW"])
    for r in [["2023", 120], ["2024", 180], ["2025", 260], ["2026", 350]]:
        ws_dc.append(r)
    _style_header(ws_dc, 1, 2)
    ch = BarChart()
    ch.type = "col"
    ch.title = "Grid Storage Capacity"
    ch.legend.position = "r"
    ch.add_data(Reference(ws_dc, min_col=2, min_row=1, max_row=5), titles_from_data=True)
    ch.set_categories(Reference(ws_dc, min_col=1, min_row=2, max_row=5))
    ws_dc.add_chart(ch, "D2")
    _autofit(ws_dc)

    ws_dash = wb.create_sheet("Dashboard")
    ws_dash["A1"] = "AeroGrid Storage Dashboard"
    ws_dash["A1"].font = TITLE_FONT
    _autofit(ws_dash)
    _save(wb, "exam4/P6_Energy_Charts.xlsx")

    # --- P7: Meridian Global Sales Review ---
    wb = openpyxl.Workbook()
    ws_d = wb.active
    ws_d.title = "Deals"
    ws_d.append(["DealID", "Region", "Product", "Amount", "Stage"])
    for r in [
        ["DL-01", "EMEA", "Cloud", 24000, "Won"],
        ["DL-02", "APAC", "Analytics", 35000, "Won"],
        ["DL-03", "AMER", "Security", 18000, "Won"],
        ["DL-04", "APAC", "Cloud", 46000, "Won"],
        ["DL-05", "EMEA", "Security", 29000, "Won"],
        ["DL-06", "AMER", "Analytics", 31000, "Won"],
        ["DL-07", "EMEA", "Cloud", 15000, "Won"],
        ["DL-08", "APAC", "Security", 50000, "Won"],
        ["DL-09", "AMER", "Cloud", 22000, "Won"],
        ["DL-10", "EMEA", "Analytics", 36000, "Won"],
    ]:  # Deals >= 30000 after appending DL-11 (42000): (35k+46k+31k+50k+36k+42k)/6 = 40000
        ws_d.append(r)
    _add_table(ws_d, "DealTbl", "A1:E11")
    _autofit(ws_d)

    ws_ex = wb.create_sheet("Executive")
    ws_ex["A1"] = "Meridian Global Sales KPIs"
    ws_ex["A1"].font = TITLE_FONT
    ws_ex["A2"] = "Avg Large Deal (>= 30,000)"
    ws_ex["B2"] = None
    ws_ex["A4"] = "Prepared by Global Revenue Operations"
    ws_ex["B4"] = "Confidential Executive Summary"
    _autofit(ws_ex)
    _save(wb, "exam4/P7_Global_Sales.xlsx")


# =============================================================================
# SKILL REVIEW — HIGH-TRAP MO-210 WORKBOOKS
# =============================================================================
def build_skill_review() -> None:
    # --- SR1: Formula Traps ---
    wb = openpyxl.Workbook()
    ws_rnd = wb.active
    ws_rnd.title = "RandomIDs"
    ws_rnd["A1"] = "SampleID"
    _style_header(ws_rnd, 1, 1)

    ws_dep = wb.create_sheet("Departments")
    ws_dep.append(["EmpID", "Department", "Region", "Bonus", "UniqueDepts"])
    dep_rows = [
        ["E01", "Engineering", "North", 650, None],
        ["E02", "Marketing", "South", 450, None],
        ["E03", "Engineering", "North", 500, None],
        ["E04", "Finance", "East", 700, None],
        ["E05", "Marketing", "North", 480, None],
        ["E06", "Operations", "North", 800, None],
        ["E07", "Finance", "North", 550, None],
        ["E08", "Engineering", "West", 620, None],
        ["E09", "Operations", "South", 510, None],
        ["E10", "Marketing", "North", 300, None],
        ["E11", "Finance", "West", 600, None],
        ["E12", "Engineering", "East", 720, None],
    ]  # North AND Bonus >= 500: E01(650), E03(500), E06(800), E07(550) => 4!
    for r in dep_rows:
        ws_dep.append(r)
    _style_header(ws_dep, 1, 5)
    ws_dep["H1"] = "North >= 500 Count"
    ws_dep["H1"].font = BOLD_FONT
    _autofit(ws_dep)

    ws_mat = wb.create_sheet("Matrix")
    ws_mat.append(["x", 10, 20, 30, 40])
    for val in [1, 2, 3, 4]:
        ws_mat.append([val, None, None, None, None])
    _style_header(ws_mat, 1, 5)
    _autofit(ws_mat)

    ws_cod = wb.create_sheet("Codes")
    ws_cod.append(["Country", "City", "Seq", "Note", "CombinedCode"])
    for r in [
        ["US", "NY", "01", "Main", None],
        ["UK", None, "02", "Remote", None],
        ["CA", "TOR", "03", "Branch", None],
        ["DE", None, "04", "Remote", None],
        ["JP", "TYO", "05", "Main", None],
    ]:
        ws_cod.append(r)
    _style_header(ws_cod, 1, 5)
    _autofit(ws_cod)
    _save(wb, "skill_review/SR1_Formula_Traps.xlsx")

    # --- SR2: Table Traps ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Q4"
    ws["A1"] = "Q4 Regional Sales Summary"
    ws["A1"].font = TITLE_FONT
    ws.cell(row=4, column=1, value="SaleID")
    ws.cell(row=4, column=2, value="Region")
    ws.cell(row=4, column=3, value="Rep")
    ws.cell(row=4, column=4, value="Quarter")
    ws.cell(row=4, column=5, value="Amount")
    _style_header(ws, 4, 5)
    q4_rows = [
        ["S01", "West", "Ana", "Q4", 1800],
        ["S02", "East", "Ben", "Q4", 1200],
        ["S03", "North", "Cara", "Q4", 2100],
        ["S04", "East", "Dan", "Q4", 1900],
        ["S05", "West", "Eva", "Q4", 1500],
        ["S06", "North", "Finn", "Q4", 1400],
        ["S07", "West", "Gina", "Q4", 2200],
        ["S08", "East", "Hugo", "Q4", 1600],
        ["S09", "North", "Iris", "Q4", 1150],
    ]  # Sum = 14850 -> Avg = 1650.0!
    for i, r in enumerate(q4_rows, 5):
        for j, v in enumerate(r, 1):
            ws.cell(row=i, column=j, value=v)
    _autofit(ws)

    ws_dup = wb.create_sheet("Dedupe")
    ws_dup.append(["OrderID", "Region", "Channel", "Total"])
    dup_rows = [
        ["ORD-1", "East", "Web", 500],
        ["ORD-1", "East", "Phone", 500],   # Duplicate on OrderID + Region -> removed
        ["ORD-1", "West", "Web", 500],     # Different Region -> KEPT!
        ["ORD-2", "North", "Web", 700],
        ["ORD-2", "North", "Store", 750],  # Duplicate on OrderID + Region -> removed
        ["ORD-3", "South", "Web", 620],
        ["ORD-4", "East", "Store", 410],
        ["ORD-5", "West", "Phone", 830],
        ["ORD-6", "North", "Web", 910],
    ]  # 7 unique (OrderID, Region) rows remain!
    for r in dup_rows:
        ws_dup.append(r)
    _add_table(ws_dup, "OrderLog", "A1:D10")
    _autofit(ws_dup)

    ws_leg = wb.create_sheet("LegacyData")
    ws_leg.append(["LegacyID", "System", "Year"])
    ws_leg.append(["L01", "ERP-v1", 2018])
    ws_leg.append(["L02", "ERP-v2", 2019])
    ws_leg.append(["L03", "CRM-v1", 2020])
    _add_table(ws_leg, "OldTable", "A1:C4")
    _autofit(ws_leg)
    _save(wb, "skill_review/SR2_Table_Traps.xlsx")

    # --- SR3: Workbook & Print Traps ---
    wb = openpyxl.Workbook()
    ws_led = wb.active
    ws_led.title = "Ledger"
    ws_led["A1"] = "General Financial Ledger — FY2026"
    ws_led["A1"].font = TITLE_FONT
    ws_led.append(["EntryID", "Account", "Dept", "Debit", "Credit", "Balance"])
    _style_header(ws_led, 2, 6)
    for i in range(1, 17):
        ws_led.append([f"GL-{i:03d}", f"Acct-{100+i}", "Finance" if i % 2 else "Ops", i * 150, i * 100, i * 50])
    _autofit(ws_led)

    ws_aud = wb.create_sheet("Audit")
    ws_aud.append(["CheckItem", "Owner", "Result"])
    ws_aud.append(["Cash Reconciliation", "Controller", "Verified"])
    ws_aud.append(["Inventory Count", "Auditor", "Verified"])
    ws_aud["B2"].comment = Comment("Double-check bank statement", "AuditLead")
    ws_aud["C3"].comment = Comment("Signed off on Friday", "AuditLead")
    _autofit(ws_aud)

    ws_conf = wb.create_sheet("Confidential")
    ws_conf.append(["Executive Bonus Pool", 125000])
    ws_conf.sheet_state = "hidden"
    _autofit(ws_conf)
    _save(wb, "skill_review/SR3_Workbook_Traps.xlsx")

    # --- SR4: Visual Traps ---
    wb = openpyxl.Workbook()
    ws_rev = wb.active
    ws_rev.title = "Revenue"
    ws_rev.append(["Branch", "GrossRevenue", "OperatingCost", "NetProfit"])
    for r in [
        ["Austin", 140000, 92000, 48000],
        ["Boston", 165000, 112000, 53000],
        ["Chicago", 152000, 108000, 44000],
        ["Denver", 128000, 86000, 42000],
        ["Miami", 174000, 115000, 59000],
        ["Seattle", 160000, 99000, 61000],
    ]:
        ws_rev.append(r)
    _style_header(ws_rev, 1, 4)
    _autofit(ws_rev)

    ws_met = wb.create_sheet("Metrics")
    ws_met.append(["Store", "NPS_Score", "Region", "Tier"])
    for i, score in enumerate([72, 85, 64, 91, 78, 88, 69, 94, 75, 83], 1):
        ws_met.append([f"Store-{i:02d}", score, "North" if i % 2 else "South", "A" if score >= 80 else "B"])
    _style_header(ws_met, 1, 4)
    # Row 13 formatted note to Clear Formats
    for c_idx, txt in enumerate(["Summary", "Verified", "Q4", "Ready"], 1):
        cell = ws_met.cell(row=13, column=c_idx, value=txt)
        cell.fill = PatternFill("solid", fgColor="FCE4D6")
        cell.font = Font(name="Calibri", size=12, bold=True, color="833C0C")
    _autofit(ws_met)

    ws_var = wb.create_sheet("Variance")
    ws_var.append(["Product", "Q1_Var", "Q2_Var", "Q3_Var", "WinLoss"])
    for r in [
        ["Alpha", 12, -5, 18, None],
        ["Beta", -8, -3, 10, None],
        ["Gamma", 15, 9, -4, None],
        ["Delta", -2, 14, 11, None],
        ["Epsilon", 6, -12, -7, None],
        ["Zeta", 20, 8, 5, None],
        ["Eta", -10, 4, -2, None],
        ["Theta", 9, -1, 13, None],
    ]:
        ws_var.append(r)
    _style_header(ws_var, 1, 5)
    _autofit(ws_var)
    _save(wb, "skill_review/SR4_Visual_Traps.xlsx")


def generate_all(template_dir: Path | None = None) -> Path:
    global TEMPLATE_DIR
    if template_dir is not None:
        TEMPLATE_DIR = Path(template_dir)
    build_exam1()
    build_exam2()
    build_exam3()
    build_exam4()
    build_skill_review()
    return TEMPLATE_DIR


if __name__ == "__main__":
    generate_all()
