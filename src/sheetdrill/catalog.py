"""
Complete MO-210 (Microsoft Excel Microsoft 365 Apps Associate) Exam Catalog.
All content, prompts, step-by-step hints, and rubric descriptions are 100% English.
"""

from __future__ import annotations

DOMAINS = {
    "D1": "Manage Worksheets and Workbooks",
    "D2": "Manage Data Cells and Ranges",
    "D3": "Manage Tables and Table Data",
    "D4": "Perform Operations by Using Formulas and Functions",
    "D5": "Manage Charts",
}


def _task(
    task_id: str,
    domain: str,
    prompt: str,
    help_steps: list[str],
    checks: list[dict],
) -> dict:
    return {
        "id": task_id,
        "domain": domain,
        "prompt": prompt,
        "help_steps": help_steps,
        "checks": checks,
    }


EXAMS: list[dict] = [
    # =========================================================================
    # PRACTICE EXAM 1 — 7 Projects x 5 Tasks = 35 Tasks (50 minutes)
    # =========================================================================
    {
        "id": "practice_exam_1",
        "title": "Excel 365 Practice Exam 1",
        "subtitle": "Full MO-210 Simulation • 7 Projects • 35 Tasks",
        "duration_minutes": 50,
        "passing_score": 700,
        "description": (
            "Comprehensive Timed multi-project exam covering all five MO-210 domains: "
            "CSV import, named ranges, tables, conditional logic, sparklines, charts, and print setup."
        ),
        "projects": [
            {
                "id": "e1_p1",
                "title": "Project 1: Cascade Adventure Tours",
                "workbook": "exam1/P1_Adventure_Tours.xlsx",
                "extra_files": ["exam1/P1_NewBookings.csv"],
                "overview": (
                    "You manage bookings and pricing for Cascade Adventure Tours. "
                    "Import new booking records, organize the workbook, define a named range, "
                    "compute summary statistics, and configure print settings."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D1",
                        "On the 'Imported' worksheet, import the comma-delimited data from 'P1_NewBookings.csv' "
                        "(located in the Project Folder) starting at cell A1, keeping the first row as column headers.",
                        [
                            "Click 'Open Project Folder' on the exam bar to note the folder path.",
                            "In Excel, select the 'Imported' worksheet and click cell A1.",
                            "Go to Data > From Text/CSV, select 'P1_NewBookings.csv', and click Import.",
                            "Confirm Delimiter is Comma, then click Load > Load To... > Existing worksheet: =$A$1 (or copy/paste CSV data starting at A1).",
                        ],
                        [
                            {
                                "type": "data_import",
                                "sheet": "Imported",
                                "min_rows": 6,
                                "min_cols": 4,
                                "expected_tokens": ["BK101", "Kayak", "BK105"],
                                "desc": "Imported CSV data from P1_NewBookings.csv starting at A1 on 'Imported'",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D1",
                        "Change the tab color of the 'Summary' worksheet to Blue (any Blue theme or standard color) "
                        "and move 'Summary' so that it is the first worksheet in the workbook.",
                        [
                            "Right-click the 'Summary' worksheet tab > Tab Color > select a Blue color.",
                            "Drag the 'Summary' tab all the way to the left so it becomes the first tab.",
                        ],
                        [
                            {
                                "type": "sheet_index",
                                "sheet": "Summary",
                                "index": 0,
                                "desc": "'Summary' worksheet is the first tab in the workbook",
                            },
                            {
                                "type": "sheet_tab_color",
                                "sheet": "Summary",
                                "color_family": "blue",
                                "desc": "'Summary' tab color is set to Blue",
                            },
                        ],
                    ),
                    _task(
                        "T3",
                        "D2",
                        "On the 'Tours' worksheet, define the cell range C2:C11 as a named range named 'TourPrices'.",
                        [
                            "Select the 'Tours' worksheet and highlight cells C2:C11.",
                            "Click inside the Name Box (to the left of the Formula Bar), type TourPrices, and press Enter.",
                            "Alternatively: Formulas > Define Name > Name: TourPrices, Refers to: =Tours!$C$2:$C$11.",
                        ],
                        [
                            {
                                "type": "named_range",
                                "name": "TourPrices",
                                "sheet": "Tours",
                                "range": "C2:C11",
                                "desc": "Named range 'TourPrices' refers to Tours!C2:C11",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D4",
                        "On the 'Summary' worksheet, in cell B4, enter a formula using the AVERAGE function "
                        "and the 'TourPrices' named range to calculate the average tour price.",
                        [
                            "Go to the 'Summary' worksheet and select cell B4.",
                            "Type =AVERAGE(TourPrices) and press Enter.",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Summary",
                                "cell": "B4",
                                "must_contain": ["AVERAGE", "TOURPRICES"],
                                "expected_value": 245.0,
                                "tol": 0.5,
                                "desc": "Cell Summary!B4 uses =AVERAGE(TourPrices) returning 245",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "Configure the 'Tours' worksheet to print in Landscape orientation and scale the sheet "
                        "to Fit All Columns on One Page.",
                        [
                            "Select the 'Tours' worksheet.",
                            "Go to Page Layout > Orientation > Landscape.",
                            "In Page Layout > Scale to Fit group, set Width to '1 page' and leave Height as 'Automatic'.",
                        ],
                        [
                            {
                                "type": "page_setup",
                                "sheet": "Tours",
                                "orientation": "landscape",
                                "fit_width": 1,
                                "fit_to_page": True,
                                "desc": "'Tours' page setup is Landscape and Fit Width = 1 page",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e1_p2",
                "title": "Project 2: Pacific Roasters Coffee",
                "workbook": "exam1/P2_Coffee_Sales.xlsx",
                "extra_files": [],
                "overview": (
                    "You are analyzing Q1 specialty coffee sales for Pacific Roasters. "
                    "Convert sales data into a formatted Excel Table, configure a Total Row, "
                    "compute multi-criteria KPIs, and create a regional column chart."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D3",
                        "On the 'Q1_Sales' worksheet, convert the range A3:F18 into an Excel Table with headers "
                        "and rename the table to 'CoffeeOrders'.",
                        [
                            "On 'Q1_Sales', select A3:F18.",
                            "Go to Insert > Table, verify 'My table has headers' is checked, and click OK.",
                            "On the Table Design tab, change Table Name (top-left) to CoffeeOrders and press Enter.",
                        ],
                        [
                            {
                                "type": "table",
                                "sheet": "Q1_Sales",
                                "name": "CoffeeOrders",
                                "ref_start": "A3",
                                "desc": "Table 'CoffeeOrders' exists on 'Q1_Sales' starting at A3",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D3",
                        "Apply 'Blue, Table Style Medium 9' (TableStyleMedium9) to the 'CoffeeOrders' table "
                        "and enable the 'First Column' Table Style Option.",
                        [
                            "Click anywhere inside the CoffeeOrders table.",
                            "On Table Design > Table Styles, select Blue, Table Style Medium 9.",
                            "In Table Style Options, check 'First Column'.",
                        ],
                        [
                            {
                                "type": "table_style",
                                "sheet": "Q1_Sales",
                                "name": "CoffeeOrders",
                                "style_name": "TableStyleMedium9",
                                "first_column": True,
                                "desc": "CoffeeOrders uses TableStyleMedium9 with First Column enabled",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D3",
                        "Enable the Total Row for the 'CoffeeOrders' table and ensure the 'Revenue' column (F19) "
                        "calculates the SUM of all revenue.",
                        [
                            "Click inside CoffeeOrders > Table Design > check 'Total Row'.",
                            "Click cell F19, open its dropdown arrow, and select Sum.",
                        ],
                        [
                            {
                                "type": "table_total_row",
                                "sheet": "Q1_Sales",
                                "name": "CoffeeOrders",
                                "total_cell": "F19",
                                "subtotal_code": "109",
                                "expected_value": 15990.0,
                                "tol": 1.0,
                                "desc": "CoffeeOrders Total Row enabled with SUM in F19 (= 15,990)",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D4",
                        "On the 'KPIs' worksheet, in cell B3, use the SUMIFS function to calculate total Revenue "
                        "(Q1_Sales!F4:F18) where Region (Q1_Sales!B4:B18) is 'West' and Roast (Q1_Sales!C4:C18) is 'Dark'.",
                        [
                            "Go to the 'KPIs' worksheet and click cell B3.",
                            "Enter =SUMIFS(Q1_Sales!F4:F18,Q1_Sales!B4:B18,\"West\",Q1_Sales!C4:C18,\"Dark\") "
                            "(or use structured table references like CoffeeOrders[Revenue]).",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "KPIs",
                                "cell": "B3",
                                "must_contain": ["SUMIFS"],
                                "expected_value": 4520.0,
                                "tol": 1.0,
                                "desc": "KPIs!B3 uses SUMIFS for West + Dark roast (= 4,520)",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D5",
                        "On the 'KPIs' worksheet, create a Clustered Column chart using the data in A7:B11. "
                        "Change the chart title to 'Regional Revenue' and display Data Labels.",
                        [
                            "On 'KPIs', select A7:B11.",
                            "Go to Insert > Insert Column or Bar Chart > Clustered Column.",
                            "Click the chart title and type Regional Revenue.",
                            "Click the '+' (Chart Elements) button on the chart and check 'Data Labels'.",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "KPIs",
                                "chart_type": "col",
                                "title": "Regional Revenue",
                                "data_labels": True,
                                "desc": "Clustered Column chart titled 'Regional Revenue' with Data Labels on 'KPIs'",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e1_p3",
                "title": "Project 3: MetroTech Inventory",
                "workbook": "exam1/P3_Tech_Inventory.xlsx",
                "extra_files": [],
                "overview": (
                    "Prepare the annual hardware inventory report for MetroTech. "
                    "Add visual trend sparklines, conditional formatting, reorder logic, "
                    "deduplicate the supplier list, and update workbook metadata."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D2",
                        "On the 'Stock' worksheet, insert Line Sparklines in cells G2:G9 showing the quarterly "
                        "trend from C2:F9, and display the High Point marker on the sparklines.",
                        [
                            "Select cells G2:G9 on 'Stock'.",
                            "Go to Insert > Sparklines > Line.",
                            "Set Data Range to C2:F9 and Location Range to $G$2:$G$9, then click OK.",
                            "On the Sparkline tab (Show group), check 'High Point'.",
                        ],
                        [
                            {
                                "type": "sparkline",
                                "sheet": "Stock",
                                "spark_type": "line",
                                "location": "G2:G9",
                                "high_point": True,
                                "desc": "Line Sparklines in G2:G9 with High Point enabled",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D2",
                        "On the 'Stock' worksheet, apply a Highlight Cells conditional formatting rule to H2:H9 "
                        "so that cells Greater Than 500 are formatted with Green Fill with Dark Green Text.",
                        [
                            "Select H2:H9 on 'Stock'.",
                            "Go to Home > Conditional Formatting > Highlight Cells Rules > Greater Than...",
                            "Enter 500, select 'Green Fill with Dark Green Text', and click OK.",
                        ],
                        [
                            {
                                "type": "conditional_formatting",
                                "sheet": "Stock",
                                "range": "H2:H9",
                                "rule_type": "cellIs",
                                "operator": "greaterThan",
                                "formula_contains": "500",
                                "desc": "Greater Than 500 Conditional Formatting applied to Stock!H2:H9",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D4",
                        "On the 'Stock' worksheet, in cell I2, enter a formula using the IF function that displays "
                        "'Reorder' if H2 is less than 100, and 'OK' otherwise. Copy the formula down through I9.",
                        [
                            "Select cell I2 on 'Stock'.",
                            "Type =IF(H2<100,\"Reorder\",\"OK\") and press Enter.",
                            "Use the Fill Handle to copy the formula down from I2 through I9.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Stock",
                                "cells": ["I2", "I3", "I4", "I5", "I6", "I7", "I8", "I9"],
                                "must_contain": ["IF"],
                                "expected_values": ["OK", "Reorder", "OK", "Reorder", "OK", "OK", "Reorder", "OK"],
                                "desc": "IF formulas in Stock!I2:I9 correctly return 'Reorder' (<100) or 'OK'",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D3",
                        "On the 'Suppliers' worksheet, remove duplicate records from the 'SupplierTbl' table "
                        "based ONLY on the 'SupplierID' column.",
                        [
                            "Click anywhere inside the SupplierTbl table on 'Suppliers'.",
                            "Go to Table Design > Remove Duplicates (or Data > Remove Duplicates).",
                            "Click 'Unselect All', check ONLY 'SupplierID', and click OK.",
                        ],
                        [
                            {
                                "type": "row_count_nonempty",
                                "sheet": "Suppliers",
                                "col": "A",
                                "start_row": 2,
                                "expected_count": 6,
                                "desc": "Duplicate SupplierID rows removed (6 unique suppliers remain)",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "Set the workbook's built-in Title property to 'MetroTech Annual Inventory' "
                        "and the Subject property to 'Operations'.",
                        [
                            "Go to File > Info > Properties (on the right panel).",
                            "Click 'Show All Properties' if Subject is not visible.",
                            "Type MetroTech Annual Inventory in Title and Operations in Subject.",
                        ],
                        [
                            {
                                "type": "workbook_property",
                                "prop": "title",
                                "expected": "MetroTech Annual Inventory",
                                "desc": "Workbook Title property is 'MetroTech Annual Inventory'",
                            },
                            {
                                "type": "workbook_property",
                                "prop": "subject",
                                "expected": "Operations",
                                "desc": "Workbook Subject property is 'Operations'",
                            },
                        ],
                    ),
                ],
            },
            {
                "id": "e1_p4",
                "title": "Project 4: Apex Fitness Membership",
                "workbook": "exam1/P4_Fitness_Club.xlsx",
                "extra_files": [],
                "overview": (
                    "Clean up the member directory for Apex Fitness. Use text functions to generate "
                    "full names and member prefixes, style headers, freeze rows, and add a web hyperlink."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D4",
                        "On the 'Members' worksheet, in cells D2:D11, use the CONCAT or TEXTJOIN function "
                        "to combine FirstName (B2) and LastName (C2) separated by a single space.",
                        [
                            "Select cell D2 on 'Members'.",
                            "Type =CONCAT(B2,\" \",C2) or =TEXTJOIN(\" \",TRUE,B2,C2) and press Enter.",
                            "Fill the formula down through D11.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Members",
                                "cells": ["D2", "D3", "D4", "D11"],
                                "must_contain_any": ["CONCAT", "TEXTJOIN"],
                                "expected_values": ["Liam Nguyen", "Emma Tran", "Noah Le", "Mia Bui"],
                                "desc": "D2:D11 combines FirstName and LastName with space using CONCAT/TEXTJOIN",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D4",
                        "On the 'Members' worksheet, in cells E2:E11, use a formula with UPPER and LEFT "
                        "to extract the first 3 characters of MemberCode (A2) in all uppercase letters.",
                        [
                            "Select cell E2 on 'Members'.",
                            "Type =UPPER(LEFT(A2,3)) and press Enter.",
                            "Fill down through E11.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Members",
                                "cells": ["E2", "E3", "E11"],
                                "must_contain": ["UPPER", "LEFT"],
                                "expected_values": ["APX", "VIP", "STD"],
                                "desc": "E2:E11 uses UPPER(LEFT(...)) returning 3-letter uppercase prefixes",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D2",
                        "On the 'Members' worksheet, enable Wrap Text on cells A1:G1 and apply the 'Heading 1' "
                        "Cell Style to A1:G1.",
                        [
                            "Select A1:G1 on 'Members'.",
                            "On the Home tab, click Wrap Text.",
                            "In Home > Styles > Cell Styles, choose 'Heading 1'.",
                        ],
                        [
                            {
                                "type": "cell_wrap_and_style",
                                "sheet": "Members",
                                "cells": ["A1", "D1", "G1"],
                                "wrap_text": True,
                                "style_contains": "Heading 1",
                                "desc": "Members!A1:G1 has Wrap Text enabled and Heading 1 style applied",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D1",
                        "On the 'Members' worksheet, freeze Row 1 so that column headers remain visible when scrolling.",
                        [
                            "Select the 'Members' worksheet.",
                            "Go to View > Freeze Panes > Freeze Top Row.",
                        ],
                        [
                            {
                                "type": "freeze_panes",
                                "sheet": "Members",
                                "expected": "A2",
                                "desc": "Top row (Row 1) is frozen on 'Members' (freeze_panes = A2)",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "On the 'Overview' worksheet, add a hyperlink to cell B2 that links to "
                        "'https://www.apexfitness.example'.",
                        [
                            "Select cell B2 on the 'Overview' worksheet.",
                            "Press Ctrl+K (or go to Insert > Link).",
                            "In the Address field, type https://www.apexfitness.example and click OK.",
                        ],
                        [
                            {
                                "type": "hyperlink",
                                "sheet": "Overview",
                                "cell": "B2",
                                "target_contains": "apexfitness.example",
                                "desc": "Hyperlink in Overview!B2 points to https://www.apexfitness.example",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e1_p5",
                "title": "Project 5: GreenLeaf Landscaping",
                "workbook": "exam1/P5_Landscaping.xlsx",
                "extra_files": [],
                "overview": (
                    "Finalize project cost estimates for GreenLeaf Landscaping. Transpose service rates, "
                    "apply absolute tax references, count project statuses, and relocate a summary chart."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D2",
                        "Copy cells A2:E2 on the 'Rates' worksheet and paste them transposed into cells A2:A6 "
                        "on the 'Estimates' worksheet.",
                        [
                            "On 'Rates', select A2:E2 and press Ctrl+C.",
                            "Switch to 'Estimates', click cell A2.",
                            "Go to Home > Paste dropdown > Transpose (or Paste Special > Transpose > OK).",
                        ],
                        [
                            {
                                "type": "cells_exact",
                                "sheet": "Estimates",
                                "expected": {
                                    "A2": "Lawn Care",
                                    "A3": "Tree Pruning",
                                    "A4": "Irrigation",
                                    "A5": "Stone Patio",
                                    "A6": "Lighting",
                                },
                                "desc": "Rates!A2:E2 pasted transposed into Estimates!A2:A6",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D4",
                        "On the 'Projects' worksheet, in cells E2:E11, enter a formula that multiplies Hours (C2) "
                        "by Rate (D2) and by the tax multiplier in cell H2, using an absolute reference to H2.",
                        [
                            "Select cell E2 on 'Projects'.",
                            "Type =C2*D2*$H$2 and press Enter.",
                            "Copy the formula down through E11.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Projects",
                                "cells": ["E2", "E5", "E11"],
                                "must_contain": ["$H$2"],
                                "expected_values": [1296.0, 2268.0, 1620.0],
                                "tol": 0.5,
                                "desc": "Projects!E2:E11 uses absolute reference $H$2 and computes taxed totals",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D4",
                        "On the 'Projects' worksheet, in cell H5, use the COUNTIF function to count how many "
                        "projects in F2:F11 have the status 'Completed'.",
                        [
                            "Select cell H5 on 'Projects'.",
                            "Type =COUNTIF(F2:F11,\"Completed\") and press Enter.",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Projects",
                                "cell": "H5",
                                "must_contain": ["COUNTIF"],
                                "expected_value": 6,
                                "tol": 0.01,
                                "desc": "Projects!H5 uses COUNTIF returning 6 completed projects",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D4",
                        "On the 'Projects' worksheet, in cell H6, use the COUNTBLANK function to count "
                        "the number of empty cells in the Notes column (G2:G11).",
                        [
                            "Select cell H6 on 'Projects'.",
                            "Type =COUNTBLANK(G2:G11) and press Enter.",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Projects",
                                "cell": "H6",
                                "must_contain": ["COUNTBLANK"],
                                "expected_value": 4,
                                "tol": 0.01,
                                "desc": "Projects!H6 uses COUNTBLANK returning 4 empty note cells",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D5",
                        "Move the existing chart on the 'Projects' worksheet to its own new Chart Sheet named 'ProjectChart'.",
                        [
                            "Click the chart on the 'Projects' worksheet.",
                            "Go to Chart Design > Move Chart.",
                            "Select 'New sheet', type ProjectChart, and click OK.",
                        ],
                        [
                            {
                                "type": "chartsheet_exists",
                                "name": "ProjectChart",
                                "desc": "Chart moved to a dedicated Chart Sheet named 'ProjectChart'",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e1_p6",
                "title": "Project 6: Horizon University Courses",
                "workbook": "exam1/P6_University.xlsx",
                "extra_files": [],
                "overview": (
                    "Prepare the semester course catalog for Horizon University. Sort course records, "
                    "convert an archive table to a normal range, configure print area and repeating headers, "
                    "clear stray formatting, and unhide enrollment statistics."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D3",
                        "On the 'Courses' worksheet, sort the 'CourseList' table first by 'Department' (A to Z), "
                        "and then by 'Credits' (Largest to Smallest).",
                        [
                            "Click inside the CourseList table on 'Courses'.",
                            "Go to Data > Sort.",
                            "First level: Sort by Department, Order A to Z.",
                            "Click Add Level: Then by Credits, Order Largest to Smallest, then click OK.",
                        ],
                        [
                            {
                                "type": "sorted_check",
                                "sheet": "Courses",
                                "start_row": 2,
                                "end_row": 13,
                                "keys": [("C", False), ("D", True)],
                                "desc": "CourseList sorted by Department (A-Z), then Credits (Largest to Smallest)",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D3",
                        "On the 'Archive' worksheet, convert the 'OldCourses' table to a normal cell range "
                        "while keeping all data and formatting.",
                        [
                            "Click inside the OldCourses table on the 'Archive' worksheet.",
                            "Go to Table Design > Tools > Convert to Range, then click Yes.",
                        ],
                        [
                            {
                                "type": "table_absent",
                                "sheet": "Archive",
                                "name": "OldCourses",
                                "keep_cell": "A2",
                                "desc": "OldCourses converted to a normal range on 'Archive' with data preserved",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D1",
                        "On the 'Courses' worksheet, set the Print Area to A1:E13 and configure Row 1 "
                        "to repeat at the top of every printed page.",
                        [
                            "Select A1:E13 on 'Courses', then go to Page Layout > Print Area > Set Print Area.",
                            "Click Page Layout > Print Titles.",
                            "In 'Rows to repeat at top', enter $1:$1 and click OK.",
                        ],
                        [
                            {
                                "type": "page_setup",
                                "sheet": "Courses",
                                "print_area": "A1:E13",
                                "print_title_rows": "1:1",
                                "desc": "'Courses' Print Area = A1:E13 and Print Title Rows = 1:1",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D2",
                        "On the 'Courses' worksheet, clear ONLY the formatting from cells G2:G5 "
                        "(keep the cell values intact).",
                        [
                            "Select G2:G5 on 'Courses'.",
                            "Go to Home > Editing > Clear dropdown > Clear Formats.",
                        ],
                        [
                            {
                                "type": "clear_formats",
                                "sheet": "Courses",
                                "cells": ["G2", "G3", "G4", "G5"],
                                "desc": "Formatting cleared from Courses!G2:G5 while values remain intact",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "Unhide the hidden worksheet named 'EnrollmentStats'.",
                        [
                            "Right-click any visible worksheet tab and choose Unhide...",
                            "Select 'EnrollmentStats' and click OK.",
                        ],
                        [
                            {
                                "type": "sheet_state",
                                "sheet": "EnrollmentStats",
                                "state": "visible",
                                "desc": "'EnrollmentStats' worksheet is visible (unhidden)",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e1_p7",
                "title": "Project 7: Skyline Retail Analytics",
                "workbook": "exam1/P7_Retail_Analytics.xlsx",
                "extra_files": [],
                "overview": (
                    "Polish the executive retail dashboard for Skyline Retail. Add high/low KPIs, "
                    "format currency, update chart layout and accessibility text, remove obsolete "
                    "conditional formatting, and clean up review comments."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D4",
                        "On the 'Dashboard' worksheet, enter a formula in B2 using MAX to find the highest monthly "
                        "sales in Monthly!B2:B13, and in B3 using MIN to find the lowest monthly sales in Monthly!B2:B13.",
                        [
                            "On 'Dashboard', select B2 and enter =MAX(Monthly!B2:B13).",
                            "Select B3 and enter =MIN(Monthly!B2:B13).",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Dashboard",
                                "cell": "B2",
                                "must_contain": ["MAX"],
                                "expected_value": 98500.0,
                                "tol": 1.0,
                                "desc": "Dashboard!B2 uses MAX returning 98,500",
                            },
                            {
                                "type": "cell_formula",
                                "sheet": "Dashboard",
                                "cell": "B3",
                                "must_contain": ["MIN"],
                                "expected_value": 41200.0,
                                "tol": 1.0,
                                "desc": "Dashboard!B3 uses MIN returning 41,200",
                            },
                        ],
                    ),
                    _task(
                        "T2",
                        "D2",
                        "On the 'Monthly' worksheet, format cells B2:B13 as Currency with 0 decimal places.",
                        [
                            "Select B2:B13 on 'Monthly'.",
                            "Open Format Cells (Ctrl+1) > Number tab > Currency > Decimal places: 0 > OK.",
                        ],
                        [
                            {
                                "type": "number_format",
                                "sheet": "Monthly",
                                "cells": ["B2", "B7", "B13"],
                                "kind": "currency_0",
                                "desc": "Monthly!B2:B13 formatted as Currency with 0 decimal places",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D5",
                        "On the 'Dashboard' worksheet, position the existing chart's Legend at the Bottom "
                        "and set the chart's Alt Text description to 'Monthly retail sales trend for 2026'.",
                        [
                            "Click the chart on 'Dashboard' > click '+' (Chart Elements) > Legend arrow > Bottom.",
                            "Right-click the chart border > View Alt Text (or Format > Alt Text).",
                            "Type: Monthly retail sales trend for 2026",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Dashboard",
                                "legend_pos": "b",
                                "alt_text": "Monthly retail sales trend for 2026",
                                "desc": "Dashboard chart legend at Bottom with required Alt Text",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D2",
                        "On the 'Monthly' worksheet, remove all Conditional Formatting rules from cells C2:C13.",
                        [
                            "Select C2:C13 on 'Monthly'.",
                            "Go to Home > Conditional Formatting > Clear Rules > Clear Rules from Selected Cells.",
                        ],
                        [
                            {
                                "type": "no_conditional_formatting",
                                "sheet": "Monthly",
                                "range": "C2:C13",
                                "desc": "All Conditional Formatting rules removed from Monthly!C2:C13",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "Delete all comments and notes from the 'Dashboard' worksheet.",
                        [
                            "On 'Dashboard', go to Review > Notes / Comments (or right-click cells with red/purple indicators).",
                            "Delete every comment/note on the 'Dashboard' worksheet.",
                        ],
                        [
                            {
                                "type": "no_comments",
                                "sheet": "Dashboard",
                                "desc": "No comments or notes remain on 'Dashboard'",
                            }
                        ],
                    ),
                ],
            },
        ],
    },
    # =========================================================================
    # PRACTICE EXAM 2 — 7 Projects x 5 Tasks = 35 Tasks (50 minutes)
    # =========================================================================
    {
        "id": "practice_exam_2",
        "title": "Excel 365 Practice Exam 2",
        "subtitle": "Full MO-210 Simulation • 7 Projects • 35 Tasks",
        "duration_minutes": 50,
        "passing_score": 700,
        "description": (
            "Second full-length MO-210 exam featuring tab-delimited TXT import, SEQUENCE, "
            "AVERAGEIF/SUMIF/SUMIFS, table filtering, RIGHT/MID/LEN/TEXTJOIN, custom footers, and document inspection."
        ),
        "projects": [
            {
                "id": "e2_p1",
                "title": "Project 1: BlueWave Logistics",
                "workbook": "exam2/P1_Logistics.xlsx",
                "extra_files": ["exam2/P1_Shipments.txt"],
                "overview": (
                    "Manage shipment logs for BlueWave Logistics. Import tab-delimited data, generate "
                    "a numeric sequence with Microsoft 365's SEQUENCE function, count dispatches, "
                    "adjust print gridlines/centering, and back up the summary sheet."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D1",
                        "On the 'RawImport' worksheet, import the tab-delimited text from 'P1_Shipments.txt' "
                        "(located in the Project Folder) starting at cell A1, keeping headers in row 1.",
                        [
                            "Click 'Open Project Folder' to locate 'P1_Shipments.txt'.",
                            "In Excel, select 'RawImport' > A1 > Data > From Text/CSV > select P1_Shipments.txt.",
                            "Confirm Delimiter is Tab, then Load To Existing worksheet =$A$1.",
                        ],
                        [
                            {
                                "type": "data_import",
                                "sheet": "RawImport",
                                "min_rows": 6,
                                "min_cols": 4,
                                "expected_tokens": ["SHP-01", "Seattle", "SHP-05"],
                                "desc": "Tab-delimited data from P1_Shipments.txt imported on 'RawImport'",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D2",
                        "On the 'Rates' worksheet, in cell A2, use the SEQUENCE function to generate "
                        "the numbers 1 through 10 down column A (A2:A11).",
                        [
                            "Select cell A2 on the 'Rates' worksheet.",
                            "Type =SEQUENCE(10) and press Enter.",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Rates",
                                "cell": "A2",
                                "must_contain": ["SEQUENCE"],
                                "expected_value": 1,
                                "tol": 0.01,
                                "desc": "Rates!A2 uses SEQUENCE(10)",
                            },
                            {
                                "type": "cells_exact",
                                "sheet": "Rates",
                                "expected": {"A2": 1, "A6": 5, "A11": 10},
                                "desc": "Rates!A2:A11 spills sequential numbers 1..10",
                            },
                        ],
                    ),
                    _task(
                        "T3",
                        "D4",
                        "On the 'Summary' worksheet, in cell C2, use the COUNTA function to count all "
                        "non-empty shipment IDs in Dispatch!A2:A16.",
                        [
                            "Select C2 on 'Summary'.",
                            "Type =COUNTA(Dispatch!A2:A16) and press Enter.",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Summary",
                                "cell": "C2",
                                "must_contain": ["COUNTA"],
                                "expected_value": 13,
                                "tol": 0.01,
                                "desc": "Summary!C2 uses COUNTA returning 13 non-empty IDs",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D1",
                        "On the 'Dispatch' worksheet, configure Gridlines to print and center the page "
                        "Horizontally when printed.",
                        [
                            "Select the 'Dispatch' worksheet.",
                            "Go to Page Layout > Sheet Options > under Gridlines, check 'Print'.",
                            "Open Page Setup dialog (Page Layout > Margins > Custom Margins) > check 'Horizontally' > OK.",
                        ],
                        [
                            {
                                "type": "page_setup",
                                "sheet": "Dispatch",
                                "print_gridlines": True,
                                "center_horizontal": True,
                                "desc": "'Dispatch' configured to Print Gridlines and Center Horizontally",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "Create a copy of the 'Summary' worksheet, place it as the last worksheet in the workbook, "
                        "and rename the copy to 'Summary_Backup'.",
                        [
                            "Right-click the 'Summary' tab > Move or Copy...",
                            "Select '(move to end)', check 'Create a copy', and click OK.",
                            "Rename the new worksheet tab to Summary_Backup.",
                        ],
                        [
                            {
                                "type": "sheet_index",
                                "sheet": "Summary_Backup",
                                "index": -1,
                                "desc": "'Summary_Backup' exists as the last worksheet",
                            },
                            {
                                "type": "sheet_exists",
                                "sheet": "Summary",
                                "desc": "Original 'Summary' worksheet is still preserved",
                            },
                        ],
                    ),
                ],
            },
            {
                "id": "e2_p2",
                "title": "Project 2: Solstice Hotel Group",
                "workbook": "exam2/P2_Hotel_Bookings.xlsx",
                "extra_files": [],
                "overview": (
                    "Analyze guest reservations for Solstice Hotel Group. Structure reservations as a table, "
                    "filter for Suites, compute conditional averages and sums, and visualize bookings by room type."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D3",
                        "On the 'Bookings' worksheet, convert A1:G16 into an Excel Table named 'GuestBookings' "
                        "and apply 'Blue, Table Style Medium 2' (TableStyleMedium2).",
                        [
                            "Select A1:G16 on 'Bookings' > Insert > Table > OK.",
                            "On Table Design, set Table Name to GuestBookings.",
                            "Choose Table Style Medium 2.",
                        ],
                        [
                            {
                                "type": "table_style",
                                "sheet": "Bookings",
                                "name": "GuestBookings",
                                "style_name": "TableStyleMedium2",
                                "desc": "Table 'GuestBookings' created with TableStyleMedium2",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D3",
                        "On the 'Bookings' worksheet, filter the 'GuestBookings' table so that only rows "
                        "where RoomType is 'Suite' are displayed.",
                        [
                            "Click the filter dropdown arrow on the 'RoomType' header (C1).",
                            "Uncheck '(Select All)', check ONLY 'Suite', and click OK.",
                        ],
                        [
                            {
                                "type": "filter_active",
                                "sheet": "Bookings",
                                "filter_value": "Suite",
                                "desc": "GuestBookings filtered to show only RoomType = 'Suite'",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D4",
                        "On the 'Metrics' worksheet, in cell B2, use AVERAGEIF to calculate the average "
                        "NightlyRate (Bookings!E2:E16) where RoomType (Bookings!C2:C16) is 'Deluxe'.",
                        [
                            "Select B2 on 'Metrics'.",
                            "Enter =AVERAGEIF(Bookings!C2:C16,\"Deluxe\",Bookings!E2:E16).",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Metrics",
                                "cell": "B2",
                                "must_contain": ["AVERAGEIF"],
                                "expected_value": 226.0,
                                "tol": 1.0,
                                "desc": "Metrics!B2 uses AVERAGEIF for Deluxe rooms (= 226)",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D4",
                        "On the 'Metrics' worksheet, in cell B3, use SUMIF to calculate total TotalCharge "
                        "(Bookings!G2:G16) for bookings where Nights (Bookings!D2:D16) is greater than 3.",
                        [
                            "Select B3 on 'Metrics'.",
                            "Enter =SUMIF(Bookings!D2:D16,\">3\",Bookings!G2:G16).",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Metrics",
                                "cell": "B3",
                                "must_contain": ["SUMIF"],
                                "expected_value": 10040.0,
                                "tol": 1.0,
                                "desc": "Metrics!B3 uses SUMIF for Nights > 3 (= 10,040)",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D5",
                        "On the 'Metrics' worksheet, create a 2-D Pie chart from A6:B9. Set the chart title "
                        "to 'Bookings by Room Type' and enable Data Labels.",
                        [
                            "Select A6:B9 on 'Metrics'.",
                            "Go to Insert > Pie Chart > 2-D Pie.",
                            "Change the title to Bookings by Room Type.",
                            "Click '+' (Chart Elements) > check 'Data Labels'.",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Metrics",
                                "chart_type": "pie",
                                "title": "Bookings by Room Type",
                                "data_labels": True,
                                "desc": "2-D Pie chart titled 'Bookings by Room Type' with Data Labels on 'Metrics'",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e2_p3",
                "title": "Project 3: BrightPath Academy",
                "workbook": "exam2/P3_Student_Scores.xlsx",
                "extra_files": [],
                "overview": (
                    "Finalize student assessment grades for BrightPath Academy. Format the title banner, "
                    "add visual Data Bars, calculate pass/fail status, summarize performance, and insert Column Sparklines."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D2",
                        "On the 'Grades' worksheet, Merge & Center cells A1:G1 and set the height of Row 1 to 30.",
                        [
                            "Select A1:G1 on 'Grades' > Home > Merge & Center.",
                            "Right-click the Row 1 header > Row Height > enter 30 > OK.",
                        ],
                        [
                            {
                                "type": "merged_and_height",
                                "sheet": "Grades",
                                "merge_range": "A1:G1",
                                "row": 1,
                                "height": 30.0,
                                "tol": 1.5,
                                "desc": "Grades!A1:G1 merged & centered with Row 1 height = 30",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D2",
                        "On the 'Grades' worksheet, apply a Data Bars conditional formatting rule "
                        "(any Fill style/color) to cells E3:E12.",
                        [
                            "Select E3:E12 on 'Grades'.",
                            "Go to Home > Conditional Formatting > Data Bars > select any Data Bar style.",
                        ],
                        [
                            {
                                "type": "conditional_formatting",
                                "sheet": "Grades",
                                "range": "E3:E12",
                                "rule_type": "dataBar",
                                "desc": "Data Bars conditional formatting applied to Grades!E3:E12",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D4",
                        "On the 'Grades' worksheet, in cells F3:F12, enter an IF formula that displays "
                        "'Pass' if the score in E3 is greater than or equal to 70, and 'Retake' otherwise.",
                        [
                            "Select F3 on 'Grades'.",
                            "Type =IF(E3>=70,\"Pass\",\"Retake\") and press Enter.",
                            "Fill down through F12.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Grades",
                                "cells": ["F3", "F4", "F5", "F6", "F12"],
                                "must_contain": ["IF"],
                                "expected_values": ["Pass", "Retake", "Pass", "Pass", "Retake"],
                                "desc": "IF formulas in Grades!F3:F12 return 'Pass' (>=70) or 'Retake'",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D4",
                        "On the 'Grades' worksheet, in cell B14, use AVERAGE to calculate the mean score of E3:E12. "
                        "In cell B15, use COUNTIF to count how many scores in E3:E12 are >= 85.",
                        [
                            "In B14, enter =AVERAGE(E3:E12).",
                            "In B15, enter =COUNTIF(E3:E12,\">=85\").",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Grades",
                                "cell": "B14",
                                "must_contain": ["AVERAGE"],
                                "expected_value": 78.7,
                                "tol": 0.2,
                                "desc": "Grades!B14 uses AVERAGE returning 78.7",
                            },
                            {
                                "type": "cell_formula",
                                "sheet": "Grades",
                                "cell": "B15",
                                "must_contain": ["COUNTIF"],
                                "expected_value": 4,
                                "tol": 0.01,
                                "desc": "Grades!B15 uses COUNTIF returning 4 scores >= 85",
                            },
                        ],
                    ),
                    _task(
                        "T5",
                        "D2",
                        "On the 'Grades' worksheet, insert Column Sparklines in cells G3:G12 using data from B3:D12.",
                        [
                            "Select G3:G12 on 'Grades'.",
                            "Go to Insert > Sparklines > Column.",
                            "Set Data Range to B3:D12 and Location Range to $G$3:$G$12 > OK.",
                        ],
                        [
                            {
                                "type": "sparkline",
                                "sheet": "Grades",
                                "spark_type": "column",
                                "location": "G3:G12",
                                "desc": "Column Sparklines inserted in Grades!G3:G12",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e2_p4",
                "title": "Project 4: NovaCare Pharmacy",
                "workbook": "exam2/P4_Pharmacy.xlsx",
                "extra_files": [],
                "overview": (
                    "Parse pharmaceutical SKU codes for NovaCare Pharmacy using text functions, "
                    "format profit margins, and link the cover sheet to the product table."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D4",
                        "On the 'Products' worksheet, in cells E2:E11, use the RIGHT function to extract "
                        "the last 4 characters of SKU (column A).",
                        [
                            "Select E2 on 'Products'.",
                            "Type =RIGHT(A2,4) and press Enter, then fill down through E11.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Products",
                                "cells": ["E2", "E5", "E11"],
                                "must_contain": ["RIGHT"],
                                "expected_values": ["1001", "1004", "1010"],
                                "desc": "Products!E2:E11 uses RIGHT(A2,4) extracting 4-digit codes",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D4",
                        "On the 'Products' worksheet, in cells F2:F11, use the MID function to extract "
                        "3 characters starting at character position 5 of SKU (column A).",
                        [
                            "Select F2 on 'Products'.",
                            "Type =MID(A2,5,3) and press Enter, then fill down through F11.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Products",
                                "cells": ["F2", "F5", "F11"],
                                "must_contain": ["MID"],
                                "expected_values": ["OTC", "VIT", "RXP"],
                                "desc": "Products!F2:F11 uses MID(A2,5,3) extracting category codes",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D4",
                        "On the 'Products' worksheet, in cells G2:G11, use the LEN function to display "
                        "the character length of ProductName (column B).",
                        [
                            "Select G2 on 'Products'.",
                            "Type =LEN(B2) and press Enter, then fill down through G11.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Products",
                                "cells": ["G2", "G5", "G11"],
                                "must_contain": ["LEN"],
                                "expected_values": [15, 16, 17],
                                "tol": 0.01,
                                "desc": "Products!G2:G11 uses LEN(B2) returning name lengths",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D2",
                        "On the 'Products' worksheet, format the Margin values in D2:D11 as Percentage "
                        "with 1 decimal place (e.g., 32.5%).",
                        [
                            "Select D2:D11 on 'Products'.",
                            "Press Ctrl+1 > Number tab > Percentage > Decimal places: 1 > OK.",
                        ],
                        [
                            {
                                "type": "number_format",
                                "sheet": "Products",
                                "cells": ["D2", "D6", "D11"],
                                "kind": "percent_1",
                                "desc": "Products!D2:D11 formatted as Percentage with 1 decimal place",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "On the 'Cover' worksheet, add a hyperlink to cell B4 that links to cell A1 "
                        "on the 'Products' worksheet.",
                        [
                            "Select B4 on 'Cover' and press Ctrl+K (Insert > Link).",
                            "Choose 'Place in This Document' on the left.",
                            "Select 'Products', keep cell reference as A1, and click OK.",
                        ],
                        [
                            {
                                "type": "hyperlink",
                                "sheet": "Cover",
                                "cell": "B4",
                                "target_contains": "Products!A1",
                                "desc": "Hyperlink in Cover!B4 jumps to Products!A1",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e2_p5",
                "title": "Project 5: UrbanBite Catering",
                "workbook": "exam2/P5_Catering.xlsx",
                "extra_files": [],
                "overview": (
                    "Prepare catering order summaries for UrbanBite. Insert menu spacing rows, "
                    "paste formula results as static values, combine labels with TEXTJOIN, configure "
                    "table totals, and update a quarterly chart."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D2",
                        "On the 'Menu' worksheet, insert 2 blank rows above Row 4 (so that the item currently "
                        "in A4 moves down to A6).",
                        [
                            "On 'Menu', drag across row headers 4 and 5 to select 2 rows.",
                            "Right-click the selection and choose Insert.",
                        ],
                        [
                            {
                                "type": "cells_exact",
                                "sheet": "Menu",
                                "expected": {"A4": None, "A5": None, "A6": "Grilled Salmon"},
                                "desc": "2 blank rows inserted above Row 4 on 'Menu' ('Grilled Salmon' now at A6)",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D2",
                        "On the 'Orders' worksheet, copy cells D2:D9 and paste ONLY their Values into cells F2:F9.",
                        [
                            "Select D2:D9 on 'Orders' and press Ctrl+C.",
                            "Select cell F2 > Home > Paste dropdown > Values (Paste Values).",
                        ],
                        [
                            {
                                "type": "values_not_formulas",
                                "sheet": "Orders",
                                "cells": ["F2", "F5", "F9"],
                                "expected_values": [1200, 1850, 1400],
                                "tol": 0.5,
                                "desc": "Orders!F2:F9 contains pasted static values matching D2:D9 (no formulas)",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D4",
                        "On the 'Orders' worksheet, in cells E2:E9, use TEXTJOIN with delimiter ', ' "
                        "(comma followed by space, ignoring empty cells) to combine B2 and C2.",
                        [
                            "Select E2 on 'Orders'.",
                            "Enter =TEXTJOIN(\", \",TRUE,B2,C2) and fill down through E9.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Orders",
                                "cells": ["E2", "E5", "E9"],
                                "must_contain": ["TEXTJOIN"],
                                "expected_values": ["Corporate, Buffet", "Wedding, Plated", "Gala, Canapes"],
                                "desc": "Orders!E2:E9 uses TEXTJOIN(', ', TRUE, B2, C2)",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D3",
                        "On the 'Orders' worksheet, enable the Total Row on the 'CateringOrders' table "
                        "and configure cell D10 to calculate the AVERAGE of the Amount column.",
                        [
                            "Click inside CateringOrders > Table Design > check 'Total Row'.",
                            "Click cell D10, click its dropdown arrow, and choose Average.",
                        ],
                        [
                            {
                                "type": "table_total_row",
                                "sheet": "Orders",
                                "name": "CateringOrders",
                                "total_cell": "D10",
                                "subtotal_code": "101",
                                "expected_value": 1562.5,
                                "tol": 1.0,
                                "desc": "CateringOrders Total Row enabled with AVERAGE in D10 (= 1,562.5)",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D5",
                        "On the 'Summary' worksheet, change the existing chart type to a Line chart, "
                        "change its title to 'Quarterly Catering Sales', and add Alt Text "
                        "'Quarterly catering revenue line chart'.",
                        [
                            "Click the chart on 'Summary' > Chart Design > Change Chart Type > Line > OK.",
                            "Edit the chart title to Quarterly Catering Sales.",
                            "Right-click the chart > View Alt Text > type Quarterly catering revenue line chart.",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Summary",
                                "chart_type": "line",
                                "title": "Quarterly Catering Sales",
                                "alt_text": "Quarterly catering revenue line chart",
                                "desc": "Summary chart changed to Line with updated title and Alt Text",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e2_p6",
                "title": "Project 6: TerraSolar Energy",
                "workbook": "exam2/P6_Solar_Projects.xlsx",
                "extra_files": [],
                "overview": (
                    "Prepare the solar site portfolio for external sharing. Add dynamic page footers, "
                    "freeze rows and columns, angle headers, sum capacity with SUMIFS, and strip personal metadata."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D1",
                        "On the 'Sites' worksheet, add a custom Footer displaying the Page Number in the "
                        "center section and the Sheet Name in the right section.",
                        [
                            "Select 'Sites' > Page Layout > Page Setup dialog launcher > Header/Footer tab > Custom Footer...",
                            "Click Center section > click Insert Page Number (&[Page]).",
                            "Click Right section > click Insert Sheet Name (&[Tab]) > OK > OK.",
                        ],
                        [
                            {
                                "type": "footer_check",
                                "sheet": "Sites",
                                "center_contains": "&P",
                                "right_contains": "&A",
                                "desc": "'Sites' footer has Page Number (&P) in center and Sheet Name (&A) on right",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D1",
                        "On the 'Sites' worksheet, freeze both Row 1 and Column A simultaneously.",
                        [
                            "Select cell B2 on 'Sites'.",
                            "Go to View > Freeze Panes > Freeze Panes.",
                        ],
                        [
                            {
                                "type": "freeze_panes",
                                "sheet": "Sites",
                                "expected": "B2",
                                "desc": "Row 1 and Column A frozen on 'Sites' (freeze_panes = B2)",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D2",
                        "On the 'Sites' worksheet, set the text orientation of cells A1:F1 to Angle Counterclockwise (45 degrees).",
                        [
                            "Select A1:F1 on 'Sites'.",
                            "Go to Home > Alignment > Orientation dropdown > Angle Counterclockwise.",
                        ],
                        [
                            {
                                "type": "text_rotation",
                                "sheet": "Sites",
                                "cells": ["A1", "C1", "F1"],
                                "rotation": 45,
                                "desc": "Sites!A1:F1 rotated 45 degrees (Angle Counterclockwise)",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D4",
                        "On the 'Sites' worksheet, in cell H2, use SUMIFS to calculate total Capacity_kW "
                        "(D2:D13) where State (B2:B13) is 'CA' and Status (E2:E13) is 'Active'.",
                        [
                            "Select H2 on 'Sites'.",
                            "Enter =SUMIFS(D2:D13,B2:B13,\"CA\",E2:E13,\"Active\").",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Sites",
                                "cell": "H2",
                                "must_contain": ["SUMIFS"],
                                "expected_value": 1480.0,
                                "tol": 1.0,
                                "desc": "Sites!H2 uses SUMIFS for CA + Active (= 1,480 kW)",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "Inspect the workbook and remove all Document Properties and Personal Information "
                        "(Author, Title, Subject, Keywords).",
                        [
                            "Go to File > Info > Check for Issues > Inspect Document.",
                            "Ensure 'Document Properties and Personal Information' is checked > click Inspect.",
                            "Click 'Remove All' next to Document Properties and Personal Information > Close.",
                        ],
                        [
                            {
                                "type": "properties_cleared",
                                "props": ["creator", "title", "subject", "keywords"],
                                "desc": "Document Properties and Personal Information removed from workbook",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e2_p7",
                "title": "Project 7: Velocity Motors Fleet",
                "workbook": "exam2/P7_Fleet_Report.xlsx",
                "extra_files": [],
                "overview": (
                    "Complete the fleet maintenance report for Velocity Motors. Define and reference a named range, "
                    "normalize email addresses, flag over-mileage vehicles, build a bar chart, and hide internal notes."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D2",
                        "On the 'Fleet' worksheet, name the range D2:D11 'AnnualMileage'. Then on the 'Report' "
                        "worksheet, in cell B2, use SUM with 'AnnualMileage' to calculate total fleet mileage.",
                        [
                            "Select D2:D11 on 'Fleet', type AnnualMileage in the Name Box, and press Enter.",
                            "On 'Report', select B2 and enter =SUM(AnnualMileage).",
                        ],
                        [
                            {
                                "type": "named_range",
                                "name": "AnnualMileage",
                                "sheet": "Fleet",
                                "range": "D2:D11",
                                "desc": "Named range 'AnnualMileage' points to Fleet!D2:D11",
                            },
                            {
                                "type": "cell_formula",
                                "sheet": "Report",
                                "cell": "B2",
                                "must_contain": ["SUM", "ANNUALMILEAGE"],
                                "expected_value": 247000.0,
                                "tol": 1.0,
                                "desc": "Report!B2 uses =SUM(AnnualMileage) returning 247,000",
                            },
                        ],
                    ),
                    _task(
                        "T2",
                        "D4",
                        "On the 'Fleet' worksheet, in cells F2:F11, use the LOWER function to convert "
                        "DriverEmail (E2) to all lowercase letters.",
                        [
                            "Select F2 on 'Fleet'.",
                            "Enter =LOWER(E2) and fill down through F11.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Fleet",
                                "cells": ["F2", "F6", "F11"],
                                "must_contain": ["LOWER"],
                                "expected_values": [
                                    "alex.kim@velocity.example",
                                    "priya.patel@velocity.example",
                                    "david.cho@velocity.example",
                                ],
                                "desc": "Fleet!F2:F11 uses LOWER(E2) returning lowercase emails",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D4",
                        "On the 'Fleet' worksheet, in cells G2:G11, enter an IF formula using an absolute reference "
                        "to cell J2 (MileageLimit): display 'Over' if D2 > $J$2, otherwise 'Within'.",
                        [
                            "Select G2 on 'Fleet'.",
                            "Enter =IF(D2>$J$2,\"Over\",\"Within\") and fill down through G11.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Fleet",
                                "cells": ["G2", "G3", "G7", "G11"],
                                "must_contain": ["IF", "$J$2"],
                                "expected_values": ["Within", "Over", "Over", "Within"],
                                "desc": "Fleet!G2:G11 uses IF with $J$2 returning 'Over'/'Within'",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D5",
                        "On the 'Report' worksheet, create a Clustered Bar chart from A5:B9. "
                        "Set the chart title to 'Average Maintenance Cost' and place the Legend on the Right.",
                        [
                            "Select A5:B9 on 'Report' > Insert > Column or Bar Chart > Clustered Bar (2-D Bar).",
                            "Change chart title to Average Maintenance Cost.",
                            "Click '+' (Chart Elements) > Legend arrow > Right.",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Report",
                                "chart_type": "bar",
                                "title": "Average Maintenance Cost",
                                "legend_pos": "r",
                                "desc": "Clustered Bar chart titled 'Average Maintenance Cost' with Right Legend",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "Hide the worksheet named 'InternalNotes'.",
                        [
                            "Right-click the 'InternalNotes' worksheet tab and click Hide.",
                        ],
                        [
                            {
                                "type": "sheet_state",
                                "sheet": "InternalNotes",
                                "state": "hidden",
                                "desc": "'InternalNotes' worksheet is hidden",
                            }
                        ],
                    ),
                ],
            },
        ],
    },
    # =========================================================================
    # PRACTICE EXAM 3 — 7 Projects x 5 Tasks = 35 Tasks (50 minutes)
    # =========================================================================
    {
        "id": "practice_exam_3",
        "title": "Excel 365 Practice Exam 3",
        "subtitle": "Full MO-210 Simulation • 7 Projects • 35 Tasks",
        "duration_minutes": 50,
        "passing_score": 700,
        "description": (
            "Third full-length MO-210 simulation targeting high-frequency skills: "
            "PROPER/TRIM, COUNT vs COUNTA, AVERAGEIFS, IF(AND/OR), SORT(UNIQUE), Switch Row/Column, "
            "Add Series, Axis Titles, 3-Color Scale & Icon Sets, Accounting/Date formats, and Show Formulas."
        ),
        "projects": [
            {
                "id": "e3_p1",
                "title": "Project 1: Summit Retail Operations",
                "workbook": "exam3/P1_Retail_Ops.xlsx",
                "extra_files": [],
                "overview": (
                    "Standardize staff roster records for Summit Retail Operations. Clean messy text "
                    "with PROPER and TRIM, remove an obsolete hyperlink, adjust column width, configure "
                    "a dynamic page header, and toggle Show Formulas view."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D4",
                        "On the 'Staff' worksheet, in cells D2:D9, use a formula combining PROPER and TRIM "
                        "to clean extra spaces and apply proper capitalization to MessyName (B2:B9).",
                        [
                            "Select cell D2 on 'Staff'.",
                            "Enter =PROPER(TRIM(B2)) and press Enter.",
                            "Fill the formula down through D9.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Staff",
                                "cells": ["D2", "D4", "D9"],
                                "must_contain": ["PROPER", "TRIM"],
                                "expected_values": ["Maya Chen", "Sofia Patel", "Mason Diaz"],
                                "desc": "Staff!D2:D9 uses PROPER(TRIM(...)) to normalize names",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D1",
                        "On the 'Contacts' worksheet, remove the hyperlink from cell B3 while keeping "
                        "the cell text intact.",
                        [
                            "Right-click cell B3 on 'Contacts'.",
                            "Click Remove Hyperlink.",
                        ],
                        [
                            {
                                "type": "no_hyperlink",
                                "sheet": "Contacts",
                                "cell": "B3",
                                "keep_text": True,
                                "desc": "Hyperlink removed from Contacts!B3 with display text preserved",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D1",
                        "On the 'Staff' worksheet, set the width of Column D to 24.",
                        [
                            "Right-click the Column D header on 'Staff' and choose Column Width...",
                            "Type 24 and click OK.",
                        ],
                        [
                            {
                                "type": "col_width",
                                "sheet": "Staff",
                                "col": "D",
                                "expected_width": 24.0,
                                "tol": 1.5,
                                "desc": "Staff Column D width is set to 24",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D1",
                        "On the 'Staff' worksheet, add a custom Header displaying the File Name in the "
                        "left section and the Current Date in the right section.",
                        [
                            "Select 'Staff' > Page Layout > Page Setup dialog launcher > Header/Footer tab > Custom Header...",
                            "Click Left section > Insert File Name (&[File]).",
                            "Click Right section > Insert Date (&[Date]) > OK > OK.",
                        ],
                        [
                            {
                                "type": "header_check",
                                "sheet": "Staff",
                                "left_contains": "&F",
                                "right_contains": "&D",
                                "desc": "'Staff' header has File Name (&F) on left and Date (&D) on right",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "Configure the 'Staff' worksheet to display formulas instead of calculated values "
                        "(Show Formulas).",
                        [
                            "Select the 'Staff' worksheet.",
                            "Go to Formulas > Formula Auditing > Show Formulas (or press Ctrl+~).",
                        ],
                        [
                            {
                                "type": "sheet_view",
                                "sheet": "Staff",
                                "show_formulas": True,
                                "desc": "Show Formulas view is enabled on 'Staff'",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e3_p2",
                "title": "Project 2: CloudPulse Subscriptions",
                "workbook": "exam3/P2_SaaS_Plans.xlsx",
                "extra_files": [],
                "overview": (
                    "Manage subscription tables for CloudPulse. Customize table style options, add a "
                    "calculated structured-reference column, configure Count and Max in the Total Row, "
                    "apply a numeric AutoFilter, and summarize seats on the Summary sheet."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D3",
                        "On the 'Plans' worksheet, configure the 'PlanTbl' table style options to enable "
                        "'Banded Columns' and 'Last Column', and disable 'Banded Rows' and 'Filter Button'.",
                        [
                            "Click anywhere inside PlanTbl on 'Plans'.",
                            "On the Table Design tab (Table Style Options group), check Banded Columns and Last Column.",
                            "Uncheck Banded Rows and Filter Button.",
                        ],
                        [
                            {
                                "type": "table_style",
                                "sheet": "Plans",
                                "name": "PlanTbl",
                                "banded_columns": True,
                                "last_column": True,
                                "banded_rows": False,
                                "filter_button": False,
                                "desc": "PlanTbl options: Banded Columns & Last Column on; Banded Rows & Filter Button off",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D3",
                        "On the 'Plans' worksheet, add a new column header named 'AnnualValue' in F1 "
                        "(expanding PlanTbl) and enter a structured reference formula in F2:F11 multiplying "
                        "[@Seats] by [@MonthlyFee] by 12.",
                        [
                            "Click cell F1 on 'Plans', type AnnualValue, and press Enter (PlanTbl expands automatically).",
                            "In F2, enter =[@Seats]*[@MonthlyFee]*12 and press Enter.",
                        ],
                        [
                            {
                                "type": "table",
                                "sheet": "Plans",
                                "name": "PlanTbl",
                                "min_cols": 6,
                                "has_column": "AnnualValue",
                                "desc": "PlanTbl expanded to include 'AnnualValue' column",
                            },
                            {
                                "type": "range_formula",
                                "sheet": "Plans",
                                "cells": ["F2", "F5", "F11"],
                                "must_contain_any": ["[@", "[#THIS ROW]"],
                                "expected_values": [3600, 18000, 7500],
                                "tol": 1.0,
                                "desc": "Plans!F2:F11 uses structured references returning annual values",
                            },
                        ],
                    ),
                    _task(
                        "T3",
                        "D3",
                        "Enable the Total Row on 'PlanTbl', set cell B12 (Client) to display the COUNT of clients, "
                        "and set cell F12 (AnnualValue) to display the MAX value.",
                        [
                            "Click inside PlanTbl > Table Design > check 'Total Row'.",
                            "Click cell B12, open its dropdown, and choose Count.",
                            "Click cell F12, open its dropdown, and choose Max.",
                        ],
                        [
                            {
                                "type": "table_total_row",
                                "sheet": "Plans",
                                "name": "PlanTbl",
                                "total_cell": "B12",
                                "subtotal_code": "103",
                                "expected_value": 10,
                                "tol": 0.1,
                                "desc": "PlanTbl Total Row B12 uses COUNT (= 10)",
                            },
                            {
                                "type": "table_total_row",
                                "sheet": "Plans",
                                "name": "PlanTbl",
                                "total_cell": "F12",
                                "subtotal_code": "104",
                                "expected_value": 18000,
                                "tol": 1.0,
                                "desc": "PlanTbl Total Row F12 uses MAX (= 18,000)",
                            },
                        ],
                    ),
                    _task(
                        "T4",
                        "D3",
                        "On the 'ActiveAccounts' worksheet, filter the 'AcctTbl' table so that only rows "
                        "where Seats is Greater Than 100 are displayed.",
                        [
                            "On 'ActiveAccounts', click the filter dropdown arrow on the 'Seats' header (C1).",
                            "Choose Number Filters > Greater Than...",
                            "Enter 100 and click OK.",
                        ],
                        [
                            {
                                "type": "filter_active",
                                "sheet": "ActiveAccounts",
                                "operator": "greaterThan",
                                "filter_value": "100",
                                "desc": "AcctTbl filtered to show only Seats > 100",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D4",
                        "On the 'Summary' worksheet, in cell B2, use SUM with a structured table reference "
                        "to calculate the total Seats in PlanTbl (PlanTbl[Seats]).",
                        [
                            "Select cell B2 on 'Summary'.",
                            "Enter =SUM(PlanTbl[Seats]) and press Enter.",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Summary",
                                "cell": "B2",
                                "must_contain": ["SUM", "PLANTBL[SEATS]"],
                                "expected_value": 270,
                                "tol": 0.1,
                                "desc": "Summary!B2 uses =SUM(PlanTbl[Seats]) returning 270",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e3_p3",
                "title": "Project 3: Meridian HR Analytics",
                "workbook": "exam3/P3_HR_Analytics.xlsx",
                "extra_files": [],
                "overview": (
                    "Analyze employee performance and compensation for Meridian HR. Distinguish COUNT "
                    "from COUNTA, compute multi-criteria averages with AVERAGEIFS, evaluate AND logic, "
                    "generate a sorted unique department list, and copy formatting with Format Painter."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D4",
                        "On the 'Summary' worksheet, in cell B2, use the COUNT function (not COUNTA) "
                        "to count how many numeric review scores exist in Employees!C2:C13.",
                        [
                            "Select cell B2 on 'Summary'.",
                            "Enter =COUNT(Employees!C2:C13) and press Enter.",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Summary",
                                "cell": "B2",
                                "must_contain": ["COUNT("],
                                "expected_value": 10,
                                "tol": 0.01,
                                "desc": "Summary!B2 uses COUNT returning 10 numeric scores",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D4",
                        "On the 'Summary' worksheet, in cell B3, use AVERAGEIFS to calculate the average "
                        "Salary (Employees!D2:D13) where Department (Employees!B2:B13) is 'Engineering' "
                        "and Remote (Employees!E2:E13) is 'Yes'.",
                        [
                            "Select cell B3 on 'Summary'.",
                            "Enter =AVERAGEIFS(Employees!D2:D13,Employees!B2:B13,\"Engineering\",Employees!E2:E13,\"Yes\").",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Summary",
                                "cell": "B3",
                                "must_contain": ["AVERAGEIFS"],
                                "expected_value": 115000.0,
                                "tol": 1.0,
                                "desc": "Summary!B3 uses AVERAGEIFS returning 115,000",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D4",
                        "On the 'Employees' worksheet, in cells F2:F13, enter a formula using IF and AND "
                        "that displays 'Eligible' if Score (C2) >= 85 AND Remote (E2) is 'Yes', and 'Standard' otherwise.",
                        [
                            "Select cell F2 on 'Employees'.",
                            "Enter =IF(AND(C2>=85,E2=\"Yes\"),\"Eligible\",\"Standard\") and fill down through F13.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Employees",
                                "cells": ["F2", "F3", "F6", "F13"],
                                "must_contain": ["IF", "AND"],
                                "expected_values": ["Eligible", "Standard", "Eligible", "Standard"],
                                "desc": "Employees!F2:F13 uses IF(AND(...)) returning 'Eligible' or 'Standard'",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D4",
                        "On the 'Summary' worksheet, in cell D2, combine SORT and UNIQUE to generate an "
                        "alphabetically sorted list of unique departments from Employees!B2:B13.",
                        [
                            "Select cell D2 on 'Summary'.",
                            "Enter =SORT(UNIQUE(Employees!B2:B13)) and press Enter.",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Summary",
                                "cell": "D2",
                                "must_contain": ["SORT", "UNIQUE"],
                                "expected_value": "Engineering",
                                "desc": "Summary!D2 uses SORT(UNIQUE(...))",
                            },
                            {
                                "type": "cells_exact",
                                "sheet": "Summary",
                                "expected": {
                                    "D2": "Engineering",
                                    "D3": "Finance",
                                    "D4": "Marketing",
                                    "D5": "Operations",
                                    "D6": "Sales",
                                },
                                "desc": "Summary!D2:D6 spills sorted unique departments alphabetically",
                            },
                        ],
                    ),
                    _task(
                        "T5",
                        "D2",
                        "On the 'Summary' worksheet, copy ONLY the formatting from cell A1 to cell D1 "
                        "(using Format Painter or Paste Formatting) while keeping the text 'Departments' in D1.",
                        [
                            "Select cell A1 on 'Summary'.",
                            "Click Home > Format Painter, then click cell D1.",
                        ],
                        [
                            {
                                "type": "cell_format_match",
                                "sheet": "Summary",
                                "source_cell": "A1",
                                "target_cells": ["D1"],
                                "desc": "Summary!D1 matches A1 formatting with text preserved",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e3_p4",
                "title": "Project 4: Crestline Quarterly Budget",
                "workbook": "exam3/P4_Budget_Prep.xlsx",
                "extra_files": [],
                "overview": (
                    "Clean up the Q1 departmental budget and prepare Q2/Q3 drafts for printing. "
                    "Unmerge title cells, apply indentation, set Accounting and Short Date formats, "
                    "delete obsolete draft rows, and group worksheets for simultaneous page setup."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D2",
                        "On the 'Q1_Budget' worksheet, unmerge cells A1:E1 and increase the Indent of "
                        "cells A3:A8 to 2.",
                        [
                            "Select A1:E1 on 'Q1_Budget' > Home > Merge & Center dropdown > Unmerge Cells.",
                            "Select A3:A8, open Format Cells (Ctrl+1) > Alignment tab > set Indent to 2 > OK.",
                        ],
                        [
                            {
                                "type": "unmerged_and_indent",
                                "sheet": "Q1_Budget",
                                "unmerge_range": "A1:E1",
                                "indent_cells": ["A3", "A5", "A8"],
                                "min_indent": 2,
                                "desc": "Q1_Budget!A1:E1 unmerged and A3:A8 indent >= 2",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D2",
                        "On the 'Q1_Budget' worksheet, format cells C3:C8 as Accounting with 2 decimal places.",
                        [
                            "Select C3:C8 on 'Q1_Budget'.",
                            "Press Ctrl+1 > Number tab > Accounting > Decimal places: 2 > OK.",
                        ],
                        [
                            {
                                "type": "number_format",
                                "sheet": "Q1_Budget",
                                "cells": ["C3", "C6", "C8"],
                                "kind": "accounting_2",
                                "desc": "Q1_Budget!C3:C8 formatted as Accounting with 2 decimals",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D2",
                        "On the 'Q1_Budget' worksheet, format cells B3:B8 using the Short Date format.",
                        [
                            "Select B3:B8 on 'Q1_Budget'.",
                            "Go to Home > Number Format dropdown > Short Date.",
                        ],
                        [
                            {
                                "type": "number_format",
                                "sheet": "Q1_Budget",
                                "cells": ["B3", "B6", "B8"],
                                "kind": "date_short",
                                "desc": "Q1_Budget!B3:B8 formatted as Short Date",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D2",
                        "On the 'Q1_Budget' worksheet, delete Rows 10 and 11 simultaneously so that "
                        "'Total Reserve' moves up to cell A10.",
                        [
                            "Select row headers 10 and 11 on 'Q1_Budget'.",
                            "Right-click the selected row headers and choose Delete.",
                        ],
                        [
                            {
                                "type": "cells_exact",
                                "sheet": "Q1_Budget",
                                "expected": {"A10": "Total Reserve", "C10": 25000, "A12": None},
                                "desc": "Rows 10:11 deleted; 'Total Reserve' shifted up to A10",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "Group the 'Q2_Draft' and 'Q3_Draft' worksheets together and configure both "
                        "to print in Landscape orientation (then ungroup the sheets).",
                        [
                            "Click the 'Q2_Draft' tab, hold Ctrl (or Shift), and click 'Q3_Draft' to group them.",
                            "Go to Page Layout > Orientation > Landscape.",
                            "Right-click a grouped sheet tab > Ungroup Sheets.",
                        ],
                        [
                            {
                                "type": "page_setup",
                                "sheet": "Q2_Draft",
                                "orientation": "landscape",
                                "desc": "'Q2_Draft' orientation is Landscape",
                            },
                            {
                                "type": "page_setup",
                                "sheet": "Q3_Draft",
                                "orientation": "landscape",
                                "desc": "'Q3_Draft' orientation is Landscape",
                            },
                        ],
                    ),
                ],
            },
            {
                "id": "e3_p5",
                "title": "Project 5: Vertex Quality Assurance",
                "workbook": "exam3/P5_Quality_Audit.xlsx",
                "extra_files": [],
                "overview": (
                    "Visualize manufacturing batch audit metrics for Vertex QA. Apply Color Scales, "
                    "Icon Sets, Top 5 Items, and Duplicate Values conditional formatting, scale the sheet "
                    "to 1 page by 1 page, and switch to Page Break Preview."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D2",
                        "On the 'Batches' worksheet, apply a 3-Color Scale (any Color Scale) conditional "
                        "formatting rule to cells C2:C13.",
                        [
                            "Select C2:C13 on 'Batches'.",
                            "Go to Home > Conditional Formatting > Color Scales > choose a 3-Color Scale.",
                        ],
                        [
                            {
                                "type": "conditional_formatting",
                                "sheet": "Batches",
                                "range": "C2:C13",
                                "rule_type": "colorScale",
                                "desc": "Color Scale conditional formatting applied to Batches!C2:C13",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D2",
                        "On the 'Batches' worksheet, apply an Icon Sets conditional formatting rule "
                        "(any Icon Set) to cells D2:D13.",
                        [
                            "Select D2:D13 on 'Batches'.",
                            "Go to Home > Conditional Formatting > Icon Sets > select any Icon Set.",
                        ],
                        [
                            {
                                "type": "conditional_formatting",
                                "sheet": "Batches",
                                "range": "D2:D13",
                                "rule_type": "iconSet",
                                "desc": "Icon Sets conditional formatting applied to Batches!D2:D13",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D2",
                        "On the 'Batches' worksheet, apply a Top 5 Items conditional formatting rule to E2:E13 "
                        "AND highlight Duplicate Values in B2:B13.",
                        [
                            "Select E2:E13 > Home > Conditional Formatting > Top/Bottom Rules > Top 10 Items... > change 10 to 5 > OK.",
                            "Select B2:B13 > Home > Conditional Formatting > Highlight Cells Rules > Duplicate Values... > OK.",
                        ],
                        [
                            {
                                "type": "conditional_formatting",
                                "sheet": "Batches",
                                "range": "E2:E13",
                                "rule_type": "top10",
                                "rank": 5,
                                "desc": "Top 5 Items conditional formatting applied to Batches!E2:E13",
                            },
                            {
                                "type": "conditional_formatting",
                                "sheet": "Batches",
                                "range": "B2:B13",
                                "rule_type": "duplicateValues",
                                "desc": "Duplicate Values conditional formatting applied to Batches!B2:B13",
                            },
                        ],
                    ),
                    _task(
                        "T4",
                        "D1",
                        "Configure the 'Batches' worksheet scaling to Fit Sheet on One Page "
                        "(Width: 1 page, Height: 1 page).",
                        [
                            "Select 'Batches'.",
                            "Go to Page Layout > Scale to Fit > set Width to '1 page' and Height to '1 page'.",
                        ],
                        [
                            {
                                "type": "page_setup",
                                "sheet": "Batches",
                                "fit_to_page": True,
                                "fit_width": 1,
                                "fit_height": 1,
                                "desc": "'Batches' scaled to Fit Sheet on One Page (1x1)",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "Switch the 'Batches' worksheet workbook view to Page Break Preview.",
                        [
                            "On 'Batches', go to View > Workbook Views > Page Break Preview.",
                        ],
                        [
                            {
                                "type": "sheet_view",
                                "sheet": "Batches",
                                "view": "pageBreakPreview",
                                "desc": "'Batches' view is set to Page Break Preview",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e3_p6",
                "title": "Project 6: Lumina Marketing Campaigns",
                "workbook": "exam3/P6_Marketing_Charts.xlsx",
                "extra_files": [],
                "overview": (
                    "Refine campaign performance charts for Lumina Marketing. Switch chart rows and columns, "
                    "add a new data series, add horizontal and vertical axis titles, change Chart Style "
                    "and Alt Text, and sum a cross-sheet named range."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D5",
                        "On the 'Channels' worksheet, select the existing chart and click Switch Row/Column "
                        "so that Email, Social, and Search appear along the horizontal axis and Q1–Q4 appear in the legend.",
                        [
                            "Click the chart on the 'Channels' worksheet.",
                            "Go to Chart Design > Data group > click Switch Row/Column.",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Channels",
                                "exact_series": 4,
                                "cat_ref_contains": "B1:D1",
                                "desc": "Channels chart switched Row/Column (4 quarter series, B1:D1 on X-axis)",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D5",
                        "On the 'Growth' worksheet, add the Profit data series (C1:C5) to the existing chart "
                        "alongside Revenue.",
                        [
                            "Click the chart on 'Growth' > Chart Design > Select Data.",
                            "Click Add under Legend Entries (Series): Series name =Growth!$C$1, Series values =Growth!$C$2:$C$5 > OK.",
                            "(Alternatively: click the chart edge and drag the blue/purple selection handle to include column C.)",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Growth",
                                "min_series": 2,
                                "series_ref_contains": "$C$",
                                "desc": "Growth chart includes the Profit series (Column C)",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D5",
                        "On the 'Growth' worksheet chart, add Primary Horizontal Axis Title 'Quarter' and "
                        "Primary Vertical Axis Title 'USD'.",
                        [
                            "Click the chart on 'Growth' > click '+' (Chart Elements) > check Axis Titles.",
                            "Click the horizontal axis title box and type Quarter.",
                            "Click the vertical axis title box and type USD.",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Growth",
                                "axis_title_contains": ["Quarter", "USD"],
                                "desc": "Growth chart has 'Quarter' (X) and 'USD' (Y) axis titles",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D5",
                        "On the 'Growth' worksheet, apply a non-default Chart Style (such as Style 3) to the chart "
                        "and set its Alt Text description to 'Quarterly revenue and profit comparison'.",
                        [
                            "Click the chart on 'Growth' > Chart Design > Chart Styles > select Style 3 (or any style other than default Style 1).",
                            "Right-click the chart border > View Alt Text > type Quarterly revenue and profit comparison.",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Growth",
                                "chart_style_changed": True,
                                "alt_text": "Quarterly revenue and profit comparison",
                                "desc": "Growth chart uses updated Chart Style and required Alt Text",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D2",
                        "On the 'Channels' worksheet, define B2:D5 as a named range named 'ChannelSpend'. "
                        "Then on 'Growth' in cell F2, enter =SUM(ChannelSpend).",
                        [
                            "Select B2:D5 on 'Channels', type ChannelSpend in the Name Box, and press Enter.",
                            "Switch to 'Growth', select cell F2, and enter =SUM(ChannelSpend).",
                        ],
                        [
                            {
                                "type": "named_range",
                                "name": "ChannelSpend",
                                "sheet": "Channels",
                                "range": "B2:D5",
                                "desc": "Named range 'ChannelSpend' refers to Channels!B2:D5",
                            },
                            {
                                "type": "cell_formula",
                                "sheet": "Growth",
                                "cell": "F2",
                                "must_contain": ["SUM", "CHANNELSPEND"],
                                "expected_value": 20200.0,
                                "tol": 1.0,
                                "desc": "Growth!F2 uses =SUM(ChannelSpend) returning 20,200",
                            },
                        ],
                    ),
                ],
            },
            {
                "id": "e3_p7",
                "title": "Project 7: HarborLine Supply Chain",
                "workbook": "exam3/P7_Supply_Chain.xlsx",
                "extra_files": [],
                "overview": (
                    "Assemble the executive freight report for HarborLine Supply Chain. Create a Stacked "
                    "Column chart and a 3-D Pie chart with percentage labels, flag priority orders with IF/OR, "
                    "freeze random audit samples as static values, and clean metadata and comments."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D5",
                        "On the 'Regions' worksheet, create a Stacked Column chart from A1:C5 and set "
                        "its title to 'Regional Shipments'.",
                        [
                            "Select A1:C5 on 'Regions'.",
                            "Go to Insert > Insert Column or Bar Chart > Stacked Column.",
                            "Change the chart title to Regional Shipments.",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Regions",
                                "chart_type": "col",
                                "grouping": "stacked",
                                "title": "Regional Shipments",
                                "desc": "Stacked Column chart titled 'Regional Shipments' on 'Regions'",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D5",
                        "On the 'Modes' worksheet, create a 3-D Pie chart from A1:B5, set its title to "
                        "'Freight Mode Share', and display Percentage Data Labels.",
                        [
                            "Select A1:B5 on 'Modes' > Insert > Pie Chart > 3-D Pie.",
                            "Set the chart title to Freight Mode Share.",
                            "Click '+' (Chart Elements) > Data Labels arrow > More Options... > check 'Percentage'.",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Modes",
                                "chart_type": "pie",
                                "is_3d": True,
                                "title": "Freight Mode Share",
                                "show_percent": True,
                                "desc": "3-D Pie chart titled 'Freight Mode Share' with Percentage Data Labels",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D4",
                        "On the 'Orders' worksheet, in cells E2:E9, enter a formula using IF and OR that "
                        "displays 'Priority' if Region (B2) is 'Express' OR WeightKg (C2) > 500, and 'Standard' otherwise.",
                        [
                            "Select cell E2 on 'Orders'.",
                            "Enter =IF(OR(B2=\"Express\",C2>500),\"Priority\",\"Standard\") and fill down through E9.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Orders",
                                "cells": ["E2", "E3", "E4", "E9"],
                                "must_contain": ["IF", "OR"],
                                "expected_values": ["Priority", "Standard", "Priority", "Standard"],
                                "desc": "Orders!E2:E9 uses IF(OR(...)) returning 'Priority' or 'Standard'",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D2",
                        "On the 'SampleAudit' worksheet, generate random integers between 1000 and 9999 in "
                        "A2:A7 (e.g., using RANDBETWEEN(1000,9999)), then Copy and Paste Values into A2:A7 "
                        "so that only static integers remain.",
                        [
                            "In A2, enter =RANDBETWEEN(1000,9999) and fill down through A7.",
                            "Select A2:A7, press Ctrl+C, then Home > Paste dropdown > Values (Paste Values).",
                        ],
                        [
                            {
                                "type": "values_not_formulas",
                                "sheet": "SampleAudit",
                                "cells": ["A2", "A3", "A4", "A5", "A6", "A7"],
                                "low": 1000,
                                "high": 9999,
                                "desc": "SampleAudit!A2:A7 contains static integers in [1000, 9999] (no formulas)",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "Inspect the workbook to remove all Document Properties and Personal Information "
                        "(Author, Title, Subject), AND delete all comments/notes on the 'Orders' worksheet.",
                        [
                            "On 'Orders', delete every comment/note via Review tab or right-click.",
                            "Go to File > Info > Check for Issues > Inspect Document > Inspect > Remove All next to Document Properties and Personal Information.",
                        ],
                        [
                            {
                                "type": "properties_cleared",
                                "props": ["creator", "title", "subject"],
                                "desc": "Document Properties and Personal Information cleared",
                            },
                            {
                                "type": "no_comments",
                                "sheet": "Orders",
                                "desc": "All comments/notes removed from 'Orders'",
                            },
                        ],
                    ),
                ],
            },
        ],
    },
    # =========================================================================
    # PRACTICE EXAM 4 — 7 Projects x 5 Tasks = 35 Tasks (50 minutes)
    # =========================================================================
    {
        "id": "practice_exam_4",
        "title": "Excel 365 Practice Exam 4",
        "subtitle": "Full MO-210 Simulation • 7 Projects • 35 Tasks",
        "duration_minutes": 50,
        "passing_score": 700,
        "description": (
            "Fourth full-length MO-210 exam covering advanced nuances: offset CSV import, sheet deletion/rename, "
            "Print Headings & Column Titles, Page Layout & Zoom, Custom 00000 & Between/ContainsText CF, "
            "3-level sort, wildcards, nested IF/NOT, Area & Scatter charts, move chart to existing sheet, and table append."
        ),
        "projects": [
            {
                "id": "e4_p1",
                "title": "Project 1: NorthPort Warehouse Ops",
                "workbook": "exam4/P1_Warehouse_Ops.xlsx",
                "extra_files": ["exam4/P1_Restock.csv"],
                "overview": (
                    "Prepare warehouse receiving and inventory workbooks for NorthPort. Import CSV records "
                    "below a title banner, clean up obsolete worksheets, configure print headings and repeating "
                    "left columns, adjust Page Layout zoom, and add an email hyperlink."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D1",
                        "On the 'Receiving' worksheet, import the comma-delimited data from 'P1_Restock.csv' "
                        "(in the Project Folder) starting at cell A4, keeping headers in Row 4.",
                        [
                            "Select 'Receiving' and click cell A4.",
                            "Go to Data > From Text/CSV > select 'P1_Restock.csv' > Import.",
                            "Confirm Comma delimiter > Load > Load To... > Existing worksheet: =$A$4.",
                        ],
                        [
                            {
                                "type": "data_import",
                                "sheet": "Receiving",
                                "min_rows": 6,
                                "min_cols": 4,
                                "expected_tokens": ["WH-201", "Pallet Jack", "WH-205"],
                                "desc": "CSV data from P1_Restock.csv imported into 'Receiving'",
                            },
                            {
                                "type": "cells_exact",
                                "sheet": "Receiving",
                                "expected": {"A4": "ItemCode", "A5": "WH-201", "A9": "WH-205"},
                                "desc": "Imported data begins at Receiving!A4 with headers in Row 4",
                            },
                        ],
                    ),
                    _task(
                        "T2",
                        "D1",
                        "Delete the worksheet named 'TempNotes' and rename the 'SheetOld' worksheet to 'ArchiveLog'.",
                        [
                            "Right-click the 'TempNotes' worksheet tab > Delete.",
                            "Double-click (or right-click > Rename) the 'SheetOld' tab and type ArchiveLog.",
                        ],
                        [
                            {
                                "type": "sheet_absent",
                                "sheet": "TempNotes",
                                "desc": "'TempNotes' worksheet deleted",
                            },
                            {
                                "type": "sheet_exists",
                                "sheet": "ArchiveLog",
                                "desc": "'SheetOld' renamed to 'ArchiveLog'",
                            },
                        ],
                    ),
                    _task(
                        "T3",
                        "D1",
                        "On the 'Inventory' worksheet, enable Print Headings (row numbers and column letters) "
                        "and configure Column A ($A:$A) to repeat at the left of every printed page.",
                        [
                            "Select 'Inventory' > Page Layout > Sheet Options > under Headings, check 'Print'.",
                            "Open Page Layout > Print Titles > in 'Columns to repeat at left', enter $A:$A > OK.",
                        ],
                        [
                            {
                                "type": "page_setup",
                                "sheet": "Inventory",
                                "print_headings": True,
                                "print_title_cols": "A:A",
                                "desc": "'Inventory' prints Headings and repeats Column A on left",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D1",
                        "Switch the 'Inventory' worksheet to Page Layout view and set the worksheet Zoom to 85%.",
                        [
                            "Select 'Inventory' > View > Workbook Views > Page Layout.",
                            "Go to View > Zoom > Custom: 85 > OK (or drag the bottom-right zoom slider to 85%).",
                        ],
                        [
                            {
                                "type": "sheet_view",
                                "sheet": "Inventory",
                                "view": "pageLayout",
                                "zoom": 85,
                                "desc": "'Inventory' is in Page Layout view at 85% zoom",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "On the 'Summary' worksheet, add an email hyperlink to cell B3 linking to "
                        "'mailto:ops@northport.example'.",
                        [
                            "Select cell B3 on 'Summary' and press Ctrl+K (Insert > Link).",
                            "Select 'E-mail Address' on the left, type ops@northport.example, and click OK.",
                        ],
                        [
                            {
                                "type": "hyperlink",
                                "sheet": "Summary",
                                "cell": "B3",
                                "target_contains": "ops@northport.example",
                                "desc": "Email hyperlink in Summary!B3 points to ops@northport.example",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e4_p2",
                "title": "Project 2: ClearView Clinic Scheduling",
                "workbook": "exam4/P2_Clinic_Schedule.xlsx",
                "extra_files": [],
                "overview": (
                    "Standardize patient scheduling logs for ClearView Clinic. Apply leading-zero custom codes, "
                    "align and style column headers, highlight wait-time and urgency thresholds with conditional "
                    "formatting, and visualize vitals with Sparkline Markers."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D2",
                        "On the 'Patients' worksheet, apply a Custom number format of '00000' to cells A2:A11 "
                        "so all patient codes display with 5 digits (e.g., 00412).",
                        [
                            "Select A2:A11 on 'Patients' and press Ctrl+1.",
                            "On the Number tab, choose Custom, enter 00000 in Type, and click OK.",
                        ],
                        [
                            {
                                "type": "number_format",
                                "sheet": "Patients",
                                "cells": ["A2", "A4", "A11"],
                                "kind": "custom_contains",
                                "pattern": "00000",
                                "desc": "Patients!A2:A11 formatted with Custom pattern '00000'",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D2",
                        "On the 'Patients' worksheet, set Horizontal alignment to Center, Vertical alignment to "
                        "Middle, and apply the 'Accent1' Cell Style to cells A1:F1.",
                        [
                            "Select A1:F1 on 'Patients'.",
                            "On Home > Styles > Cell Styles, choose 'Accent1'.",
                            "In Home > Alignment, click Center and Middle Align.",
                        ],
                        [
                            {
                                "type": "cell_align_and_style",
                                "sheet": "Patients",
                                "cells": ["A1", "D1", "F1"],
                                "horizontal": "center",
                                "vertical": "center",
                                "style_contains": "Accent1",
                                "desc": "Patients!A1:F1 centered horizontally/vertically with Accent1 style",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D2",
                        "On the 'Patients' worksheet, apply a Highlight Cells Conditional Formatting rule to "
                        "cells D2:D11 for values Between 30 and 60.",
                        [
                            "Select D2:D11 on 'Patients'.",
                            "Go to Home > Conditional Formatting > Highlight Cells Rules > Between...",
                            "Enter 30 and 60, choose any preset format, and click OK.",
                        ],
                        [
                            {
                                "type": "conditional_formatting",
                                "sheet": "Patients",
                                "range": "D2:D11",
                                "rule_type": "cellIs",
                                "operator": "between",
                                "formulas_contain": ["30", "60"],
                                "desc": "Between 30 and 60 Conditional Formatting applied to Patients!D2:D11",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D2",
                        "On the 'Patients' worksheet, apply a Highlight Cells Conditional Formatting rule to "
                        "cells E2:E11 for Text that Contains 'Urgent'.",
                        [
                            "Select E2:E11 on 'Patients'.",
                            "Go to Home > Conditional Formatting > Highlight Cells Rules > Text that Contains...",
                            "Type Urgent and click OK.",
                        ],
                        [
                            {
                                "type": "conditional_formatting",
                                "sheet": "Patients",
                                "range": "E2:E11",
                                "rule_type": "containsText",
                                "text": "Urgent",
                                "desc": "Text that Contains 'Urgent' Conditional Formatting applied to Patients!E2:E11",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D2",
                        "On the 'Vitals' worksheet, insert Line Sparklines in cells F2:F9 using data from B2:E9, "
                        "and enable both 'Low Point' and 'Markers'.",
                        [
                            "Select F2:F9 on 'Vitals' > Insert > Sparklines > Line.",
                            "Data Range: B2:E9, Location Range: $F$2:$F$9 > OK.",
                            "On the Sparkline tab (Show group), check both 'Low Point' and 'Markers'.",
                        ],
                        [
                            {
                                "type": "sparkline",
                                "sheet": "Vitals",
                                "spark_type": "line",
                                "location": "F2:F9",
                                "low_point": True,
                                "markers": True,
                                "desc": "Line Sparklines in Vitals!F2:F9 with Low Point and Markers enabled",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e4_p3",
                "title": "Project 3: PineStreet Bookstore Catalog",
                "workbook": "exam4/P3_Bookstore_Catalog.xlsx",
                "extra_files": [],
                "overview": (
                    "Organize the PineStreet Bookstore catalog. Convert the catalog into a dark-styled Excel Table, "
                    "perform a 3-level sort, configure Min and Sum in the Total Row, and use wildcard criteria "
                    "with SUMIF and COUNTIF."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D3",
                        "On the 'Catalog' worksheet, convert A1:F13 into an Excel Table named 'BookTbl' and "
                        "apply 'Table Style Dark 2' (TableStyleDark2).",
                        [
                            "Select A1:F13 on 'Catalog' > Insert > Table > OK.",
                            "On Table Design, rename the table to BookTbl and select Table Style Dark 2.",
                        ],
                        [
                            {
                                "type": "table_style",
                                "sheet": "Catalog",
                                "name": "BookTbl",
                                "style_name": "TableStyleDark2",
                                "desc": "Table 'BookTbl' created on 'Catalog' with TableStyleDark2",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D3",
                        "Sort the 'BookTbl' table by three levels: 'Genre' (A to Z), then 'Format' (A to Z), "
                        "and then 'Price' (Largest to Smallest).",
                        [
                            "Click inside BookTbl > Data > Sort.",
                            "Level 1: Genre (A to Z). Add Level: Format (A to Z). Add Level: Price (Largest to Smallest) > OK.",
                        ],
                        [
                            {
                                "type": "sorted_check",
                                "sheet": "Catalog",
                                "start_row": 2,
                                "end_row": 13,
                                "keys": [("C", False), ("D", False), ("E", True)],
                                "desc": "BookTbl sorted by Genre (A-Z), Format (A-Z), then Price (Descending)",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D3",
                        "Enable the Total Row on 'BookTbl', set cell E14 (Price) to calculate MIN, and "
                        "set cell F14 (Sold) to calculate SUM.",
                        [
                            "Click inside BookTbl > Table Design > check 'Total Row'.",
                            "Click E14 and choose Min; click F14 and choose Sum.",
                        ],
                        [
                            {
                                "type": "table_total_row",
                                "sheet": "Catalog",
                                "name": "BookTbl",
                                "total_cell": "E14",
                                "subtotal_code": "105",
                                "expected_value": 18,
                                "tol": 0.1,
                                "desc": "BookTbl Total Row E14 uses MIN (= 18)",
                            },
                            {
                                "type": "table_total_row",
                                "sheet": "Catalog",
                                "name": "BookTbl",
                                "total_cell": "F14",
                                "subtotal_code": "109",
                                "expected_value": 1160,
                                "tol": 1.0,
                                "desc": "BookTbl Total Row F14 uses SUM (= 1,160)",
                            },
                        ],
                    ),
                    _task(
                        "T4",
                        "D4",
                        "On the 'KPIs' worksheet, in cell B2, use SUMIF with a wildcard to calculate total Sold "
                        "(Catalog!F2:F13) for titles (Catalog!B2:B13) that begin with 'Guide' ('Guide*').",
                        [
                            "Select B2 on 'KPIs'.",
                            "Enter =SUMIF(Catalog!B2:B13,\"Guide*\",Catalog!F2:F13).",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "KPIs",
                                "cell": "B2",
                                "must_contain": ["SUMIF", "*"],
                                "expected_value": 370,
                                "tol": 0.5,
                                "desc": "KPIs!B2 uses SUMIF wildcard 'Guide*' returning 370",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D4",
                        "On the 'KPIs' worksheet, in cell B3, use COUNTIF with wildcards to count how many "
                        "book titles in Catalog!B2:B13 contain the word 'Python' ('*Python*').",
                        [
                            "Select B3 on 'KPIs'.",
                            "Enter =COUNTIF(Catalog!B2:B13,\"*Python*\").",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "KPIs",
                                "cell": "B3",
                                "must_contain": ["COUNTIF", "*"],
                                "expected_value": 4,
                                "tol": 0.01,
                                "desc": "KPIs!B3 uses COUNTIF wildcard '*Python*' returning 4",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e4_p4",
                "title": "Project 4: Starlight Event Ticketing",
                "workbook": "exam4/P4_Event_Tickets.xlsx",
                "extra_files": [],
                "overview": (
                    "Process ticket sales for Starlight Events. Build nested IF tiers and NOT logic, "
                    "generate a stepped SEQUENCE of batch IDs, count mid-range spends with COUNTIFS, and "
                    "delete specific cells shifting up without disturbing adjacent notes."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D4",
                        "On the 'Tickets' worksheet, in cells E2:E11, enter a nested IF formula that displays "
                        "'VIP' if Spend (D2) >= 500, 'Plus' if D2 >= 200, and 'Basic' otherwise.",
                        [
                            "Select E2 on 'Tickets'.",
                            "Enter =IF(D2>=500,\"VIP\",IF(D2>=200,\"Plus\",\"Basic\")) and fill down through E11.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Tickets",
                                "cells": ["E2", "E3", "E4", "E11"],
                                "must_contain": ["IF"],
                                "expected_values": ["VIP", "Basic", "Plus", "VIP"],
                                "desc": "Tickets!E2:E11 uses nested IF returning VIP/Plus/Basic",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D4",
                        "On the 'Tickets' worksheet, in cells F2:F11, use IF and NOT to display 'Active' if "
                        "Status (C2) is NOT 'Cancelled', and 'Closed' otherwise.",
                        [
                            "Select F2 on 'Tickets'.",
                            "Enter =IF(NOT(C2=\"Cancelled\"),\"Active\",\"Closed\") and fill down through F11.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Tickets",
                                "cells": ["F2", "F3", "F7", "F11"],
                                "must_contain": ["IF", "NOT"],
                                "expected_values": ["Active", "Closed", "Closed", "Active"],
                                "desc": "Tickets!F2:F11 uses IF(NOT(...)) returning Active/Closed",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D2",
                        "On the 'BatchIDs' worksheet, in cell A2, use SEQUENCE to generate 8 rows of numbers "
                        "starting at 100 and incrementing by 25 (100, 125, ..., 275).",
                        [
                            "Select A2 on 'BatchIDs'.",
                            "Enter =SEQUENCE(8,1,100,25) and press Enter.",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "BatchIDs",
                                "cell": "A2",
                                "must_contain": ["SEQUENCE"],
                                "expected_value": 100,
                                "tol": 0.01,
                                "desc": "BatchIDs!A2 uses SEQUENCE(8,1,100,25)",
                            },
                            {
                                "type": "cells_exact",
                                "sheet": "BatchIDs",
                                "expected": {"A2": 100, "A5": 175, "A9": 275},
                                "desc": "BatchIDs!A2:A9 spills stepped numbers 100..275",
                            },
                        ],
                    ),
                    _task(
                        "T4",
                        "D4",
                        "On the 'Summary' worksheet, in cell B2, use COUNTIFS to count how many ticket orders "
                        "in Tickets!D2:D11 have Spend >= 150 AND <= 450.",
                        [
                            "Select B2 on 'Summary'.",
                            "Enter =COUNTIFS(Tickets!D2:D11,\">=150\",Tickets!D2:D11,\"<=450\").",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Summary",
                                "cell": "B2",
                                "must_contain": ["COUNTIFS"],
                                "expected_value": 5,
                                "tol": 0.01,
                                "desc": "Summary!B2 uses COUNTIFS returning 5 orders in [150, 450]",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D2",
                        "On the 'Archive' worksheet, delete ONLY cells A4:C4 and shift cells Up "
                        "(do NOT delete the entire row, so Column E notes remain intact).",
                        [
                            "Select A4:C4 on 'Archive'.",
                            "Right-click the selection > Delete... > Shift cells up > OK.",
                        ],
                        [
                            {
                                "type": "cells_exact",
                                "sheet": "Archive",
                                "expected": {"A4": "AR-4", "A5": "AR-5", "A6": None, "E4": "Keep-3"},
                                "desc": "Archive!A4:C4 deleted shifting up while Column E notes remain intact",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e4_p5",
                "title": "Project 5: IronPeak Manufacturing KPIs",
                "workbook": "exam4/P5_Manufacturing_KPIs.xlsx",
                "extra_files": [],
                "overview": (
                    "Consolidate production line metrics for IronPeak Manufacturing. Concatenate codes across "
                    "columns, sum output via named ranges, apply Bottom 10% and clear legacy conditional formatting, "
                    "transpose a rate table, and configure print centering and margins."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D4",
                        "On the 'Lines' worksheet, in cells E2:E9, use CONCAT on the range A2:C2 (=CONCAT(A2:C2)) "
                        "to join Plant, Line, and Shift into a single code.",
                        [
                            "Select E2 on 'Lines'.",
                            "Enter =CONCAT(A2:C2) and fill down through E9.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Lines",
                                "cells": ["E2", "E3", "E9"],
                                "must_contain": ["CONCAT"],
                                "expected_values": ["P1L1D", "P2L1N", "P1L4D"],
                                "desc": "Lines!E2:E9 uses CONCAT(A2:C2) returning combined codes",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D4",
                        "On the 'Lines' worksheet, name A2:A9 'PlantList' and D2:D9 'LineOutput'. "
                        "Then on 'Summary' in cell B2, enter =SUMIF(PlantList,\"P1\",LineOutput).",
                        [
                            "Select Lines!A2:A9 > type PlantList in Name Box > Enter.",
                            "Select Lines!D2:D9 > type LineOutput in Name Box > Enter.",
                            "On 'Summary', select B2 and enter =SUMIF(PlantList,\"P1\",LineOutput).",
                        ],
                        [
                            {
                                "type": "named_range",
                                "name": "PlantList",
                                "sheet": "Lines",
                                "range": "A2:A9",
                                "desc": "Named range 'PlantList' points to Lines!A2:A9",
                            },
                            {
                                "type": "named_range",
                                "name": "LineOutput",
                                "sheet": "Lines",
                                "range": "D2:D9",
                                "desc": "Named range 'LineOutput' points to Lines!D2:D9",
                            },
                            {
                                "type": "cell_formula",
                                "sheet": "Summary",
                                "cell": "B2",
                                "must_contain": ["SUMIF", "PLANTLIST", "LINEOUTPUT"],
                                "expected_value": 2000.0,
                                "tol": 1.0,
                                "desc": "Summary!B2 uses SUMIF with named ranges returning 2,000",
                            },
                        ],
                    ),
                    _task(
                        "T3",
                        "D2",
                        "On the 'Quality' worksheet, apply a Bottom 10% Conditional Formatting rule to B2:B16. "
                        "Then on the 'LegacyCF' worksheet, clear all Conditional Formatting rules from A2:D10.",
                        [
                            "On 'Quality', select B2:B16 > Home > Conditional Formatting > Top/Bottom Rules > Bottom 10%... > OK.",
                            "Switch to 'LegacyCF', select A2:D10 > Home > Conditional Formatting > Clear Rules > Clear Rules from Selected Cells.",
                        ],
                        [
                            {
                                "type": "conditional_formatting",
                                "sheet": "Quality",
                                "range": "B2:B16",
                                "rule_type": "top10",
                                "bottom": True,
                                "percent": True,
                                "desc": "Bottom 10% Conditional Formatting applied to Quality!B2:B16",
                            },
                            {
                                "type": "no_conditional_formatting",
                                "sheet": "LegacyCF",
                                "range": "A2:D10",
                                "desc": "Conditional Formatting cleared from LegacyCF!A2:D10",
                            },
                        ],
                    ),
                    _task(
                        "T4",
                        "D2",
                        "Copy cells A1:D2 on the 'Rates' worksheet and paste them transposed into A5:B8 "
                        "on the 'Summary' worksheet.",
                        [
                            "On 'Rates', select A1:D2 and press Ctrl+C.",
                            "On 'Summary', select A5 > Home > Paste dropdown > Transpose.",
                        ],
                        [
                            {
                                "type": "cells_exact",
                                "sheet": "Summary",
                                "expected": {"A5": "ShiftA", "B5": 45, "A8": "ShiftD", "B8": 55},
                                "desc": "Rates!A1:D2 pasted transposed into Summary!A5:B8",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "On the 'Lines' worksheet, configure Page Setup to Center Horizontally AND Vertically, "
                        "and set Top and Bottom margins to 0.5 inches.",
                        [
                            "Select 'Lines' > Page Layout > Margins > Custom Margins...",
                            "Set Top: 0.5 and Bottom: 0.5, check both Horizontally and Vertically, then click OK.",
                        ],
                        [
                            {
                                "type": "page_setup",
                                "sheet": "Lines",
                                "center_horizontal": True,
                                "center_vertical": True,
                                "margin_top": 0.5,
                                "margin_bottom": 0.5,
                                "desc": "'Lines' centered horizontally/vertically with 0.5 in top/bottom margins",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e4_p6",
                "title": "Project 6: AeroGrid Energy Trends",
                "workbook": "exam4/P6_Energy_Charts.xlsx",
                "extra_files": [],
                "overview": (
                    "Build specialized clean-energy charts for AeroGrid. Create a 2-D Area chart and an "
                    "XY (Scatter) chart, move a chart onto an existing Dashboard worksheet, remove its legend "
                    "and set Alt Text, and highlight First/Last Sparkline points."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D5",
                        "On the 'Output' worksheet, create a 2-D Area chart from A1:C7, set its title to "
                        "'Monthly Clean Energy', and place the Legend at the Top.",
                        [
                            "Select A1:C7 on 'Output' > Insert > Line or Area Chart > 2-D Area.",
                            "Change title to Monthly Clean Energy, click '+' > Legend arrow > Top.",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Output",
                                "chart_type": "area",
                                "title": "Monthly Clean Energy",
                                "legend_pos": "t",
                                "desc": "2-D Area chart titled 'Monthly Clean Energy' with Top Legend on 'Output'",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D5",
                        "On the 'Efficiency' worksheet, create an XY (Scatter) chart from A1:B9 and set its "
                        "title to 'Temp vs Efficiency'.",
                        [
                            "Select A1:B9 on 'Efficiency' > Insert > Insert Scatter (X, Y) Chart > Scatter.",
                            "Change the chart title to Temp vs Efficiency.",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Efficiency",
                                "chart_type": "scatter",
                                "title": "Temp vs Efficiency",
                                "desc": "XY (Scatter) chart titled 'Temp vs Efficiency' on 'Efficiency'",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D5",
                        "Move the existing chart on the 'DraftChart' worksheet as an object into the existing "
                        "'Dashboard' worksheet.",
                        [
                            "Click the chart on 'DraftChart' > Chart Design > Move Chart.",
                            "Select 'Object in:', choose Dashboard from the dropdown, and click OK.",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Dashboard",
                                "title": "Grid Storage Capacity",
                                "desc": "Chart moved to 'Dashboard' worksheet",
                            },
                            {
                                "type": "no_charts",
                                "sheet": "DraftChart",
                                "desc": "No charts remain on 'DraftChart'",
                            },
                        ],
                    ),
                    _task(
                        "T4",
                        "D5",
                        "On the 'Dashboard' worksheet, remove (hide) the Legend from the moved chart and set "
                        "its Alt Text description to 'Annual grid storage capacity'.",
                        [
                            "Click the chart on 'Dashboard' > click '+' (Chart Elements) > uncheck Legend.",
                            "Right-click the chart border > View Alt Text > enter Annual grid storage capacity.",
                        ],
                        [
                            {
                                "type": "chart",
                                "sheet": "Dashboard",
                                "legend_absent": True,
                                "alt_text": "Annual grid storage capacity",
                                "desc": "Dashboard chart legend removed and Alt Text set",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D2",
                        "On the 'Output' worksheet, insert Line Sparklines in D2:D7 from B2:C7 and enable "
                        "both 'First Point' and 'Last Point'.",
                        [
                            "Select D2:D7 on 'Output' > Insert > Sparklines > Line.",
                            "Data Range: B2:C7, Location Range: $D$2:$D$7 > OK.",
                            "On the Sparkline tab, check 'First Point' and 'Last Point'.",
                        ],
                        [
                            {
                                "type": "sparkline",
                                "sheet": "Output",
                                "spark_type": "line",
                                "location": "D2:D7",
                                "first_point": True,
                                "last_point": True,
                                "desc": "Line Sparklines in Output!D2:D7 with First Point and Last Point enabled",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "e4_p7",
                "title": "Project 7: Meridian Global Sales Review",
                "workbook": "exam4/P7_Global_Sales.xlsx",
                "extra_files": [],
                "overview": (
                    "Finalize the Q4 executive sales workbook for Meridian Global. Append a new deal record to "
                    "an existing table, filter by region, compute conditional deal averages, apply Good style "
                    "and Shrink to Fit, and add a Notes sheet and workbook description."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D3",
                        "On the 'Deals' worksheet, add a new row immediately below 'DealTbl' (in A12:E12) with "
                        "values: DealID='DL-11', Region='APAC', Product='Cloud', Amount=42000, Stage='Won' "
                        "(so DealTbl expands to A1:E12).",
                        [
                            "Click A12 on 'Deals' and enter DL-11, then APAC in B12, Cloud in C12, 42000 in D12, Won in E12.",
                            "Verify DealTbl automatically expanded to include Row 12.",
                        ],
                        [
                            {
                                "type": "table",
                                "sheet": "Deals",
                                "name": "DealTbl",
                                "min_rows": 12,
                                "desc": "DealTbl expanded to at least 12 rows (A1:E12)",
                            },
                            {
                                "type": "cells_exact",
                                "sheet": "Deals",
                                "expected": {"A12": "DL-11", "B12": "APAC", "D12": 42000, "E12": "Won"},
                                "desc": "Deals!A12:E12 contains the appended DL-11 record",
                            },
                        ],
                    ),
                    _task(
                        "T2",
                        "D3",
                        "On the 'Deals' worksheet, filter the 'DealTbl' table to display ONLY rows where "
                        "Region is 'APAC'.",
                        [
                            "Click the filter dropdown on the 'Region' header (B1).",
                            "Uncheck '(Select All)', check ONLY 'APAC', and click OK.",
                        ],
                        [
                            {
                                "type": "filter_active",
                                "sheet": "Deals",
                                "filter_value": "APAC",
                                "desc": "DealTbl filtered to show only Region = 'APAC'",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D4",
                        "On the 'Executive' worksheet, in cell B2, use AVERAGEIF to calculate the average "
                        "Amount in Deals!D2:D12 for deals greater than or equal to 30000.",
                        [
                            "Select B2 on 'Executive'.",
                            "Enter =AVERAGEIF(Deals!D2:D12,\">=30000\") and press Enter.",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Executive",
                                "cell": "B2",
                                "must_contain": ["AVERAGEIF"],
                                "expected_value": 40000.0,
                                "tol": 1.0,
                                "desc": "Executive!B2 uses AVERAGEIF for >= 30000 (= 40,000)",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D2",
                        "On the 'Executive' worksheet, apply the 'Good' Cell Style to cell B2 and enable "
                        "'Shrink to Fit' on cells A4:B4.",
                        [
                            "Select B2 on 'Executive' > Home > Cell Styles > Good.",
                            "Select A4:B4 > press Ctrl+1 > Alignment tab > check 'Shrink to fit' > OK.",
                        ],
                        [
                            {
                                "type": "cell_align_and_style",
                                "sheet": "Executive",
                                "cells": ["B2"],
                                "style_contains": "Good",
                                "desc": "Executive!B2 uses 'Good' cell style",
                            },
                            {
                                "type": "cell_align_and_style",
                                "sheet": "Executive",
                                "cells": ["A4", "B4"],
                                "shrink_to_fit": True,
                                "desc": "Executive!A4:B4 has Shrink to Fit enabled",
                            },
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "Insert a new worksheet named 'Notes' at the very end of the workbook, and set the "
                        "workbook's Comments (Description) property to 'Q4 Executive Review'.",
                        [
                            "Click the '+' button to insert a new sheet, rename it to Notes, and drag it to the last tab position.",
                            "Go to File > Info > Properties > Show All Properties > enter Q4 Executive Review in Comments.",
                        ],
                        [
                            {
                                "type": "sheet_index",
                                "sheet": "Notes",
                                "index": -1,
                                "desc": "'Notes' worksheet exists at the end of the workbook",
                            },
                            {
                                "type": "workbook_property",
                                "prop": "description",
                                "expected": "Q4 Executive Review",
                                "desc": "Workbook Comments/Description property is 'Q4 Executive Review'",
                            },
                        ],
                    ),
                ],
            },
        ],
    },
    # =========================================================================
    # SKILL REVIEW — High-Trap MO-210 Edge Cases (4 Projects x 5 Tasks = 20 Tasks)
    # =========================================================================
    {
        "id": "skill_review_traps",
        "title": "Skill Review: High-Trap MO-210 Edge Cases",
        "subtitle": "Targeted Trap Drill • 4 Projects • 20 Tasks",
        "duration_minutes": 35,
        "passing_score": 700,
        "description": (
            "Focused drill on the most common score-losing traps in real MO-210 exams: "
            "mixed references, RANDBETWEEN/UNIQUE, multi-column Remove Duplicates, Fit Width vs Fit Sheet, "
            "2-row Print Titles, non-adjacent chart ranges, and Win/Loss Sparklines."
        ),
        "projects": [
            {
                "id": "sr_p1",
                "title": "Trap Lab 1: Dynamic 365 & Reference Traps",
                "workbook": "skill_review/SR1_Formula_Traps.xlsx",
                "extra_files": [],
                "overview": (
                    "Master high-risk formula tasks: RANDBETWEEN, UNIQUE, multi-criteria COUNTIFS, "
                    "mixed references ($B2 * C$1), and blank-ignoring TEXTJOIN."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D2",
                        "On the 'RandomIDs' worksheet, in cells A2:A11, use RANDBETWEEN to generate random "
                        "integers between 100 and 500 inclusive.",
                        [
                            "Select A2 on 'RandomIDs', enter =RANDBETWEEN(100,500), and fill down through A11.",
                        ],
                        [
                            {
                                "type": "randbetween_check",
                                "sheet": "RandomIDs",
                                "cells": ["A2", "A5", "A11"],
                                "low": 100,
                                "high": 500,
                                "desc": "RandomIDs!A2:A11 uses RANDBETWEEN(100,500) with valid values",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D4",
                        "On the 'Departments' worksheet, in cell E2, use the UNIQUE function to extract "
                        "the list of unique departments from B2:B13.",
                        [
                            "Select E2 on 'Departments'.",
                            "Type =UNIQUE(B2:B13) and press Enter.",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Departments",
                                "cell": "E2",
                                "must_contain": ["UNIQUE"],
                                "expected_value": "Engineering",
                                "desc": "Departments!E2 uses UNIQUE(B2:B13) spilling unique departments",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D4",
                        "On the 'Departments' worksheet, in cell H2, use COUNTIFS to count employees where "
                        "Region (C2:C13) is 'North' AND Bonus (D2:D13) is >= 500.",
                        [
                            "Select H2 on 'Departments'.",
                            "Type =COUNTIFS(C2:C13,\"North\",D2:D13,\">=500\") and press Enter.",
                        ],
                        [
                            {
                                "type": "cell_formula",
                                "sheet": "Departments",
                                "cell": "H2",
                                "must_contain": ["COUNTIFS"],
                                "expected_value": 4,
                                "tol": 0.01,
                                "desc": "Departments!H2 uses COUNTIFS returning 4 matching records",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D4",
                        "On the 'Matrix' worksheet, enter ONE formula in cell B2 using mixed references "
                        "(=$A2*B$1) and fill it across and down to populate B2:E5.",
                        [
                            "Select B2 on 'Matrix'.",
                            "Type =$A2*B$1 and press Enter (lock column A, lock row 1).",
                            "Fill right to E2, then fill down to E5.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Matrix",
                                "cells": ["B2", "E2", "B5", "E5"],
                                "must_contain": ["$A", "$1"],
                                "expected_values": [10, 40, 40, 160],
                                "tol": 0.01,
                                "desc": "Matrix!B2:E5 uses mixed references ($A / $1) accurately",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D4",
                        "On the 'Codes' worksheet, in cells E2:E6, use TEXTJOIN with delimiter '-' and "
                        "ignore_empty set to TRUE to combine A2:C2.",
                        [
                            "Select E2 on 'Codes'.",
                            "Type =TEXTJOIN(\"-\",TRUE,A2:C2) and fill down through E6.",
                        ],
                        [
                            {
                                "type": "range_formula",
                                "sheet": "Codes",
                                "cells": ["E2", "E3", "E6"],
                                "must_contain": ["TEXTJOIN"],
                                "expected_values": ["US-NY-01", "UK-02", "JP-TYO-05"],
                                "desc": "Codes!E2:E6 uses TEXTJOIN('-', TRUE, A2:C2) skipping empty cells",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "sr_p2",
                "title": "Trap Lab 2: Tables, Totals & Deduplication",
                "workbook": "skill_review/SR2_Table_Traps.xlsx",
                "extra_files": [],
                "overview": (
                    "Avoid classic Table pitfalls: forgetting to rename a table, leaving Total Row on SUM "
                    "instead of AVERAGE, deduplicating on multiple specific columns, and Convert to Range."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D3",
                        "On the 'Q4' worksheet, convert A4:E13 into an Excel Table with headers and "
                        "rename the table to 'SalesQ4'.",
                        [
                            "Select A4:E13 on 'Q4' > Insert > Table > OK.",
                            "On Table Design, change Table Name to SalesQ4 and press Enter.",
                        ],
                        [
                            {
                                "type": "table",
                                "sheet": "Q4",
                                "name": "SalesQ4",
                                "ref_start": "A4",
                                "desc": "Table 'SalesQ4' created on 'Q4' starting at A4",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D3",
                        "Enable the Total Row on 'SalesQ4' and change cell E14 from Sum to AVERAGE.",
                        [
                            "Click inside SalesQ4 > Table Design > check 'Total Row'.",
                            "Select E14, click the dropdown arrow, and choose Average.",
                        ],
                        [
                            {
                                "type": "table_total_row",
                                "sheet": "Q4",
                                "name": "SalesQ4",
                                "total_cell": "E14",
                                "subtotal_code": "101",
                                "expected_value": 1650.0,
                                "tol": 1.0,
                                "desc": "SalesQ4 Total Row uses AVERAGE in E14 (= 1,650)",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D3",
                        "On the 'Dedupe' worksheet, remove duplicate rows from table 'OrderLog' based ONLY "
                        "on BOTH 'OrderID' and 'Region' columns.",
                        [
                            "Click inside OrderLog on 'Dedupe' > Table Design > Remove Duplicates.",
                            "Click Unselect All, check ONLY 'OrderID' and 'Region', and click OK.",
                        ],
                        [
                            {
                                "type": "row_count_nonempty",
                                "sheet": "Dedupe",
                                "col": "A",
                                "start_row": 2,
                                "expected_count": 7,
                                "desc": "OrderLog deduplicated on OrderID + Region (7 unique rows remain)",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D3",
                        "On the 'Q4' worksheet, sort 'SalesQ4' by 'Region' (A to Z), then by 'Amount' "
                        "(Largest to Smallest).",
                        [
                            "Click inside SalesQ4 > Data > Sort.",
                            "Level 1: Region (A to Z). Add Level: Amount (Largest to Smallest) > OK.",
                        ],
                        [
                            {
                                "type": "sorted_check",
                                "sheet": "Q4",
                                "start_row": 5,
                                "end_row": 13,
                                "keys": [("B", False), ("E", True)],
                                "desc": "SalesQ4 sorted by Region (A-Z), then Amount (Largest to Smallest)",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D3",
                        "On the 'LegacyData' worksheet, convert the 'OldTable' table to a normal cell range "
                        "without deleting its data.",
                        [
                            "Click inside OldTable on 'LegacyData' > Table Design > Convert to Range > Yes.",
                        ],
                        [
                            {
                                "type": "table_absent",
                                "sheet": "LegacyData",
                                "name": "OldTable",
                                "keep_cell": "A2",
                                "desc": "OldTable converted to a normal range on 'LegacyData'",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "sr_p3",
                "title": "Trap Lab 3: Print Setup, Views & Metadata",
                "workbook": "skill_review/SR3_Workbook_Traps.xlsx",
                "extra_files": [],
                "overview": (
                    "Drill tricky workbook settings: multi-row Print Titles, Fit All Columns (not Fit Sheet), "
                    "Status/Category metadata, comment cleanup, unhide sheets, and freezing 2 rows + 2 columns."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D1",
                        "On the 'Ledger' worksheet, set the Print Area to A1:F18 and configure Rows 1 through 2 "
                        "($1:$2) to repeat at the top of every printed page.",
                        [
                            "Select A1:F18 on 'Ledger' > Page Layout > Print Area > Set Print Area.",
                            "Go to Page Layout > Print Titles > 'Rows to repeat at top': $1:$2 > OK.",
                        ],
                        [
                            {
                                "type": "page_setup",
                                "sheet": "Ledger",
                                "print_area": "A1:F18",
                                "print_title_rows": "1:2",
                                "desc": "'Ledger' Print Area = A1:F18 and Print Titles Rows = 1:2",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D1",
                        "Configure the 'Ledger' worksheet scaling to Fit All Columns on One Page "
                        "(Width: 1 page, Height: Automatic).",
                        [
                            "On 'Ledger', go to Page Layout > Scale to Fit > Width: 1 page, Height: Automatic.",
                        ],
                        [
                            {
                                "type": "page_setup",
                                "sheet": "Ledger",
                                "fit_width": 1,
                                "fit_height": 0,
                                "fit_to_page": True,
                                "desc": "'Ledger' scaled to Width=1 page, Height=Automatic (0)",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D1",
                        "Set the workbook Status property to 'Final' and Category property to 'Finance'.",
                        [
                            "Go to File > Info > Properties > click 'Show All Properties'.",
                            "Enter Final in Status and Finance in Category.",
                        ],
                        [
                            {
                                "type": "workbook_property",
                                "prop": "contentStatus",
                                "expected": "Final",
                                "desc": "Workbook Status property is 'Final'",
                            },
                            {
                                "type": "workbook_property",
                                "prop": "category",
                                "expected": "Finance",
                                "desc": "Workbook Category property is 'Finance'",
                            },
                        ],
                    ),
                    _task(
                        "T4",
                        "D1",
                        "Delete all comments/notes on the 'Audit' worksheet and unhide the 'Confidential' worksheet.",
                        [
                            "On 'Audit', delete all comments/notes via Review tab or right-click.",
                            "Right-click any sheet tab > Unhide... > select 'Confidential' > OK.",
                        ],
                        [
                            {
                                "type": "no_comments",
                                "sheet": "Audit",
                                "desc": "All comments/notes removed from 'Audit'",
                            },
                            {
                                "type": "sheet_state",
                                "sheet": "Confidential",
                                "state": "visible",
                                "desc": "'Confidential' worksheet is unhidden",
                            },
                        ],
                    ),
                    _task(
                        "T5",
                        "D1",
                        "On the 'Ledger' worksheet, freeze the first 2 rows (Rows 1–2) AND the first 2 columns "
                        "(Columns A–B) simultaneously.",
                        [
                            "Click cell C3 on 'Ledger' (the intersection below Row 2 and right of Column B).",
                            "Go to View > Freeze Panes > Freeze Panes.",
                        ],
                        [
                            {
                                "type": "freeze_panes",
                                "sheet": "Ledger",
                                "expected": "C3",
                                "desc": "Rows 1-2 and Columns A-B frozen on 'Ledger' (freeze_panes = C3)",
                            }
                        ],
                    ),
                ],
            },
            {
                "id": "sr_p4",
                "title": "Trap Lab 4: Charts, Sparklines & Formatting",
                "workbook": "skill_review/SR4_Visual_Traps.xlsx",
                "extra_files": [],
                "overview": (
                    "Practice precision visual tasks: charting non-adjacent columns, moving to a Chart Sheet "
                    "with Alt Text, Above Average conditional formatting, Win/Loss Sparklines with Negative Points, "
                    "and Clear Formats without losing text."
                ),
                "tasks": [
                    _task(
                        "T1",
                        "D5",
                        "On the 'Revenue' worksheet, create a Clustered Column chart plotting ONLY the "
                        "non-adjacent ranges A1:A7 (Branch) and D1:D7 (Net Profit), titled 'Branch Net Profit'.",
                        [
                            "Select A1:A7 on 'Revenue', hold Ctrl, then select D1:D7.",
                            "Go to Insert > Insert Column or Bar Chart > Clustered Column.",
                            "Change the chart title to Branch Net Profit.",
                            "(Note: Task 2 will move this chart to a new Chart Sheet — you may complete T1 & T2 together.)",
                        ],
                        [
                            {
                                "type": "chart_anywhere",
                                "preferred_sheets": ["Revenue", "RevenueChart"],
                                "chart_type": "col",
                                "title": "Branch Net Profit",
                                "series_ref_contains": "$D$",
                                "desc": "Clustered Column chart titled 'Branch Net Profit' plotting Column D",
                            }
                        ],
                    ),
                    _task(
                        "T2",
                        "D5",
                        "Move the 'Branch Net Profit' chart to a new Chart Sheet named 'RevenueChart' "
                        "and set its Alt Text description to 'Annual revenue comparison'.",
                        [
                            "Select the chart > Chart Design > Move Chart > New sheet: RevenueChart > OK.",
                            "Right-click the chart area > View Alt Text > type Annual revenue comparison.",
                        ],
                        [
                            {
                                "type": "chartsheet_exists",
                                "name": "RevenueChart",
                                "alt_text": "Annual revenue comparison",
                                "desc": "Chart Sheet 'RevenueChart' exists with required Alt Text",
                            }
                        ],
                    ),
                    _task(
                        "T3",
                        "D2",
                        "On the 'Metrics' worksheet, apply an 'Above Average' Conditional Formatting rule "
                        "to cells B2:B11.",
                        [
                            "Select B2:B11 on 'Metrics'.",
                            "Go to Home > Conditional Formatting > Top/Bottom Rules > Above Average... > OK.",
                        ],
                        [
                            {
                                "type": "conditional_formatting",
                                "sheet": "Metrics",
                                "range": "B2:B11",
                                "rule_type": "aboveAverage",
                                "desc": "Above Average Conditional Formatting applied to Metrics!B2:B11",
                            }
                        ],
                    ),
                    _task(
                        "T4",
                        "D2",
                        "On the 'Variance' worksheet, insert Win/Loss Sparklines in E2:E9 using B2:D9 "
                        "and enable 'Negative Points'.",
                        [
                            "Select E2:E9 on 'Variance'.",
                            "Go to Insert > Sparklines > Win/Loss.",
                            "Data Range: B2:D9, Location Range: $E$2:$E$9 > OK.",
                            "On the Sparkline tab, check 'Negative Points'.",
                        ],
                        [
                            {
                                "type": "sparkline",
                                "sheet": "Variance",
                                "spark_type": "stacked",
                                "location": "E2:E9",
                                "negative_points": True,
                                "desc": "Win/Loss Sparklines in Variance!E2:E9 with Negative Points enabled",
                            }
                        ],
                    ),
                    _task(
                        "T5",
                        "D2",
                        "On the 'Metrics' worksheet, clear ONLY the formatting from cells A13:D13 "
                        "(keeping the text values intact).",
                        [
                            "Select A13:D13 on 'Metrics'.",
                            "Go to Home > Editing > Clear dropdown > Clear Formats.",
                        ],
                        [
                            {
                                "type": "clear_formats",
                                "sheet": "Metrics",
                                "cells": ["A13", "B13", "C13", "D13"],
                                "desc": "Formatting cleared from Metrics!A13:D13 while values remain",
                            }
                        ],
                    ),
                ],
            },
        ],
    },
]
