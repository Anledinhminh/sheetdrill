# Changelog

All notable changes to **SheetDrill** will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.2.0] - 2026-11-28

### Changed
- **Linear Precision UI/UX Redesign (`web/index.html`):** Rebuilt Light and Dark themes on a neutral Zinc palette with hairline borders, subtle dual-layer shadows, inner top highlights, and `tabular-nums` alignment across timers, counters, KPIs, and score breakdowns.
- **2-Column Bento Launcher Dashboard:** Upgraded the dashboard to display the KPI strip alongside the D1–D5 Domain Readiness summary and arranged all 5 practice sets into a compact 2-column Bento grid.
- **Unified Exam Command Deck:** Merged the top bar and task strip into a single streamlined 40px top command rail with inline task pills (`Ov`, `T1..T5`) and moved secondary window/workspace actions (`Snap Windows`, `Always on Top`, `Bar Height`, `Toggle Theme`, `Open Project Folder`, `Keyboard Shortcuts`, `Restart Project`) into a clean utilities popover (`⋯`), reclaiming vertical height for reading prompts.
- **Grading Busy Feedback & Active Report Filters:** Added explicit disabled/progress labels (`Checking...`, `Grading...`) while Excel saves and grades, plus active visual state styling on Score Report task filters.
- **Synced Standalone HTML Score Report (`grader.py`):** Updated the exported HTML score report stylesheet to match the Linear Precision palette.

## [1.1.2] - 2026-11-26

### Added
- **Excel 365 Practice Exam 4 (`practice_exam_4`):** Added 7 clean-room projects (35 new tasks, expanding the bank to **160 tasks across 32 projects**) covering offset CSV import (`A4`), deleting and renaming sheets, Print Headings & Columns to Repeat at Left (`$A:$A`), Page Layout view & custom Zoom (`85%`), `mailto:` email hyperlinks, Custom `00000` number format, `Accent1` / `Good` Cell Styles, Center/Middle alignment & Shrink to Fit, Between / Text-that-Contains / Bottom 10% Conditional Formatting, Sparklines with Low Point / Markers / First & Last Points, 3-level sorting, `SUMIF`/`COUNTIF` wildcards, nested `IF` & `IF(NOT(...))`, stepped `SEQUENCE(8,1,100,25)`, Shift-Cells-Up partial deletion, 2-D Area & XY Scatter charts, moving a chart to an existing worksheet, removing chart Legends, and appending rows to an Excel Table.
- **Grader & UI Enhancements:** Added `sheet_absent`, `no_charts`, `cell_align_and_style`, `legend_absent`, `print_headings`, `print_title_cols`, `center_vertical`, `margin_top`/`bottom`, `zoom`, `custom_contains`, `between`/`containsText`/`bottom`/`percent` CF rules, and `table` `min_rows`; added `NOT` highlighting and a 5th accent color in the launcher.
- **Live-Excel 160-Task Verification:** Extended `tests/test_live_excel_roundtrip.py` to solve and verify all 160/160 tasks through real Microsoft Excel 365 COM.

## [1.1.1] - 2026-11-26

### Added
- **Excel 365 Practice Exam 3 (`practice_exam_3`):** Added 7 clean-room projects (35 new tasks, expanding the bank to **125 tasks across 25 projects**) covering `PROPER`/`TRIM`, `COUNT` vs `COUNTA`, `AVERAGEIFS`, `IF(AND/OR)`, `SORT(UNIQUE)`, Show Formulas, Remove Hyperlink, Custom Headers (`&F`, `&D`), Column Width, Unmerge & Indent, Accounting/Short Date formats, Delete Rows, Multi-Sheet Grouping, 3-Color Scales, Icon Sets, Top 5 & Duplicate Values CF, Fit Sheet `1x1`, Page Break Preview, Table Options (`Banded Columns`, `Last Column`, `Filter Button`), Structured Row Formulas, `COUNT`/`MAX` Total Rows, Numeric Filters, Chart Switch Row/Column, Add Data Series, Axis Titles, Chart Styles, Stacked Column, and 3-D Pie Percentage Data Labels.
- **Launcher & Training Mode UX:** Added **Domain Readiness (D1–D5)** summary bars on the dashboard (persisting `domain_stats` in `reports/history.json`), **Click-to-Copy** on quoted pills in Training Mode, and an automatic Windows **Regional List Separator** (`;` vs `,`) hint in the Help Drawer.
- **Live-Excel 125-Task Verification:** Extended `tests/test_live_excel_roundtrip.py` to solve and verify all 125/125 tasks through real Microsoft Excel 365 COM.

### Fixed
- **Excel 365 Table `Filter Button` off (`hiddenButton="1"`):** Recognized `<autoFilter>` columns with `hiddenButton="1"` when Filter Button is disabled in Excel.
- **Structured Row Formulas (`[[#This Row],[...]]`):** Accepted both `[@Col]` and OpenXML-serialized `Table[[#This Row],[Col]]` syntax in `range_formula` checks.
- **Chart Style inspection (`xl/charts/style*.xml`):** Parsed linked `cs:chartStyle[@id]` alongside `<c14:style>` / `<c:style>` when verifying Chart Style updates.
- **Short Date vs Long Date baseline:** Guarded `date_short` checks against long-date formats (`mmmm`/`dddd`).

## [1.1.0] - 2026-11-26

### Added
- **Single-Task Instant Check (`Check Task`, `Ctrl+Shift+C`):** Added `/api/grade_task` and `grader.grade_single_task()` so Training Mode learners can verify the active task immediately without grading all tasks in the project.
- **Jump-to-Sheet Focus (`Go to Sheet`, `Ctrl+Shift+F`):** Added `/api/focus_task` and `ExcelController.focus_sheet()` to activate the target visible worksheet and starting cell in Microsoft Excel directly from the exam bar.
- **Live-Excel 90-Task Round-Trip Verification Suite:** Added `tests/test_live_excel_roundtrip.py` (opt-in via `SHEETDRILL_LIVE_EXCEL=1` on Windows) driving real Microsoft Excel 365 via COM to solve and save all 18 projects (90 tasks) and verify 90/90 PASS.

### Fixed
- **Root-relative OPC target normalization:** Fixed `_get_sheet_xml_map()` and `_get_rels_for_part()` so leading `/` targets (e.g. `/xl/worksheets/sheet1.xml`, `/xl/drawings/drawing1.xml`) resolve cleanly without double `xl/xl/` prefixes.
- **Excel 365 Tab Color resolution:** Added `xl/theme/theme1.xml` `<a:clrScheme>` lookup (`_resolve_theme_rgb`) and relaxed blue-channel thresholds so Excel 365 Aptos Blue accents and Standard Dark Blue (`#002060`) pass accurately.
- **Conditional Formatting (`x14` extensions & partial clears):** Added XML fallback for `<x14:conditionalFormatting>` Data Bars and cell-set coverage checks (`_expand_sqref`) so split/extended rules pass and partial rule removals fail properly.
- **Worksheet-scoped & exclusive AutoFilters:** Scoped `filter_active` to the target worksheet and its linked tables, rejecting multi-select filters when an exclusive value is required.
- **Multi-group Sparklines & Chart series matching:** Aggregated `<sqref>` cells across matching `<sparklineGroup>` nodes and improved column-letter series matching and `table_total_row` formula extraction.

## [1.0.2] - 2026-11-26

### Fixed
- **Prompt & Help syntax highlighter (`formatPrompt`):** Replaced chained regex replacements with a single-pass lexical tokenizer so English apostrophes (e.g., `workbook's`, `chart's`) no longer corrupt quoted badges, sheet names like `'Q4'` no longer produce nested spans, full Excel formulas render cleanly as single unbroken pills, and whitespace inside quoted delimiters (such as `', '`) is preserved.

## [1.0.1] - 2026-11-26

### Fixed
- **OpenXML `fitToWidth` / `fitToHeight` default handling:** Correctly treat omitted `fitToWidth` / `fitToHeight` attributes as `1` per ECMA-376 when Microsoft Excel saves *Fit All Columns on One Page* (`fitToPage="1"`, `fitToHeight="0"`).
- **Table-scoped Print Area (`_xlnm.Print_Area`):** Resolve structured table references (such as `CourseList[#All]`) directly from `xl/workbook.xml` when Excel saves a Print Area matching a Table's range.
- **Excel 365 Dynamic Array Formulas (`ArrayFormula`):** Support `openpyxl`'s `ArrayFormula` objects so dynamic 365 formulas (`SEQUENCE`, `UNIQUE`, etc.) grade accurately after Excel saves them.
- **Chart Title & Chart Sheet parsing:** Extract only the top-level `<c:chart>/<c:title>` (preventing Axis Titles from polluting the chart title), support 3-D chart tags, and handle direct Chart Sheet XML relationships + Alt Text.
- **AutoFilter & Document Inspector compatibility:** Accept `<customFilter>` alongside `<filter>` and honor `removePersonalInformation="1"` when checking cleared workbook metadata.

## [1.0.0] - 2026-11-26

### Added
- Modern frameless desktop UI running via Microsoft Edge / Chrome `--app` mode with automatic bottom docking and Excel top-snapping on Windows.
- Three original clean-room MO-210 practice sets (18 projects, 90 graded tasks total):
  - **Excel 365 Practice Exam 1** (7 projects, 35 tasks, 50 minutes)
  - **Excel 365 Practice Exam 2** (7 projects, 35 tasks, 50 minutes)
  - **Skill Review: High-Trap MO-210 Edge Cases** (4 projects, 20 tasks, 35 minutes)
- Dual practice modes: **Training Mode** (step-by-step Help, instant per-project grading, pauseable timer) and **Testing Mode** (strict countdown timer, scaled score /1000).
- OpenXML + `openpyxl` automated grading engine supporting formulas, dynamic array functions (`SEQUENCE`, `UNIQUE`), named ranges, tables, styles, Total Rows, deduplication, sorting, AutoFilters, Sparklines, Charts, Chart Sheets, Alt Text, Conditional Formatting, Page Setup, Freeze Panes, Document Properties, and Comments.
- Standalone HTML Score Report generator and persistent local score history (`reports/history.json`).
- `src/` package layout, `pyproject.toml`, CLI flags (`--port`, `--no-browser`, `--generate-templates`, `--debug`), comprehensive test suite, GitHub Actions CI, and full legal/trademark compliance docs (`LICENSE`, `LEGAL.md`, `CONTRIBUTING.md`, `SECURITY.md`).
