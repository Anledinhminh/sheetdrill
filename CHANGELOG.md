# Changelog

All notable changes to **SheetDrill** will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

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
