# Changelog

All notable changes to **SheetDrill** will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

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
