<p align="center">
  <img src="docs/banner.svg" alt="SheetDrill — Interactive Spreadsheet Practice Simulator" width="100%" />
</p>

# SheetDrill

**Open-source interactive spreadsheet practice simulator and automated grader aligned with the Microsoft Excel (Microsoft 365 Apps) Associate (`MO-210`) public skills outline.**

[![CI](https://github.com/Anledinhminh/sheetdrill/actions/workflows/ci.yml/badge.svg)](https://github.com/Anledinhminh/sheetdrill/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/Anledinhminh/sheetdrill?color=10B981)](https://github.com/Anledinhminh/sheetdrill/releases)
[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](pyproject.toml)
[![License: MIT](https://img.shields.io/badge/License-MIT-16A34A.svg)](LICENSE)
[![Platform](https://img.shields.io/badge/Platform-Windows%2010%2F11%20%2B%20Excel-0067B8)](#requirements)

> **Disclaimer:** SheetDrill is an independent, non-commercial, open-source educational tool. It is **not** affiliated with, authorized, sponsored, or endorsed by Microsoft Corporation, Certiport (a Pearson VUE business), or GMetrix LLC. All practice scenarios, workbooks, and datasets are 100% original clean-room educational exercises. See [LEGAL.md](LEGAL.md) for complete trademark and licensing details.

---

## Key Features

- **Real Microsoft Excel Integration (Windows):** Automatically launches your locally installed Microsoft Excel, opens each project workbook, forces recalculation before grading, and snaps Excel cleanly above the compact bottom exam bar.
- **Frameless Native-Feel UI:** Runs offline in Microsoft Edge or Google Chrome `--app` mode with Compact/Expand height presets, 1-click **Snap**, optional **Pin on Top**, custom in-app dialogs, and syntax-highlighted task prompts.
- **160 Original Clean-Room Practice Tasks (5 Sets, 32 Projects):**
  1. **Excel 365 Practice Exam 1** — 7 Projects, 35 Tasks, 50 min (Domains 1–5)
  2. **Excel 365 Practice Exam 2** — 7 Projects, 35 Tasks, 50 min (Domains 1–5)
  3. **Excel 365 Practice Exam 3** — 7 Projects, 35 Tasks, 50 min (Domains 1–5)
  4. **Excel 365 Practice Exam 4** — 7 Projects, 35 Tasks, 50 min (Domains 1–5)
  5. **Skill Review: High-Trap MO-210 Edge Cases** — 4 Projects, 20 Tasks, 35 min (focused drill on high-risk mistakes)
- **Training Mode & Testing Mode:**
  - *Training Mode:* Step-by-step Solution Guide, instant single-task **Check Task** & per-project **Grade Project** diagnostics, **Go to Sheet** focus jump, click-to-copy string pills, regional formula separator hints, and pauseable timer.
  - *Testing Mode:* Strict countdown timer, scaled score out of **1000** (passing threshold `700`), 5-Domain performance breakdown, dashboard Domain Readiness tracking, and standalone HTML Score Reports exported to `reports/`.
- **Deep OpenXML + `openpyxl` Auto-Grader:** Verifies live formulas & evaluated values (`SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `AVERAGEIF`, `IF`/`AND`/`OR`, `LEFT/RIGHT/MID/PROPER/TRIM`, `CONCAT`, `TEXTJOIN`, `SEQUENCE`, `UNIQUE`, `SORT`, `RANDBETWEEN`), Named Ranges, Tables & Total Rows, multi-level sorting, AutoFilters, Conditional Formatting (Highlight, Data Bars, Color Scales, Icon Sets, Top N, Duplicates), Sparklines, Charts (Axis Titles, Switch Row/Column, Chart Styles, Stacked/3-D Pie), Chart Sheets, Alt Text, Page Setup, Views, Freeze Panes, Document Properties, and Comments.
- **Clean Git Architecture:** Zero binary `.xlsx` templates committed to source control—all starter workbooks and `.csv`/`.txt` sources are generated deterministically on first launch.

---

## Requirements

- **OS:** Windows 10 or Windows 11 (for live Microsoft Excel COM automation & window docking; core grader and test suite run cross-platform on Linux/macOS too)
- **Spreadsheet App:** Validly licensed Microsoft Excel (Microsoft 365 Apps or Office 2019+)
- **Browser:** Microsoft Edge (pre-installed on Windows) or Google Chrome
- **Python:** Python 3.10 or newer

---

## Quick Start

### 1. Install Dependencies

```bash
pip install -r requirements.txt
```

*(Optional editable install for the `sheetdrill` CLI command:)*

```bash
pip install -e .
```

### 2. Launch SheetDrill

- **Windows 1-Click:** Double-click **`Launch_SheetDrill.bat`**
- **CLI:**

```bash
# If installed with pip install -e .
sheetdrill

# Or directly from source without installing
set PYTHONPATH=src
python -m sheetdrill
```

### Useful CLI Flags

```bash
python -m sheetdrill --help                # Show all CLI options
python -m sheetdrill --version             # Print version
python -m sheetdrill --generate-templates  # Rebuild starter .xlsx templates only
python -m sheetdrill --no-browser          # Run local API server without launching Edge/Chrome
python -m sheetdrill --port 8765 --debug   # Fixed port + verbose logs
```

---

## Keyboard Shortcuts (During Practice)

| Shortcut | Action |
| :--- | :--- |
| `Alt + Right` / `Alt + Left` | Next / Previous Task |
| `Alt + Down` / `Alt + Up` | Next / Previous Project |
| `Ctrl + Enter` | Toggle Mark Completed |
| `Ctrl + Shift + H` | Toggle Step-by-Step Help (Training Mode) |
| `Ctrl + Shift + C` | Check Active Task (Training Mode) |
| `Ctrl + Shift + F` | Focus Task Sheet in Excel (Training Mode) |
| `Ctrl + Shift + G` | Grade Active Project (Training Mode) |
| `Esc` | Close active modal |

---

## Architecture

```text
├── Launch_SheetDrill.bat        # One-click Windows launcher
├── pyproject.toml               # PEP 621 package metadata, ruff & pytest config
├── src/sheetdrill/
│   ├── __main__.py              # CLI entrypoint (`python -m sheetdrill`)
│   ├── server.py                # Loopback-only HTTP API server & app-mode launcher
│   ├── excel_controller.py      # Windows Excel COM automation & DPI-aware Win32 docking
│   ├── grader.py                # openpyxl + raw OpenXML auto-grader & HTML report builder
│   ├── catalog.py               # Clean-room MO-210 exams, tasks, hints & grading specs
│   ├── generator.py             # Deterministic starter .xlsx & .csv/.txt generator
│   └── web/index.html           # Offline single-file desktop UI
├── tests/                       # Automated unit & integration test suite
└── .github/workflows/ci.yml     # Cross-platform GitHub Actions CI
```

---

## Testing & Verification

```bash
python -m unittest discover -s tests -v
```

*(Optional on Windows with Microsoft Excel installed — solves and grades all 160 tasks through real Excel COM:)*

```powershell
$env:SHEETDRILL_LIVE_EXCEL="1"
$env:PYTHONPATH="src"
python -m unittest discover -s tests -p "test_live_excel_roundtrip.py" -v
```

---

## Local Cleanup

SheetDrill stores all generated templates, practice copies, logs, and reports inside its own folder (`assets/templates/`, `workspace/`, `reports/`, `logs/`) and makes **zero** system registry changes or background services. Once you finish studying, you can safely delete the folder to remove everything cleanly.

---

## License & Legal

- Source code and original exercises are licensed under the **MIT License** — see [LICENSE](LICENSE).
- Trademark disclaimers, non-affiliation notice, and third-party dependency licenses are documented in [LEGAL.md](LEGAL.md).
- Contribution rules (strictly no copyrighted exam dumps) are in [CONTRIBUTING.md](CONTRIBUTING.md).
