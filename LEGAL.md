# Legal, Trademark, and Clean-Room Content Notice

## 1. Non-Affiliation & Trademark Disclaimer

**SheetDrill** is an independent, non-commercial, open-source educational practice tool.

- **SheetDrill is NOT affiliated with, authorized, sponsored, endorsed, or approved by Microsoft Corporation, Certiport (a Pearson VUE business), or GMetrix LLC.**
- *Microsoft®*, *Excel®*, *Microsoft 365®*, *Windows®*, *Microsoft Edge®*, and *Microsoft Office Specialist®* (*MOS®*) are registered trademarks or trademarks of Microsoft Corporation in the United States and/or other countries.
- *Certiport®* is a registered trademark of NCS Pearson, Inc.
- *GMetrix®* is a registered trademark of GMetrix LLC.
- All third-party product names, exam codes (such as *MO-210*), and certification names are referenced solely in plain text under **nominative fair use** to accurately describe the publicly available skills syllabus that these exercises help learners practice.
- This repository contains **zero** official logos, badges, icons, screenshots, binaries, or brand assets belonging to Microsoft, Certiport, or GMetrix.

## 2. Clean-Room Educational Content Policy

All practice scenarios, fictional business names, datasets, `.xlsx` workbooks, `.csv`/`.txt` source files, task instructions, hints, and automated grading rules in this repository are **100% original clean-room educational works** created solely from Microsoft's publicly published MO-210 skills outline.

- This repository does **not** contain real certification exam questions, leaked exam items ("braindumps"), proprietary test-bank files, or copyrighted material from any commercial test-prep provider.
- Contributors must never submit verbatim questions, workbooks, or proprietary assets copied from Certiport exams, GMetrix practice tests, textbooks, or paid training platforms (see [CONTRIBUTING.md](CONTRIBUTING.md)).

## 3. Scope of the MIT License

The MIT License in [LICENSE](LICENSE) applies strictly to the original source code, documentation, and clean-room exercises authored for **SheetDrill**. It does **not** grant any license or rights to any third-party trademarks or to Microsoft Excel itself (a validly licensed copy of Microsoft Excel on Windows is required to run live workbook practice).

## 4. Third-Party Dependency Licenses

SheetDrill relies on the following open-source libraries (installed separately by the user via `pip`):

| Dependency | License | Purpose |
| :--- | :--- | :--- |
| [openpyxl](https://openpyxl.readthedocs.io/) | MIT License | Reading and generating `.xlsx` workbooks |
| [pywin32](https://github.com/mhammond/pywin32) | Python Software Foundation License | Windows COM automation with local Microsoft Excel |
| Python Standard Library (`http.server`, `zipfile`, `xml.etree`, `ctypes`) | Python Software Foundation License | Local loopback server, OpenXML parsing, window layout |
