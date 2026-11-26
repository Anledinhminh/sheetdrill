# Contributing to SheetDrill

Thank you for considering a contribution to **SheetDrill**!

## Strict Content & IP Integrity Rules

Before submitting any pull request or issue, please ensure your contribution follows these non-negotiable legal rules:

1. **100% Original Content Only:** Every practice scenario, dataset, workbook, task prompt, and grading rubric must be your own original creation derived strictly from publicly published exam skill outlines.
2. **Zero Exam Dumps or Proprietary Materials:** Never submit questions, screenshots, `.xlsx` files, or text copied from actual Certiport certification exams, GMetrix practice tests, textbooks, or commercial training providers. Pull requests violating this policy will be rejected and removed immediately.
3. **No Third-Party Brand Assets:** Do not commit logos, badges, icons, or screenshots belonging to Microsoft, Certiport, or GMetrix.
4. **No Binary `.xlsx` Files in Git:** Starter workbooks are generated programmatically by `src/sheetdrill/generator.py`. Always update the Python generator rather than committing binary spreadsheets.

## Development Setup

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -e ".[dev]"
```

## Running Tests & Linting

```bash
# Run full unit & integration test suite
python -m unittest discover -s tests -v

# Or with pytest (if installed)
pytest -v

# Check formatting/lint (if ruff is installed)
ruff check src tests
```

## Adding a New Practice Project or Task

1. Define the project metadata, prompts, step-by-step hints, and check specs in `src/sheetdrill/catalog.py`.
2. Add the matching starter workbook builder in `src/sheetdrill/generator.py`.
3. If introducing a new grading check type, implement it in `src/sheetdrill/grader.py` and add both negative (unsolved baseline) and positive (solved) tests in `tests/test_grader.py`.
4. Verify that every pristine starter workbook scores `0%` before solving (no accidentally pre-satisfied tasks).
