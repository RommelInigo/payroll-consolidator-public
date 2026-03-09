# Agent Guide (Payroll Consolidator)

This repository is a small Python desktop app (PyQt6) that rebuilds a
`PAYROLL CONSOLIDATION` worksheet from employee worksheets in an Excel workbook.

Project map:
- `main.py`: PyQt6 GUI (drag/drop or browse a `.xlsx`, shows status/errors)
- `payroll_processor.py`: core consolidation logic (openpyxl)
- `tests/test_payroll_processor.py`: regression tests (`unittest.TestCase`)
- `payroll_consolidator.spec`: PyInstaller build recipe

Scope notes for agents:
- The `.xlsx` files in the repo root are not the codebase; treat as fixtures.
- Ignore `venv/`, `build/`, `dist/`, `.wine-pyinstaller/` unless packaging.


## Setup

- A checked-in `venv/` exists, but do not assume it is activated or correct.
- Prefer creating/using your own venv per session.

```bash
python -m venv .venv
source .venv/bin/activate  # Windows: .venv\Scripts\activate
python -m pip install -U pip

# Runtime deps (inferred from imports)
python -m pip install PyQt6 openpyxl

# Dev deps (optional)
python -m pip install pytest pyinstaller ruff mypy
```


## Run

GUI:

```bash
python main.py
```

Headless (example):

```bash
python -c "from payroll_processor import PayrollProcessor; print(PayrollProcessor().process('base.xlsx'))"
```


## Build (Optional)

```bash
pyinstaller payroll_consolidator.spec
```

Outputs typically land in `dist/` and `build/`.


## Test (Dual Runner)

Tests are authored using stdlib `unittest`, but can also be executed via `pytest`.

Unittest (canonical):

```bash
# all tests
python -m unittest discover -s tests -p "test_*.py"

# one test file
python -m unittest tests.test_payroll_processor

# one test class
python -m unittest tests.test_payroll_processor.PayrollProcessorEdgeCaseTests

# one test method
python -m unittest \
  tests.test_payroll_processor.PayrollProcessorEdgeCaseTests.test_raises_error_when_no_usable_employee_sheets
```

Pytest (convenience):

```bash
# all tests
pytest

# one test file
pytest tests/test_payroll_processor.py

# one test (node id)
pytest \
  tests/test_payroll_processor.py::PayrollProcessorEdgeCaseTests::test_raises_error_when_no_usable_employee_sheets

# substring match
pytest -k "period_carry_forward" tests/test_payroll_processor.py
```

Fixture note:
- Some tests reference workbook fixtures by filename (e.g., `base.xlsx`,
  `larger data.xlsx`). Keep fixture names stable or update tests.


## Lint / Format / Types (Optional)

No repo-level tool config was found (no `pyproject.toml`, `ruff.toml`, etc.).
If you introduce tooling, prefer central config in `pyproject.toml`.

```bash
ruff check .
ruff format .
mypy .
```


## Code Style

Imports:
- Order: stdlib, third-party, then local imports.
- Avoid wildcard imports; keep PyQt imports explicit.

Formatting:
- 4 spaces; prefer f-strings.
- For long calls/Qt widget setup, put one argument per line with trailing commas.
- Keep Qt stylesheets in triple-quoted strings and readable.

Types:
- Type public boundaries and error-prone functions.
- Prefer modern unions (`X | None`) (already used in `main.py`).
- Avoid over-annotating openpyxl cells when it harms readability.

Naming:
- Classes: `CamelCase`; functions/vars: `snake_case`; constants: `ALL_CAPS`.
- Reuse domain terms: `period`, `project`, `consolidation`.

Error handling:
- Library layer (`payroll_processor.py`): raise actionable exceptions (often
  `ValueError`) for invalid workbooks; keep helpers pure/deterministic.
- UI layer (`main.py`): catch exceptions around `PayrollProcessor.process()` and
  surface as status + `QMessageBox`; avoid stack traces by default.

Excel handling:
- Treat `.xlsx` as user data: validate required sheet(s)/headers.
- Prefer deterministic output (canonical period labels, stable column ordering).
- Write numeric totals as literals (tests assert totals are not formulas).

Tests:
- Keep tests deterministic and self-cleaning (`TemporaryDirectory`, `addCleanup`).
- Prefer minimal in-memory workbooks for edge cases over new large fixtures.


## Editor / Agent Rules

- Cursor rules: none found (`.cursor/rules/`, `.cursorrules`).
- Copilot instructions: none found (`.github/copilot-instructions.md`).
