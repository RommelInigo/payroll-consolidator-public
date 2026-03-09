# Payroll Consolidator

A PyQt6 desktop application that rebuilds a `PAYROLL CONSOLIDATION` worksheet from employee worksheets in an Excel workbook.

## Requirements

- Python 3.10+

## Setup

1. Create and activate a virtual environment:

```bash
# Create virtual environment
python -m venv .venv

# Activate on Linux/macOS
source .venv/bin/activate

# Activate on Windows
.venv\Scripts\activate
```

2. Install dependencies:

```bash
pip install -r requirements.txt
```

## Running the Application

With the virtual environment activated:

```bash
python main.py
```

The GUI will open. You can:
- Drag and drop the `sample data here.xlsx` file onto the window
- Click "Browse" to select an Excel file

## Running Tests

```bash
# Using unittest
python -m unittest discover -s tests -p "test_*.py"

# Using pytest
pytest
```

## Building (Optional)

```bash
pyinstaller payroll_consolidator.spec
```
