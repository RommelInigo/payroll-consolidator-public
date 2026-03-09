import os
import re
from openpyxl import load_workbook
from openpyxl.styles import Font, Border, Side
from openpyxl.utils import get_column_letter


class PayrollProcessor:
    CONSOLIDATION_SHEET = "PAYROLL CONSOLIDATION"

    MONTH_MAP = {
        "JAN": 1,
        "FEB": 2,
        "MAR": 3,
        "APR": 4,
        "MAY": 5,
        "JUN": 6,
        "JUL": 7,
        "AUG": 8,
        "SEP": 9,
        "SEPT": 9,
        "OCT": 10,
        "NOV": 11,
        "DEC": 12,
    }

    # Anchor labels for template discovery
    ANCHOR_LABELS = [
        "Basic Pay",
        "TOTAL INCOME",
        "TOTAL DEDUCTION",
        "NET PAY",
        "Cash Advances:",
        "Date",
    ]

    # Legacy labels (used for backward compatibility with employee sheet detection)
    PAYROLL_ROW_LABELS = [
        "Basic Pay",
        "Allowances",
        "S.Holiday w/out work",
        "S.Holiday w/ work",
        "S.Holiday Overtime Pay",
        "S.Holiday night shift",
        "S. Holiday Night Differential OT",
        "Holiday with work",
        "Holiday w/out work",
        "Holiday Overtime Pay",
        "Holiday night Diff",
        "Holiday Night Differential OT",
        "Restday Pay",
        "Restday OT",
        "Rest day Night differential",
        "Rest day N.differential OT",
        "Rest day on Holiday",
        "Rest day on Holiday OT",
        "Rest day on Holiday N.Diff.",
        "Rest day on Holiday N.Diff. OT",
        "Rest day on special holiday",
        "Rest day on special holiday OT",
        "Rest day on S.holiday N.diff.",
        "Rest day on S.holiday N.diff. OT",
        "Overtime Pay",
        "Night Differential",
        "Night Differential overtime",
        "BONUS",
        "TOTAL INCOME",
        "Witholding Tax",
        "Pag-ibig",
        "SSS",
        "Philhealth",
        "Cash Advances:",
        "Date",
        "Cash Advance 1",
        "Cash Advance 2",
        "Cash Advance 3",
        "TOTAL DEDUCTION",
        "NET PAY",
    ]

    # Legacy static row map (fallback if template discovery fails)
    CONSOLIDATION_ROW_MAP = {
        "Basic Pay": 7,
        "Allowances": 8,
        "S.Holiday w/out work": 9,
        "S.Holiday w/ work": 10,
        "S.Holiday Overtime Pay": 11,
        "S.Holiday night shift": 12,
        "S. Holiday Night Differential OT": 13,
        "Holiday with work": 14,
        "Holiday w/out work": 15,
        "Holiday Overtime Pay": 16,
        "Holiday night Diff": 17,
        "Holiday Night Differential OT": 18,
        "Restday Pay": 19,
        "Restday OT": 20,
        "Rest day Night differential": 21,
        "Rest day N.differential OT": 22,
        "Rest day on Holiday": 23,
        "Rest day on Holiday OT": 24,
        "Rest day on Holiday N.Diff.": 25,
        "Rest day on Holiday N.Diff. OT": 26,
        "Rest day on special holiday": 27,
        "Rest day on special holiday OT": 28,
        "Rest day on S.holiday N.diff.": 29,
        "Rest day on S.holiday N.diff. OT": 30,
        "Overtime Pay": 31,
        "Night Differential": 32,
        "Night Differential overtime": 33,
        "BONUS": 34,
        "TOTAL INCOME": 35,
        "Witholding Tax": 36,
        "Pag-ibig": 37,
        "SSS": 38,
        "Philhealth": 39,
        "Cash Advances:": 40,
        "Date": 41,
        "Cash Advance 1": 42,
        "Cash Advance 2": 43,
        "Cash Advance 3": 44,
        "TOTAL DEDUCTION": 51,
        "NET PAY": 53,
    }

    # Legacy label lists (fallback)
    INCOME_LABELS = [
        "Basic Pay",
        "Allowances",
        "S.Holiday w/out work",
        "S.Holiday w/ work",
        "S.Holiday Overtime Pay",
        "S.Holiday night shift",
        "S. Holiday Night Differential OT",
        "Holiday with work",
        "Holiday w/out work",
        "Holiday Overtime Pay",
        "Holiday night Diff",
        "Holiday Night Differential OT",
        "Restday Pay",
        "Restday OT",
        "Rest day Night differential",
        "Rest day N.differential OT",
        "Rest day on Holiday",
        "Rest day on Holiday OT",
        "Rest day on Holiday N.Diff.",
        "Rest day on Holiday N.Diff. OT",
        "Rest day on special holiday",
        "Rest day on special holiday OT",
        "Rest day on S.holiday N.diff.",
        "Rest day on S.holiday N.diff. OT",
        "Overtime Pay",
        "Night Differential",
        "Night Differential overtime",
        "BONUS",
    ]

    DEDUCTION_LABELS = [
        "Witholding Tax",
        "Pag-ibig",
        "SSS",
        "Philhealth",
    ]

    CASH_ADVANCE_LABELS = ["Cash Advance 1", "Cash Advance 2", "Cash Advance 3"]

    def __init__(self):
        self.thin_border = Border(left=Side(style="thin"), top=Side(style="thin"))
        self._consolidation_title = None
        # Dynamic layout discovered from template
        self._template_anchors = {}  # {label: row_number}
        self._template_labels = []  # List of (row, label) in order
        self._cash_advance_count = 3  # Default, derived from template
        self._dynamic_row_layout = []  # List of {label, row, section}
        self._extra_labels = {}  # {label: {section, first_row}}
        # Dual workbook views for formula handling
        self._source_wb = None  # Formula-mode workbook (for structure/labels)
        self._data_wb = None  # Data-only workbook (for cached formula values)

    def _get_effective_numeric_value(self, source_sheet, data_sheet, row, col):
        """Resolve effective numeric value from a cell.

        Resolution order:
        1. Numeric literal from source cell
        2. Cached numeric value from data-only cell when source cell is a formula
        3. Simple formula evaluation for numeric literals (e.g., =1000)
        4. Fallback 0.0 when value is missing, blank, non-numeric, or formula has no cached result

        Args:
            source_sheet: Source workbook sheet (formula mode)
            data_sheet: Data-only workbook sheet (for cached formula results)
            row: Row index (1-based)
            col: Column index (1-based)

        Returns:
            Numeric value (int/float) or 0.0 fallback
        """
        source_value = source_sheet.cell(row, col).value

        # Case 1: Already a numeric literal
        if isinstance(source_value, (int, float)):
            return source_value

        # Case 2: Check if it's a formula (string starting with =)
        if isinstance(source_value, str) and source_value.startswith("="):
            # Get cached value from data-only sheet
            data_value = data_sheet.cell(row, col).value
            if data_value is not None and isinstance(data_value, (int, float)):
                return data_value

            # Try to evaluate simple formula (e.g., =1000, =B6+100)
            evaluated = self._evaluate_simple_formula(
                source_sheet, data_sheet, source_value, row, col
            )
            if evaluated is not None:
                return evaluated

            # Formula with no cached numeric result - fall through to default

        # Case 3: Missing, blank, or non-numeric - default to 0.0
        return 0.0

    def _evaluate_simple_formula(self, source_sheet, data_sheet, formula, row, col):
        """Attempt to evaluate a simple Excel formula.

        Supports:
        - Numeric literals: =1000, =123.45
        - Simple arithmetic with literals: =1000+200, =500-100
        - Simple cell references: =B6 (resolved from data_only sheet if available)

        Args:
            source_sheet: Source workbook sheet
            data_sheet: Data-only workbook sheet
            formula: Formula string (e.g., "=1000", "=B6+100")
            row: Current row (1-based)
            col: Current column (1-based)

        Returns:
            Numeric value if evaluation successful, None otherwise
        """
        import re

        # Remove leading =
        expr = formula[1:].strip()
        if not expr:
            return None

        # Try to evaluate as a simple numeric literal first
        try:
            # Handle negative numbers
            if expr.startswith("-"):
                # Try parsing as negative number
                return float(expr)
            return float(expr)
        except ValueError:
            pass

        # Try to evaluate simple arithmetic expressions with literals
        # Pattern: number op number (e.g., 1000+200, 500-100, 10*5, 100/2)
        arith_pattern = r"^(-?\d+\.?\d*)\s*([+\-*/])\s*(-?\d+\.?\d*)$"
        match = re.match(arith_pattern, expr)
        if match:
            left = float(match.group(1))
            op = match.group(2)
            right = float(match.group(3))
            if op == "+":
                return left + right
            elif op == "-":
                return left - right
            elif op == "*":
                return left * right
            elif op == "/":
                if right != 0:
                    return left / right

        # Try to evaluate cell reference (e.g., =B6)
        cell_ref_pattern = r"^([A-Z]+)(\d+)$"
        match = re.match(cell_ref_pattern, expr.upper())
        if match:
            from openpyxl.utils import column_index_from_string

            try:
                ref_col = column_index_from_string(match.group(1))
                ref_row = int(match.group(2))
                # Recursively get value from the referenced cell
                return self._get_effective_numeric_value(
                    source_sheet, data_sheet, ref_row, ref_col
                )
            except Exception:
                pass

        # Try to evaluate simple cell reference with arithmetic (e.g., =B6+100)
        cell_arith_pattern = r"^([A-Z]+)(\d+)\s*([+\-*/])\s*(-?\d+\.?\d*)$"
        match = re.match(cell_arith_pattern, expr.upper())
        if match:
            from openpyxl.utils import column_index_from_string

            try:
                ref_col = column_index_from_string(match.group(1))
                ref_row = int(match.group(2))
                op = match.group(3)
                right = float(match.group(4))

                # Get the cell value
                cell_value = self._get_effective_numeric_value(
                    source_sheet, data_sheet, ref_row, ref_col
                )

                if op == "+":
                    return cell_value + right
                elif op == "-":
                    return cell_value - right
                elif op == "*":
                    return cell_value * right
                elif op == "/" and right != 0:
                    return cell_value / right
            except Exception:
                pass

        return None

    def _parse_period(self, period_label):
        """Parse a period label into month, start_day, end_day components.

        Args:
            period_label: A string like 'JUN16-25', 'JUN 6-15', 'APR 26-30', etc.

        Returns:
            A dict with 'month_num', 'start_day', 'end_day', or None if unparseable.
        """
        if not period_label:
            return None

        period_label = str(period_label).strip().upper()

        # Match patterns like: JUN16-25, JUN 6-15, APR 26-30, JAN1-15
        # Supports optional space between month and first day
        pattern = r"^([A-Z]{3,4})\s*(\d{1,2})\s*-\s*(\d{1,2})$"
        match = re.match(pattern, period_label)

        if not match:
            return None

        month_str = match.group(1)
        start_day = int(match.group(2))
        end_day = int(match.group(3))

        # Handle month aliases
        month_num = self.MONTH_MAP.get(month_str)
        if month_num is None:
            return None

        return {
            "month_num": month_num,
            "start_day": start_day,
            "end_day": end_day,
        }

    def _format_period_canonical(self, period_label):
        """Format a period label to canonical form: MON D1-D2 (e.g., 'JUN 16-25').

        Args:
            period_label: A string like 'JUN16-25', 'JUN 6-15', etc.

        Returns:
            The canonical formatted string, or the original if unparseable.
        """
        parsed = self._parse_period(period_label)
        if parsed is None:
            return period_label

        month_name = [k for k, v in self.MONTH_MAP.items() if v == parsed["month_num"]][
            0
        ]
        return f"{month_name} {parsed['start_day']}-{parsed['end_day']}"

    def _get_period_sort_key(self, period_label):
        """Get a deterministic sort key for a period label.

        Returns:
            A tuple (month_num, start_day, end_day) for sortable periods,
            or a tuple (999, 0, 0) for unparseable periods (placed at end).
        """
        parsed = self._parse_period(period_label)
        if parsed is None:
            return (999, 0, 0)  # Unparseable periods go at the end

        return (parsed["month_num"], parsed["start_day"], parsed["end_day"])

    # ==================== Template Discovery Methods ====================

    def _discover_template_layout(self, template_sheet):
        """Discover the payroll block layout from the template sheet.

        Identifies anchor positions: Basic Pay, TOTAL INCOME, TOTAL DEDUCTION,
        NET PAY, Cash Advances:, Date.

        Returns:
            Dict with anchors, labels list, and cash advance count.
        """
        self._template_anchors = {}
        self._template_labels = []

        # Scan column A for anchor labels and all payroll labels
        for row in range(1, template_sheet.max_row + 1):
            label = template_sheet.cell(row, 1).value
            if label:
                label_str = str(label).strip()
                # Skip formula references (like ='Sheet'!A1)
                if label_str.startswith("="):
                    continue
                # Store anchor positions
                if label_str in self.ANCHOR_LABELS:
                    self._template_anchors[label_str] = row
                # Store all labels with their rows
                if label_str:  # Include all non-empty labels
                    self._template_labels.append((row, label_str))

        # Check if we found essential anchors - if not, use legacy static mapping
        if "Basic Pay" not in self._template_anchors:
            # Fall back to legacy - clear dynamic data
            self._template_anchors = {}
            self._template_labels = []

        # Discover cash advance count from template (only if we have anchors)
        if self._template_anchors:
            self._cash_advance_count = self._discover_cash_advance_count(template_sheet)
        else:
            self._cash_advance_count = 3  # Default

        return {
            "anchors": self._template_anchors,
            "labels": self._template_labels,
            "cash_advance_count": self._cash_advance_count,
        }

    def _discover_cash_advance_count(self, template_sheet):
        """Count cash advance placeholder rows from template.

        Counts consecutive unlabeled rows after 'Date' that have numeric/formula
        placeholders in the early columns (starting at column B).

        Returns:
            Number of cash advance rows (default 3).
        """
        date_row = self._template_anchors.get("Date")
        if not date_row:
            return 3  # Default

        # Count consecutive rows after Date with placeholders
        ca_count = 0
        for row in range(date_row + 1, template_sheet.max_row + 1):
            # Check if column A is blank
            label = template_sheet.cell(row, 1).value
            if label is not None and str(label).strip():
                # Found a labeled row, stop counting
                break

            # Check if there's a numeric placeholder in early columns
            has_placeholder = False
            for col in range(2, min(10, template_sheet.max_column + 1)):
                cell_value = template_sheet.cell(row, col).value
                if cell_value is not None:
                    if isinstance(cell_value, (int, float)):
                        has_placeholder = True
                        break
                    # Check for formula (starts with =)
                    if isinstance(cell_value, str) and cell_value.startswith("="):
                        has_placeholder = True
                        break

            if has_placeholder:
                ca_count += 1
            else:
                # No placeholder found, but if we haven't started counting yet,
                # continue to allow for blank spacing
                if ca_count == 0:
                    continue
                else:
                    # Stop on first blank row after having counted some
                    break

        return ca_count if ca_count > 0 else 3

    def _scan_employee_labels(self, sheet):
        """Scan employee sheet for payroll labels within the payroll block.

        Identifies labels between Basic Pay and NET PAY anchors.

        Returns:
            Dict {label: row_number} for all labels found.
        """
        label_map = {}

        # Find payroll block boundaries
        basic_pay_row = None
        net_pay_row = None

        for row in range(1, min(sheet.max_row + 1, 100)):
            label = sheet.cell(row, 1).value
            if label:
                label_str = str(label).strip()
                if label_str == "Basic Pay" and basic_pay_row is None:
                    basic_pay_row = row
                if label_str == "NET PAY":
                    net_pay_row = row
                    break

        # If no Basic Pay found, scan all rows for payroll labels
        if basic_pay_row is None:
            start_row = 1
        else:
            start_row = basic_pay_row

        if net_pay_row is None:
            end_row = sheet.max_row + 1
        else:
            end_row = net_pay_row + 1

        for row in range(start_row, end_row):
            label = sheet.cell(row, 1).value
            if label:
                label_str = str(label).strip()
                if label_str:
                    label_map[label_str] = row

        # Add cash advance placeholder rows if Date exists
        date_row = label_map.get("Date")
        if date_row:
            for i in range(self._cash_advance_count):
                cash_label = f"__cash_advance_{i}__"
                if cash_label not in label_map:
                    label_map[cash_label] = date_row + 1 + i

        return label_map

    def _discover_extra_labels(self, employee_sheets):
        """Discover labels present in employee sheets but not in template.

        Categorizes extra labels by section (income vs deduction) based on
        their position relative to anchors in employee sheets.

        Returns:
            Dict {label: {section, first_row}} for extra labels.
        """
        extra_labels = {}

        # Get template label set
        template_label_set = set(label for _, label in self._template_labels)

        # Also include anchor labels that might be dynamically discovered
        for anchor in self.ANCHOR_LABELS:
            if anchor in self._template_anchors:
                template_label_set.add(anchor)

        for sheet in employee_sheets:
            label_map = self._scan_employee_labels(sheet)

            for label, row in label_map.items():
                if label in template_label_set:
                    continue
                if label.startswith("__cash_advance_"):
                    continue

                # Determine section based on position relative to anchors
                section = self._categorize_label_section(label, row, label_map)

                if label not in extra_labels:
                    extra_labels[label] = {
                        "section": section,
                        "first_row": row,
                    }
                else:
                    # Keep the earliest row for ordering
                    if row < extra_labels[label]["first_row"]:
                        extra_labels[label]["first_row"] = row

        return extra_labels

    def _categorize_label_section(self, label, row, label_map):
        """Categorize a label as income or deduction based on position.

        Uses TOTAL INCOME and TOTAL DEDUCTION anchors to determine section.
        """
        total_income_row = label_map.get("TOTAL INCOME", float("inf"))
        total_deduction_row = label_map.get("TOTAL DEDUCTION", float("inf"))

        # If label appears before TOTAL INCOME, it's income
        if row < total_income_row:
            return "income"
        # If label appears between TOTAL INCOME and TOTAL DEDUCTION, it's deduction
        elif row < total_deduction_row:
            return "deduction"
        # Default to income if can't determine
        else:
            return "income"

    def _build_dynamic_row_layout(self):
        """Build the dynamic row layout combining template + extra labels.

        Creates an ordered list of labels with their row positions and sections.

        Returns:
            List of {label, row_offset, section} in display order.
        """
        # If no template anchors found, return empty layout to use legacy static mapping
        if not self._template_anchors:
            self._dynamic_row_layout = []
            return []

        layout = []

        # Get anchor rows from template
        basic_pay_row = self._template_anchors.get("Basic Pay", 7)
        total_income_row = self._template_anchors.get("TOTAL INCOME", 35)
        total_deduction_row = self._template_anchors.get("TOTAL DEDUCTION", 51)
        net_pay_row = self._template_anchors.get("NET PAY", 53)
        cash_advances_row = self._template_anchors.get("Cash Advances:", 40)
        date_row = self._template_anchors.get("Date", 41)

        # Build layout in sections
        current_row = basic_pay_row

        # Process income section (Basic Pay to TOTAL INCOME)
        income_labels = []
        deduction_labels = []

        # Get template labels in order
        for row, label in self._template_labels:
            if label == "TOTAL INCOME":
                continue
            if label == "TOTAL DEDUCTION":
                continue
            if label == "NET PAY":
                continue
            if label == "Cash Advances:":
                continue
            if label == "Date":
                continue

            # Determine section based on anchor positions
            if row < total_income_row:
                income_labels.append((row, label))
            elif row < total_deduction_row:
                deduction_labels.append((row, label))

        # Add extra income labels (sorted by first_row)
        extra_income = [
            (info["first_row"], label)
            for label, info in self._extra_labels.items()
            if info["section"] == "income"
        ]
        extra_income.sort(key=lambda x: (x[0], x[1]))

        # Merge template and extra income labels
        all_income = income_labels + extra_income
        all_income.sort(key=lambda x: x[0])

        for _, label in all_income:
            layout.append(
                {
                    "label": label,
                    "row_offset": current_row,
                    "section": "income",
                }
            )
            current_row += 1

        # Add TOTAL INCOME
        layout.append(
            {
                "label": "TOTAL INCOME",
                "row_offset": current_row,
                "section": "income",
            }
        )
        current_row += 1

        # Process deduction section (TOTAL INCOME to TOTAL DEDUCTION, excluding cash advances)
        deduction_template = [
            (row, label)
            for row, label in self._template_labels
            if total_income_row < row < total_deduction_row
            and label != "Cash Advances:"
            and label != "Date"
        ]

        # Add extra deduction labels
        extra_deduction = [
            (info["first_row"], label)
            for label, info in self._extra_labels.items()
            if info["section"] == "deduction"
        ]
        extra_deduction.sort(key=lambda x: (x[0], x[1]))

        all_deduction = deduction_template + extra_deduction
        all_deduction.sort(key=lambda x: x[0])

        for _, label in all_deduction:
            layout.append(
                {
                    "label": label,
                    "row_offset": current_row,
                    "section": "deduction",
                }
            )
            current_row += 1

        # Add Cash Advances: header if exists in template
        if "Cash Advances:" in self._template_anchors:
            layout.append(
                {
                    "label": "Cash Advances:",
                    "row_offset": current_row,
                    "section": "deduction",
                }
            )
            current_row += 1

        # Add Date row
        layout.append(
            {
                "label": "Date",
                "row_offset": current_row,
                "section": "deduction",
            }
        )
        date_row_offset = current_row
        current_row += 1

        # Add cash advance rows
        for i in range(self._cash_advance_count):
            layout.append(
                {
                    "label": f"Cash Advance {i + 1}",
                    "row_offset": current_row,
                    "section": "deduction",
                    "is_cash_advance": True,
                    "cash_advance_index": i,
                }
            )
            current_row += 1

        # Add TOTAL DEDUCTION
        layout.append(
            {
                "label": "TOTAL DEDUCTION",
                "row_offset": current_row,
                "section": "deduction",
            }
        )
        current_row += 1

        # Add NET PAY
        layout.append(
            {
                "label": "NET PAY",
                "row_offset": current_row,
                "section": "net",
            }
        )

        self._dynamic_row_layout = layout
        return layout

    def process(self, input_path: str) -> str:
        # Load workbook in two views:
        # - source view (formula mode) for labels, structure, and formula detection
        # - data-only view for cached formula results
        self._source_wb = load_workbook(input_path)
        self._data_wb = load_workbook(input_path, data_only=True)

        if self.CONSOLIDATION_SHEET not in self._source_wb.sheetnames:
            raise ValueError(
                f"Sheet '{self.CONSOLIDATION_SHEET}' not found in workbook"
            )

        template_sheet = self._source_wb[self.CONSOLIDATION_SHEET]

        employee_sheets = self._extract_employee_sheets(self._source_wb)
        if not employee_sheets:
            raise ValueError(
                "No employee sheets found. Ensure worksheets include period headers on row 4 and project names on row 5."
            )

        # Step 1: Discover template layout
        self._discover_template_layout(template_sheet)

        # Step 2: Discover extra labels from employee sheets
        self._extra_labels = self._discover_extra_labels(employee_sheets)

        # Step 3: Build dynamic row layout
        self._build_dynamic_row_layout()

        segments = self._extract_segments(employee_sheets)
        if not segments:
            raise ValueError(
                "No employee payroll segments found. Ensure employee sheets contain period and project data."
            )

        output_path = self._get_output_path(input_path)

        from openpyxl import Workbook

        output_wb = Workbook()
        default_sheet = output_wb.active
        if default_sheet is not None:
            output_wb.remove(default_sheet)

        cons_sheet = output_wb.create_sheet(title=self.CONSOLIDATION_SHEET)

        self._copy_template_structure(template_sheet, cons_sheet)

        self._build_consolidation(cons_sheet, segments)

        output_wb.save(output_path)

        return output_path

    def _get_used_header_region(self, sheet, max_scan=200):
        """Scan rows 4 and 5 to find the last column with header content."""
        last_col = 0
        for col in range(1, min(max_scan + 1, sheet.max_column + 1)):
            row4_val = sheet.cell(4, col).value
            row5_val = sheet.cell(5, col).value
            if (row4_val and str(row4_val).strip()) or (
                row5_val and str(row5_val).strip()
            ):
                last_col = col
        return last_col

    def _extract_employee_sheets(self, wb):
        employee_sheets = []
        self._consolidation_title = None
        for sheet_name in wb.sheetnames:
            if sheet_name == self.CONSOLIDATION_SHEET:
                continue
            sheet = wb[sheet_name]
            if self._is_employee_sheet(sheet):
                employee_sheets.append(sheet)
                if self._consolidation_title is None:
                    a1_value = sheet.cell(1, 1).value
                    if a1_value and isinstance(a1_value, str) and a1_value.strip():
                        self._consolidation_title = a1_value.strip()
        return employee_sheets

    def _is_employee_sheet(self, sheet):
        if sheet.max_row < 5:
            return False
        used_region = self._get_used_header_region(sheet)
        if used_region < 2:
            return False
        has_period = False
        for col in range(2, used_region + 1):
            period_val = sheet.cell(4, col).value
            if period_val and str(period_val).strip():
                has_period = True
                break
        if not has_period:
            return False
        has_project = False
        for col in range(2, used_region + 1):
            project_val = sheet.cell(5, col).value
            if project_val and str(project_val).strip():
                has_project = True
                break
        if has_project:
            return True
        return self._has_payroll_anchor(sheet)

    def _has_payroll_anchor(self, sheet, max_scan=20):
        """Check if column A contains recognizable payroll line labels."""
        for row in range(6, min(max_scan + 6, sheet.max_row + 1)):
            label = sheet.cell(row, 1).value
            if label and str(label).strip() in self.PAYROLL_ROW_LABELS:
                return True
        return False

    def _extract_segments(self, employee_sheets):
        segments = []
        for sheet in employee_sheets:
            employee_name = sheet.title
            label_map = self._build_label_map(sheet)
            used_region = self._get_used_header_region(sheet)
            has_project = False
            for col in range(2, used_region + 1):
                project_val = sheet.cell(5, col).value
                if project_val and str(project_val).strip():
                    has_project = True
                    break
            period = None
            for col in range(2, used_region + 1):
                curr_period = sheet.cell(4, col).value
                if curr_period and str(curr_period).strip():
                    period = str(curr_period).strip()
                if not period:
                    continue
                if has_project:
                    project = sheet.cell(5, col).value
                    if not project:
                        continue
                    project = str(project).strip()
                else:
                    project = ""
                segment = {
                    "employee": employee_name,
                    "period": period,
                    "project": project,
                    "col": col,
                    "label_map": label_map,
                    "sheet": sheet,
                }
                segments.append(segment)
        return segments

    def _build_label_map(self, sheet):
        label_map = {}
        for row in range(6, sheet.max_row + 1):
            label = sheet.cell(row, 1).value
            if label:
                label_map[str(label).strip()] = row

        date_row = label_map.get("Date")
        if date_row:
            for i in range(self._cash_advance_count):
                cash_label = f"__cash_advance_{i}__"
                if cash_label not in label_map:
                    label_map[cash_label] = date_row + 1 + i

        return label_map

    def _get_output_path(self, input_path):
        directory = os.path.dirname(input_path)
        filename = os.path.basename(input_path)
        name, ext = os.path.splitext(filename)
        return os.path.join(directory, f"{name}_consolidated{ext}")

    def _copy_template_structure(self, template_sheet, cons_sheet):
        if self._consolidation_title:
            cons_sheet["A1"] = self._consolidation_title
        else:
            cons_sheet["A1"] = "PAYROLL CONSOLIDATION"
        cons_sheet["A1"].font = Font(size=12, bold=True)

        cons_sheet["A3"] = "EMPLOYEE NAME"
        cons_sheet["A3"].font = Font(size=11)

        cons_sheet["A4"] = "EMPLOYEE TIN"
        cons_sheet["A4"].font = Font(size=11)

        # Use dynamic row layout if available, otherwise fall back to static
        if self._dynamic_row_layout:
            for item in self._dynamic_row_layout:
                label = item["label"]
                row = item["row_offset"]
                cons_sheet.cell(row, 1, label)
                label_cell = cons_sheet.cell(row, 1)
                label_cell.font = Font(size=11)
                label_cell.border = self.thin_border
        else:
            # Fallback to static mapping
            for label in self.PAYROLL_ROW_LABELS:
                row = self.CONSOLIDATION_ROW_MAP.get(label)
                if row:
                    cons_sheet.cell(row, 1, label)
                    label_cell = cons_sheet.cell(row, 1)
                    label_cell.font = Font(size=11)
                    label_cell.border = self.thin_border

    def _build_consolidation(self, cons_sheet, segments):
        if not segments:
            return

        period_groups = self._group_by_period(segments)

        col = 2
        for pg in period_groups:
            first_col_in_group = col
            # Use the canonical period name from the group (task 3.3)
            canonical_period = pg["name"]
            for seg in pg["segments"]:
                period = canonical_period  # Use canonical form for output
                employee = seg["employee"]
                project = seg["project"]
                source_sheet = seg["sheet"]
                # Get the corresponding data-only sheet for formula value resolution
                data_sheet = self._data_wb[employee] if self._data_wb else source_sheet
                seg_col = seg["col"]
                label_map = seg["label_map"]

                if col == first_col_in_group:
                    cons_sheet.cell(4, col, canonical_period)
                    cons_sheet.cell(4, col).font = Font(size=11)

                cons_sheet.cell(5, col, employee)
                cons_sheet.cell(5, col).font = Font(size=11)

                cons_sheet.cell(6, col, project)
                cons_sheet.cell(6, col).font = Font(size=11)

                # Use dynamic row layout if available
                if self._dynamic_row_layout:
                    for item in self._dynamic_row_layout:
                        label = item["label"]
                        row = item["row_offset"]

                        # Get value for this label using effective numeric resolution
                        value = self._get_value_dynamic_with_formula(
                            source_sheet, data_sheet, label_map, seg_col, label, item
                        )

                        # Default to 0.0 if value is missing or blank
                        if value is None or (
                            isinstance(value, str) and not value.strip()
                        ):
                            value = 0.0

                        cons_sheet.cell(row, col, value)
                        cell = cons_sheet.cell(row, col)
                        cell.font = Font(size=11)
                        if label not in ("Cash Advances:", "Date"):
                            cell.number_format = "#,##0.00"

                    # Calculate totals using dynamic layout
                    total_income = self._calculate_total_income_dynamic(
                        source_sheet, data_sheet, label_map, seg_col
                    )
                    total_deduction = self._calculate_total_deduction_dynamic(
                        source_sheet, data_sheet, label_map, seg_col
                    )
                    net_pay = total_income - total_deduction

                    # Find the row positions for totals
                    income_row = None
                    deduction_row = None
                    net_pay_row = None
                    for item in self._dynamic_row_layout:
                        if item["label"] == "TOTAL INCOME":
                            income_row = item["row_offset"]
                        elif item["label"] == "TOTAL DEDUCTION":
                            deduction_row = item["row_offset"]
                        elif item["label"] == "NET PAY":
                            net_pay_row = item["row_offset"]

                    if income_row:
                        cons_sheet.cell(income_row, col, total_income)
                        cons_sheet.cell(income_row, col).font = Font(size=11)
                        cons_sheet.cell(income_row, col).number_format = "#,##0.00"

                    if deduction_row:
                        cons_sheet.cell(deduction_row, col, total_deduction)
                        cons_sheet.cell(deduction_row, col).font = Font(size=11)
                        cons_sheet.cell(deduction_row, col).number_format = "#,##0.00"

                    if net_pay_row:
                        cons_sheet.cell(net_pay_row, col, net_pay)
                        cons_sheet.cell(net_pay_row, col).font = Font(size=11)
                        cons_sheet.cell(net_pay_row, col).number_format = "#,##0.00"
                else:
                    # Fallback to static mapping
                    for label, row in self.CONSOLIDATION_ROW_MAP.items():
                        value = self._get_value_for_label_with_formula(
                            source_sheet, data_sheet, label_map, seg_col, label
                        )
                        if value is None or (
                            isinstance(value, str) and not value.strip()
                        ):
                            value = 0.0
                        if value is not None:
                            cons_sheet.cell(row, col, value)
                        cell = cons_sheet.cell(row, col)
                        cell.font = Font(size=11)
                        if label not in ("Cash Advances:", "Date"):
                            cell.number_format = "#,##0.00"

                    total_income = self._calculate_total_income(
                        source_sheet, data_sheet, label_map, seg_col
                    )
                    total_deduction = self._calculate_total_deduction(
                        source_sheet, data_sheet, label_map, seg_col
                    )
                    net_pay = total_income - total_deduction

                    income_row = self.CONSOLIDATION_ROW_MAP["TOTAL INCOME"]
                    deduction_row = self.CONSOLIDATION_ROW_MAP["TOTAL DEDUCTION"]
                    net_pay_row = self.CONSOLIDATION_ROW_MAP["NET PAY"]

                    cons_sheet.cell(income_row, col, total_income)
                    cons_sheet.cell(income_row, col).font = Font(size=11)
                    cons_sheet.cell(income_row, col).number_format = "#,##0.00"

                    cons_sheet.cell(deduction_row, col, total_deduction)
                    cons_sheet.cell(deduction_row, col).font = Font(size=11)
                    cons_sheet.cell(deduction_row, col).number_format = "#,##0.00"

                    cons_sheet.cell(net_pay_row, col, net_pay)
                    cons_sheet.cell(net_pay_row, col).font = Font(size=11)
                    cons_sheet.cell(net_pay_row, col).number_format = "#,##0.00"

                col += 1

    def _group_by_period(self, segments):
        """Group segments by period, normalizing labels and sorting chronologically."""
        period_map = {}
        for seg in segments:
            original_period = seg.get("period") or "Unknown"
            # Normalize period label before grouping (task 3.1)
            canonical_period = self._format_period_canonical(original_period)
            if canonical_period not in period_map:
                period_map[canonical_period] = []
            period_map[canonical_period].append(seg)

        # Convert to list and sort chronologically (task 3.2)
        period_groups = [{"name": k, "segments": v} for k, v in period_map.items()]
        period_groups.sort(key=lambda pg: self._get_period_sort_key(pg["name"]))

        return period_groups

    def _get_value_for_label(self, sheet, label_map, col, label):
        row = label_map.get(label)
        if row is None and label in self.CASH_ADVANCE_LABELS:
            date_row = label_map.get("Date")
            if date_row:
                row = date_row + self.CASH_ADVANCE_LABELS.index(label) + 1
        if row is None:
            return None
        return sheet.cell(row, col).value

    def _calculate_total_income(self, source_sheet, data_sheet, label_map, col):
        """Calculate TOTAL INCOME with formula-aware resolution.

        Sums all effective numeric values in the income section.
        """
        total = 0.0
        for label in self.INCOME_LABELS:
            row = label_map.get(label)
            if row is not None:
                value = self._get_effective_numeric_value(
                    source_sheet, data_sheet, row, col
                )
                total += value
        return total

    def _calculate_total_deduction(self, source_sheet, data_sheet, label_map, col):
        """Calculate TOTAL DEDUCTION with formula-aware resolution.

        Sums all effective numeric values in the deduction section including cash advances.
        """
        total = 0.0
        for label in self.DEDUCTION_LABELS:
            row = label_map.get(label)
            if row is not None:
                value = self._get_effective_numeric_value(
                    source_sheet, data_sheet, row, col
                )
                total += value

        date_row = label_map.get("Date")
        for i, cash_label in enumerate(self.CASH_ADVANCE_LABELS):
            row = label_map.get(cash_label)
            if row is None and date_row:
                row = date_row + 1 + i
            if row is None:
                continue
            value = self._get_effective_numeric_value(
                source_sheet, data_sheet, row, col
            )
            total += value

        return total

    # ==================== Formula-Aware Value Resolution ====================

    def _get_value_for_label_with_formula(
        self, source_sheet, data_sheet, label_map, col, label
    ):
        """Get value for a label with formula-aware resolution.

        Uses effective numeric value resolution for formula-backed cells.
        """
        row = label_map.get(label)
        if row is None and label in self.CASH_ADVANCE_LABELS:
            date_row = label_map.get("Date")
            if date_row:
                row = date_row + self.CASH_ADVANCE_LABELS.index(label) + 1
        if row is None:
            return None
        return self._get_effective_numeric_value(source_sheet, data_sheet, row, col)

    def _get_value_dynamic_with_formula(
        self, source_sheet, data_sheet, label_map, col, label, layout_item
    ):
        """Get value for a label using dynamic layout with formula-aware resolution.

        Args:
            source_sheet: Source workbook sheet (formula mode)
            data_sheet: Data-only workbook sheet (for cached formula results)
            label_map: Label to row mapping from employee
            col: Column index for the period
            label: Label to look up
            layout_item: The dynamic layout item

        Returns:
            Numeric value or None if not found
        """
        # Handle cash advance specially
        if layout_item.get("is_cash_advance"):
            cash_index = layout_item.get("cash_advance_index", 0)
            # Try the cash advance placeholder key first
            cash_key = f"__cash_advance_{cash_index}__"
            row = label_map.get(cash_key)
            if row is None:
                # Fall back to looking for "Cash Advance N" label
                row = label_map.get(f"Cash Advance {cash_index + 1}")
            if row is None:
                # Fall back to relative position from Date
                date_row = label_map.get("Date")
                if date_row:
                    row = date_row + 1 + cash_index
            if row is None:
                return None
            return self._get_effective_numeric_value(source_sheet, data_sheet, row, col)

        # Regular label lookup
        row = label_map.get(label)
        if row is None:
            return None
        return self._get_effective_numeric_value(source_sheet, data_sheet, row, col)

    # ==================== Dynamic Layout Methods ====================

    def _get_value_dynamic(self, sheet, label_map, col, label, layout_item):
        """Get value for a label using dynamic layout.

        Args:
            sheet: Employee sheet
            label_map: Label to row mapping from employee
            col: Column index for the period
            label: Label to look up
            layout_item: The dynamic layout item

        Returns:
            Cell value or None if not found
        """
        # Handle cash advance specially
        if layout_item.get("is_cash_advance"):
            cash_index = layout_item.get("cash_advance_index", 0)
            # Try the cash advance placeholder key first
            cash_key = f"__cash_advance_{cash_index}__"
            row = label_map.get(cash_key)
            if row is None:
                # Fall back to looking for "Cash Advance N" label
                row = label_map.get(f"Cash Advance {cash_index + 1}")
            if row is None:
                # Fall back to relative position from Date
                date_row = label_map.get("Date")
                if date_row:
                    row = date_row + 1 + cash_index
            if row is None:
                return None
            return sheet.cell(row, col).value

        # Regular label lookup
        row = label_map.get(label)
        if row is None:
            return None
        return sheet.cell(row, col).value

    def _calculate_total_income_dynamic(self, source_sheet, data_sheet, label_map, col):
        """Calculate TOTAL INCOME from dynamic layout with formula-aware resolution.

        Sums all effective numeric values in the income section.
        """
        total = 0.0

        if not self._dynamic_row_layout:
            return self._calculate_total_income(
                source_sheet, data_sheet, label_map, col
            )

        # Find income section - all items with section="income"
        # (these are the items before TOTAL INCOME in the layout)
        for item in self._dynamic_row_layout:
            label = item["label"]

            # Skip TOTAL INCOME itself
            if label == "TOTAL INCOME":
                continue
            # Stop at deduction section
            if label in ("TOTAL DEDUCTION", "NET PAY"):
                break

            # Include items in income section
            if item.get("section") == "income":
                value = self._get_value_dynamic_with_formula(
                    source_sheet, data_sheet, label_map, col, label, item
                )
                if value is not None and isinstance(value, (int, float)):
                    total += value

        return total

    def _calculate_total_deduction_dynamic(
        self, source_sheet, data_sheet, label_map, col
    ):
        """Calculate TOTAL DEDUCTION from dynamic layout with formula-aware resolution.

        Sums all effective numeric values in the deduction section including cash advances.
        """
        total = 0.0

        if not self._dynamic_row_layout:
            return self._calculate_total_deduction(
                source_sheet, data_sheet, label_map, col
            )

        # Find deduction section (after TOTAL INCOME, before NET PAY)
        in_deduction_section = False
        for item in self._dynamic_row_layout:
            if item["label"] == "TOTAL INCOME":
                in_deduction_section = True
                continue
            if item["label"] == "NET PAY":
                break
            if in_deduction_section:
                label = item["label"]
                # Skip headers
                if label in ("Cash Advances:", "Date", "TOTAL DEDUCTION"):
                    continue

                value = self._get_value_dynamic_with_formula(
                    source_sheet, data_sheet, label_map, col, label, item
                )
                if value is not None and isinstance(value, (int, float)):
                    total += value

        return total
