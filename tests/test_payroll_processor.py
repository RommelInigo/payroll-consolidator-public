import os
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

from payroll_processor import PayrollProcessor


class PayrollProcessorConsolidationTests(unittest.TestCase):
    def setUp(self):
        self.processor = PayrollProcessor()
        self.output_path = self.processor.process("base.xlsx")
        self.workbook = load_workbook(self.output_path, data_only=True)

    def tearDown(self):
        if os.path.exists(self.output_path):
            os.remove(self.output_path)

    def test_output_contains_only_payroll_consolidation_sheet(self):
        self.assertEqual(self.workbook.sheetnames, ["PAYROLL CONSOLIDATION"])

    def test_period_carry_forward_and_header_placement(self):
        sheet = self.workbook["PAYROLL CONSOLIDATION"]

        self.assertEqual(sheet.cell(4, 2).value, "JAN 1-15")
        self.assertIsNone(sheet.cell(4, 3).value)

        self.assertEqual(sheet.cell(4, 4).value, "JAN 16-31")
        self.assertIsNone(sheet.cell(4, 5).value)

        self.assertEqual(sheet.cell(4, 8).value, "FEB 1-15")

        self.assertEqual(sheet.cell(5, 2).value, "Berdos, A")
        self.assertEqual(sheet.cell(5, 3).value, "Cortez, P")

        self.assertEqual(sheet.cell(6, 2).value, "ILLUMINA")
        self.assertEqual(sheet.cell(6, 4).value, "ILLUMINA")

    def test_totals_are_numeric_values_not_formulas(self):
        sheet = self.workbook["PAYROLL CONSOLIDATION"]

        total_income_row = 35
        total_deduction_row = 51
        net_pay_row = 53

        for col in range(2, 10):
            income_val = sheet.cell(total_income_row, col).value
            deduction_val = sheet.cell(total_deduction_row, col).value
            net_pay_val = sheet.cell(net_pay_row, col).value

            if income_val is not None:
                self.assertIsInstance(income_val, (int, float))
            if deduction_val is not None:
                self.assertIsInstance(deduction_val, (int, float))
            if net_pay_val is not None:
                self.assertIsInstance(net_pay_val, (int, float))

    def test_cash_advances_extracted_from_unlabeled_rows(self):
        sheet = self.workbook["PAYROLL CONSOLIDATION"]

        cash_advance_1_row = 42
        cash_advance_2_row = 43
        cash_advance_3_row = 44

        for col in range(2, 10):
            ca1 = sheet.cell(cash_advance_1_row, col).value
            ca2 = sheet.cell(cash_advance_2_row, col).value
            ca3 = sheet.cell(cash_advance_3_row, col).value

            if ca1 is not None:
                self.assertIsInstance(ca1, (int, float))
            if ca2 is not None:
                self.assertIsInstance(ca2, (int, float))
            if ca3 is not None:
                self.assertIsInstance(ca3, (int, float))


class PayrollProcessorLargerDataTests(unittest.TestCase):
    def setUp(self):
        self.processor = PayrollProcessor()
        self.output_path = self.processor.process("larger data.xlsx")
        self.workbook = load_workbook(self.output_path, data_only=True)

    def tearDown(self):
        if os.path.exists(self.output_path):
            os.remove(self.output_path)

    def test_larger_data_output_structure(self):
        self.assertEqual(self.workbook.sheetnames, ["PAYROLL CONSOLIDATION"])

        sheet = self.workbook["PAYROLL CONSOLIDATION"]

        self.assertGreater(sheet.max_column, 10)

        basic_pay_values = []
        for col in range(2, sheet.max_column + 1):
            val = sheet.cell(7, col).value
            if val is not None:
                basic_pay_values.append(val)

        self.assertGreater(len(basic_pay_values), 10)


class PayrollProcessorEdgeCaseTests(unittest.TestCase):
    def setUp(self):
        self.processor = PayrollProcessor()

    def _create_minimal_template_workbook(self, path):
        workbook = Workbook()
        active_sheet = workbook.active
        if active_sheet is None:
            raise RuntimeError("Workbook has no active sheet")
        active_sheet.title = "PAYROLL CONSOLIDATION"
        workbook.save(path)

    def _create_employee_workbook(self, path):
        workbook = Workbook()
        active_sheet = workbook.active
        if active_sheet is None:
            raise RuntimeError("Workbook has no active sheet")
        active_sheet.title = "PAYROLL CONSOLIDATION"

        employee = workbook.create_sheet("Doe, J")
        employee.cell(4, 2, "JAN 1-15")
        employee.cell(5, 2, "PROJECT X")

        employee.cell(6, 1, "Basic Pay")
        employee.cell(6, 2, 1000)

        employee.cell(7, 1, "Witholding Tax")
        employee.cell(7, 2, 10)
        employee.cell(8, 1, "Pag-ibig")
        employee.cell(8, 2, 20)
        employee.cell(9, 1, "SSS")
        employee.cell(9, 2, 30)
        employee.cell(10, 1, "Philhealth")
        employee.cell(10, 2, 40)

        employee.cell(11, 1, "Date")
        employee.cell(11, 2, "2026-01-15")
        employee.cell(12, 2, 100)
        employee.cell(13, 2, 200)
        employee.cell(14, 2, 300)

        workbook.save(path)

    def _create_employee_workbook_with_labeled_cash_advance_rows(self, path):
        workbook = Workbook()
        active_sheet = workbook.active
        if active_sheet is None:
            raise RuntimeError("Workbook has no active sheet")
        active_sheet.title = "PAYROLL CONSOLIDATION"

        employee = workbook.create_sheet("Smith, A")
        employee.cell(4, 2, "JAN 1-15")
        employee.cell(5, 2, "PROJECT Y")

        employee.cell(7, 1, "Witholding Tax")
        employee.cell(7, 2, 10)
        employee.cell(8, 1, "Pag-ibig")
        employee.cell(8, 2, 20)
        employee.cell(9, 1, "SSS")
        employee.cell(9, 2, 30)
        employee.cell(10, 1, "Philhealth")
        employee.cell(10, 2, 40)

        employee.cell(11, 1, "Date")
        employee.cell(11, 2, "2026-01-15")
        employee.cell(12, 1, "Cash Advance 1")
        employee.cell(12, 2, 100)
        employee.cell(13, 1, "Cash Advance 2")
        employee.cell(13, 2, 200)
        employee.cell(14, 1, "Cash Advance 3")
        employee.cell(14, 2, 300)

        workbook.save(path)

    def test_raises_error_when_no_usable_employee_sheets(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "no_employee_sheets.xlsx")
            self._create_minimal_template_workbook(input_path)

            with self.assertRaisesRegex(ValueError, "No employee sheets"):
                self.processor.process(input_path)

    def test_raises_error_when_missing_consolidation_template_sheet(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "missing_template_sheet.xlsx")

            workbook = Workbook()
            active_sheet = workbook.active
            if active_sheet is None:
                raise RuntimeError("Workbook has no active sheet")
            active_sheet.title = "Doe, J"
            active_sheet.cell(4, 2, "JAN 1-15")
            active_sheet.cell(5, 2, "PROJECT X")
            active_sheet.cell(6, 1, "Basic Pay")
            active_sheet.cell(6, 2, 1000)
            workbook.save(input_path)

            with self.assertRaisesRegex(ValueError, "PAYROLL CONSOLIDATION"):
                self.processor.process(input_path)

    def test_unlabeled_cash_advances_are_written_to_consolidation_rows(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "unlabeled_cash_advances.xlsx")
            self._create_employee_workbook(input_path)

            output_path = self.processor.process(input_path)
            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            self.assertEqual(sheet.cell(42, 2).value, 100)
            self.assertEqual(sheet.cell(43, 2).value, 200)
            self.assertEqual(sheet.cell(44, 2).value, 300)

    def test_total_deduction_does_not_double_count_cash_advances(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "labeled_cash_advances.xlsx")
            self._create_employee_workbook_with_labeled_cash_advance_rows(input_path)

            output_path = self.processor.process(input_path)
            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            expected_total_deduction = 10 + 20 + 30 + 40 + 100 + 200 + 300
            self.assertEqual(sheet.cell(51, 2).value, expected_total_deduction)

    def test_totals_cells_are_not_formulas_in_saved_workbook(self):
        output_path = self.processor.process("base.xlsx")
        self.addCleanup(lambda: os.path.exists(output_path) and os.remove(output_path))

        workbook = load_workbook(output_path, data_only=False)
        sheet = workbook["PAYROLL CONSOLIDATION"]

        total_rows = (35, 51, 53)
        for row in total_rows:
            for col in range(2, sheet.max_column + 1):
                value = sheet.cell(row, col).value
                if value is not None:
                    self.assertFalse(
                        isinstance(value, str) and value.startswith("="),
                        msg=f"Expected numeric literal at row {row}, col {col}",
                    )


class PayrollProcessorProjectHeaderAfterColumnBTests(unittest.TestCase):
    """Test coverage for employee sheets where project headers start after column B."""

    def setUp(self):
        self.processor = PayrollProcessor()

    def _create_employee_workbook_with_project_in_column_d(self, path):
        workbook = Workbook()
        active_sheet = workbook.active
        if active_sheet is None:
            raise RuntimeError("Workbook has no active sheet")
        active_sheet.title = "PAYROLL CONSOLIDATION"

        employee = workbook.create_sheet("Doe, J")
        employee.cell(4, 2, "JAN 1-15")
        employee.cell(4, 4, "JAN 16-31")
        employee.cell(5, 4, "PROJECT X")

        employee.cell(6, 1, "Basic Pay")
        employee.cell(6, 2, 1000)
        employee.cell(6, 4, 2000)

        employee.cell(7, 1, "Witholding Tax")
        employee.cell(7, 2, 10)
        employee.cell(7, 4, 20)
        employee.cell(8, 1, "Pag-ibig")
        employee.cell(8, 2, 20)
        employee.cell(8, 4, 40)
        employee.cell(9, 1, "SSS")
        employee.cell(9, 2, 30)
        employee.cell(9, 4, 60)
        employee.cell(10, 1, "Philhealth")
        employee.cell(10, 2, 40)
        employee.cell(10, 4, 80)

        employee.cell(11, 1, "Date")
        employee.cell(12, 2, 100)
        employee.cell(12, 4, 200)
        employee.cell(13, 2, 200)
        employee.cell(13, 4, 400)
        employee.cell(14, 2, 300)
        employee.cell(14, 4, 600)

        workbook.save(path)

    def test_employee_sheet_with_project_in_column_d_is_detected(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "project_in_d.xlsx")
            self._create_employee_workbook_with_project_in_column_d(input_path)

            output_path = self.processor.process(input_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            self.assertEqual(sheet.cell(7, 2).value, 2000)
            self.assertIsNone(sheet.cell(7, 3).value)


class PayrollProcessorBlankProjectRowTests(unittest.TestCase):
    """Test coverage for employee sheets with a completely blank project row (row 5)."""

    def setUp(self):
        self.processor = PayrollProcessor()

    def _create_employee_workbook_with_blank_project_row(self, path):
        workbook = Workbook()
        active_sheet = workbook.active
        if active_sheet is None:
            raise RuntimeError("Workbook has no active sheet")
        active_sheet.title = "PAYROLL CONSOLIDATION"

        employee = workbook.create_sheet("YAMSON, D")
        employee.cell(1, 1, "2025 REDHDYRO")
        employee.cell(4, 2, "JAN 1-15")
        employee.cell(4, 3, "JAN 16-31")
        employee.cell(4, 4, "FEB 1-15")
        employee.cell(5, 2, None)
        employee.cell(5, 3, None)
        employee.cell(5, 4, None)

        employee.cell(6, 1, "Basic Pay")
        employee.cell(6, 2, 1000)
        employee.cell(6, 3, 1500)
        employee.cell(6, 4, 2000)

        employee.cell(7, 1, "Allowances")
        employee.cell(7, 2, 100)
        employee.cell(7, 3, 150)
        employee.cell(7, 4, 200)

        employee.cell(8, 1, "TOTAL INCOME")
        employee.cell(8, 2, 1100)
        employee.cell(8, 3, 1650)
        employee.cell(8, 4, 2200)

        employee.cell(9, 1, "Witholding Tax")
        employee.cell(9, 2, 10)
        employee.cell(9, 3, 15)
        employee.cell(9, 4, 20)
        employee.cell(10, 1, "Pag-ibig")
        employee.cell(10, 2, 20)
        employee.cell(10, 3, 30)
        employee.cell(10, 4, 40)
        employee.cell(11, 1, "SSS")
        employee.cell(11, 2, 30)
        employee.cell(11, 3, 45)
        employee.cell(11, 4, 60)
        employee.cell(12, 1, "Philhealth")
        employee.cell(12, 2, 40)
        employee.cell(12, 3, 60)
        employee.cell(12, 4, 80)

        employee.cell(13, 1, "TOTAL DEDUCTION")
        employee.cell(13, 2, 100)
        employee.cell(13, 3, 150)
        employee.cell(13, 4, 200)

        employee.cell(14, 1, "NET PAY")
        employee.cell(14, 2, 1000)
        employee.cell(14, 3, 1500)
        employee.cell(14, 4, 2000)

        employee.cell(15, 1, "Date")
        employee.cell(16, 2, 100)
        employee.cell(16, 3, 200)
        employee.cell(16, 4, 300)
        employee.cell(17, 2, 200)
        employee.cell(17, 3, 400)
        employee.cell(17, 4, 600)
        employee.cell(18, 2, 300)
        employee.cell(18, 3, 600)
        employee.cell(18, 4, 900)

        workbook.save(path)

    def test_employee_sheet_with_blank_project_row_is_detected(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "blank_project_row.xlsx")
            self._create_employee_workbook_with_blank_project_row(input_path)

            output_path = self.processor.process(input_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            self.assertEqual(sheet.cell(5, 2).value, "YAMSON, D")
            self.assertEqual(sheet.cell(7, 2).value, 1000)

    def test_blank_project_row_writes_blank_project_name_in_consolidation(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "blank_project_row.xlsx")
            self._create_employee_workbook_with_blank_project_row(input_path)

            output_path = self.processor.process(input_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            self.assertIsNone(sheet.cell(6, 2).value)
            self.assertIsNone(sheet.cell(6, 3).value)


class PayrollProcessorConsolidationTitleTests(unittest.TestCase):
    """Regression tests for consolidation A1 title."""

    def setUp(self):
        self.processor = PayrollProcessor()

    def _create_employee_workbook_with_title(self, path, title):
        workbook = Workbook()
        active_sheet = workbook.active
        if active_sheet is None:
            raise RuntimeError("Workbook has no active sheet")
        active_sheet.title = "PAYROLL CONSOLIDATION"

        employee = workbook.create_sheet("Doe, J")
        employee.cell(1, 1, title)
        employee.cell(4, 2, "JAN 1-15")
        employee.cell(5, 2, "PROJECT X")

        employee.cell(6, 1, "Basic Pay")
        employee.cell(6, 2, 1000)

        employee.cell(7, 1, "Witholding Tax")
        employee.cell(7, 2, 10)
        employee.cell(8, 1, "Pag-ibig")
        employee.cell(8, 2, 20)
        employee.cell(9, 1, "SSS")
        employee.cell(9, 2, 30)
        employee.cell(10, 1, "Philhealth")
        employee.cell(10, 2, 40)

        employee.cell(11, 1, "Date")
        employee.cell(12, 2, 100)
        employee.cell(13, 2, 200)
        employee.cell(14, 2, 300)

        workbook.save(path)

    def test_consolidation_a1_matches_employee_sheet_title(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "with_title.xlsx")
            self._create_employee_workbook_with_title(input_path, "2025 REDHDYRO")

            output_path = self.processor.process(input_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            self.assertEqual(sheet.cell(1, 1).value, "2025 REDHDYRO")

    def test_consolidation_a1_falls_back_to_default_when_no_title(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "no_title.xlsx")
            self._create_employee_workbook_with_title(input_path, "")

            output_path = self.processor.process(input_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            self.assertEqual(sheet.cell(1, 1).value, "PAYROLL CONSOLIDATION")


class PayrollProcessorPeriodOrderingTests(unittest.TestCase):
    """Regression tests for period ordering and normalization in consolidated output."""

    def setUp(self):
        self.processor = PayrollProcessor()

    def _create_workbook_with_periods_out_of_order(
        self, path, periods, employee_name="Doe, J"
    ):
        """Create a workbook where periods are in non-chronological order."""
        workbook = Workbook()
        active_sheet = workbook.active
        if active_sheet is None:
            raise RuntimeError("Workbook has no active sheet")
        active_sheet.title = "PAYROLL CONSOLIDATION"

        employee = workbook.create_sheet(employee_name)
        col = 2
        for period in periods:
            employee.cell(4, col, period)
            employee.cell(5, col, "PROJECT X")

            employee.cell(6, 1, "Basic Pay")
            employee.cell(6, col, 1000)

            employee.cell(7, 1, "Witholding Tax")
            employee.cell(7, col, 10)
            employee.cell(8, 1, "Pag-ibig")
            employee.cell(8, col, 20)
            employee.cell(9, 1, "SSS")
            employee.cell(9, col, 30)
            employee.cell(10, 1, "Philhealth")
            employee.cell(10, col, 40)

            employee.cell(11, 1, "Date")
            employee.cell(12, col, 100)
            employee.cell(13, col, 200)
            employee.cell(14, col, 300)

            col += 1

        workbook.save(path)

    def test_consolidated_period_headers_are_chronological(self):
        """Test that periods in non-chronological input order are sorted chronologically."""
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "out_of_order.xlsx")
            # Input periods out of chronological order: JUN, APR, FEB
            self._create_workbook_with_periods_out_of_order(
                input_path, ["JUN 1-15", "APR 16-30", "FEB 1-15"]
            )

            output_path = self.processor.process(input_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            # Should be sorted chronologically: FEB, APR, JUN
            # Each period has one segment, so they're in consecutive columns
            self.assertEqual(sheet.cell(4, 2).value, "FEB 1-15")
            self.assertEqual(sheet.cell(4, 3).value, "APR 16-30")
            self.assertEqual(sheet.cell(4, 4).value, "JUN 1-15")

    def test_period_label_variant_normalized_to_canonical_format(self):
        """Test that period label variant like JUN16-25 is normalized to JUN 16-25."""
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "variant_format.xlsx")
            # Input uses no-space variant
            self._create_workbook_with_periods_out_of_order(input_path, ["JUN16-25"])

            output_path = self.processor.process(input_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            # Should be normalized to canonical format
            self.assertEqual(sheet.cell(4, 2).value, "JUN 16-25")

    def test_period_variants_grouped_as_same_period(self):
        """Test that JUN16-25 and JUN 16-25 are grouped as the same pay period."""
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "variant_grouping.xlsx")
            workbook = Workbook()
            active_sheet = workbook.active
            if active_sheet is None:
                raise RuntimeError("Workbook has no active sheet")
            active_sheet.title = "PAYROLL CONSOLIDATION"

            # Two employees with different format variants
            emp1 = workbook.create_sheet("Doe, J")
            emp1.cell(4, 2, "JUN16-25")  # No space variant
            emp1.cell(5, 2, "PROJECT X")
            emp1.cell(6, 1, "Basic Pay")
            emp1.cell(6, 2, 1000)
            emp1.cell(7, 1, "Witholding Tax")
            emp1.cell(7, 2, 10)
            emp1.cell(8, 1, "Pag-ibig")
            emp1.cell(8, 2, 20)
            emp1.cell(9, 1, "SSS")
            emp1.cell(9, 2, 30)
            emp1.cell(10, 1, "Philhealth")
            emp1.cell(10, 2, 40)
            emp1.cell(11, 1, "Date")
            emp1.cell(12, 2, 100)
            emp1.cell(13, 2, 200)
            emp1.cell(14, 2, 300)

            emp2 = workbook.create_sheet("Smith, A")
            emp2.cell(4, 2, "JUN 16-25")  # Space variant
            emp2.cell(5, 2, "PROJECT Y")
            emp2.cell(6, 1, "Basic Pay")
            emp2.cell(6, 2, 2000)
            emp2.cell(7, 1, "Witholding Tax")
            emp2.cell(7, 2, 20)
            emp2.cell(8, 1, "Pag-ibig")
            emp2.cell(8, 2, 40)
            emp2.cell(9, 1, "SSS")
            emp2.cell(9, 2, 60)
            emp2.cell(10, 1, "Philhealth")
            emp2.cell(10, 2, 80)
            emp2.cell(11, 1, "Date")
            emp2.cell(12, 2, 200)
            emp2.cell(13, 2, 400)
            emp2.cell(14, 2, 600)

            workbook.save(input_path)

            output_path = self.processor.process(input_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            # Should be grouped as one period, with canonical label written once
            # Both columns should have the same period label (canonical form)
            self.assertEqual(sheet.cell(4, 2).value, "JUN 16-25")
            self.assertIsNone(
                sheet.cell(4, 3).value
            )  # Period written only for first column in group


class PayrollProcessorDynamicMappingTests(unittest.TestCase):
    """Tests for dynamic label discovery and insertion."""

    def setUp(self):
        self.processor = PayrollProcessor()

    def _build_template_workbook(self, path, labels, cash_advance_count=3):
        """Build a minimal template workbook with configurable column-A labels and cash advance rows.

        Args:
            path: Output path for the workbook
            labels: List of label strings for column A (payroll rows)
            cash_advance_count: Number of cash advance placeholder rows after Date
        """
        workbook = Workbook()
        sheet = workbook.active
        if sheet is None:
            raise RuntimeError("Workbook has no active sheet")
        sheet.title = "PAYROLL CONSOLIDATION"

        # Write labels to column A starting at row 7
        row = 7
        for label in labels:
            sheet.cell(row, 1, label)
            row += 1

        # Add cash advance section if there's a "Date" label
        if "Date" in labels:
            date_row = 7 + labels.index("Date")
            # Add Cash Advances: header
            sheet.cell(row, 1, "Cash Advances:")
            sheet.cell(row + 1, 1, "Date")
            # Add placeholder rows after Date
            for i in range(cash_advance_count):
                sheet.cell(row + 2 + i, 1, None)  # Blank label
                sheet.cell(row + 2 + i, 2, 0)  # Placeholder value
            # Add TOTAL DEDUCTION after cash advances
            sheet.cell(row + 2 + cash_advance_count, 1, "TOTAL DEDUCTION")
            sheet.cell(row + 3 + cash_advance_count, 1, "NET PAY")

        workbook.save(path)
        return path

    def _build_employee_workbook_with_labels(
        self,
        path,
        employee_name,
        period,
        project,
        labels_with_values,
        cash_advance_count=3,
        extra_label=None,
        extra_value=None,
    ):
        """Build an employee workbook with configurable labels and values.

        Args:
            path: Output path
            employee_name: Employee sheet name
            period: Period label (e.g., "JAN 1-15")
            project: Project name
            labels_with_values: Dict of {label: value} for payroll items
            cash_advance_count: Number of cash advance rows
            extra_label: Optional extra label not in template
            extra_value: Value for extra label
        """
        workbook = Workbook()
        # Create template sheet
        template = workbook.active
        if template is None:
            raise RuntimeError("Workbook has no active sheet")
        template.title = "PAYROLL CONSOLIDATION"

        # Create employee sheet
        employee = workbook.create_sheet(employee_name)
        employee.cell(4, 2, period)
        employee.cell(5, 2, project)

        # Write payroll labels and values
        row = 6
        for label, value in labels_with_values.items():
            employee.cell(row, 1, label)
            employee.cell(row, 2, value)
            row += 1

        # Add Date row
        employee.cell(row, 1, "Date")
        date_row = row
        row += 1

        # Add cash advance placeholder rows
        for i in range(cash_advance_count):
            employee.cell(row, 1, None)  # No label
            employee.cell(row, 2, 100 * (i + 1))  # Values: 100, 200, 300
            row += 1

        # Add extra label if provided (insert before TOTAL INCOME if it exists)
        if extra_label and extra_value is not None:
            employee.cell(row, 1, extra_label)
            employee.cell(row, 2, extra_value)
            row += 1

        # Add TOTAL INCOME and TOTAL DEDUCTION anchors if not in labels
        if "TOTAL INCOME" not in labels_with_values:
            employee.cell(row, 1, "TOTAL INCOME")
            employee.cell(row, 2, 1000)  # Dummy value
            row += 1
        if "TOTAL DEDUCTION" not in labels_with_values:
            employee.cell(row, 1, "TOTAL DEDUCTION")
            employee.cell(row, 2, 100)  # Dummy value
            row += 1
        if "NET PAY" not in labels_with_values:
            employee.cell(row, 1, "NET PAY")
            employee.cell(row, 2, 900)  # Dummy value

        workbook.save(path)
        return path

    def test_dynamic_label_insertion_and_zero_default(self):
        """Test 1.2: Inserted employee-only income label (e.g., Meals Boracay) defaults missing/blank to 0.0"""
        with tempfile.TemporaryDirectory() as temp_dir:
            # Template with standard labels
            template_labels = [
                "Basic Pay",
                "Allowances",
                "TOTAL INCOME",
                "Witholding Tax",
                "Pag-ibig",
                "SSS",
                "Philhealth",
                "Date",
                "TOTAL DEDUCTION",
                "NET PAY",
            ]
            input_path = os.path.join(temp_dir, "template.xlsx")
            self._build_template_workbook(
                input_path, template_labels, cash_advance_count=3
            )

            # Employee with extra label "Meals Boracay"
            employee_path = os.path.join(temp_dir, "with_extra.xlsx")
            workbook = Workbook()
            template = workbook.active
            if template is None:
                raise RuntimeError("Workbook has no active sheet")
            template.title = "PAYROLL CONSOLIDATION"
            # Copy template labels
            row = 7
            for label in template_labels:
                template.cell(row, 1, label)
                row += 1

            emp = workbook.create_sheet("Doe, J")
            emp.cell(4, 2, "JAN 1-15")
            emp.cell(5, 2, "PROJECT X")

            # Standard labels with values
            emp.cell(6, 1, "Basic Pay")
            emp.cell(6, 2, 1000)
            emp.cell(7, 1, "Allowances")
            emp.cell(7, 2, 200)

            # Extra label "Meals Boracay" in income section (between Basic Pay and TOTAL INCOME)
            emp.cell(8, 1, "Meals Boracay")
            emp.cell(8, 2, 50)

            emp.cell(9, 1, "TOTAL INCOME")
            emp.cell(9, 2, 1250)

            emp.cell(10, 1, "Witholding Tax")
            emp.cell(10, 2, 100)
            emp.cell(11, 1, "Pag-ibig")
            emp.cell(11, 2, 50)
            emp.cell(12, 1, "SSS")
            emp.cell(12, 2, 100)
            emp.cell(13, 1, "Philhealth")
            emp.cell(13, 2, 50)

            emp.cell(14, 1, "Date")
            emp.cell(15, 2, 100)
            emp.cell(16, 2, 200)
            emp.cell(17, 2, 300)

            emp.cell(18, 1, "TOTAL DEDUCTION")
            emp.cell(18, 2, 800)
            emp.cell(19, 1, "NET PAY")
            emp.cell(19, 2, 450)

            workbook.save(employee_path)

            # This should fail initially - processor doesn't handle dynamic labels yet
            output_path = self.processor.process(employee_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            # Check that "Meals Boracay" row was inserted
            found_meals = False
            for row in range(1, sheet.max_row + 1):
                if sheet.cell(row, 1).value == "Meals Boracay":
                    found_meals = True
                    # This employee has the value 50
                    self.assertEqual(sheet.cell(row, 2).value, 50)
                    break

            self.assertTrue(
                found_meals, "Meals Boracay label should be inserted into consolidation"
            )

            # For another employee WITHOUT Meals Boracay, value should default to 0.0
            # Add another employee without the extra label
            workbook = load_workbook(employee_path)
            emp2 = workbook.create_sheet("Smith, A")
            emp2.cell(4, 2, "JAN 1-15")
            emp2.cell(5, 2, "PROJECT Y")
            emp2.cell(6, 1, "Basic Pay")
            emp2.cell(6, 2, 1500)
            emp2.cell(7, 1, "Allowances")
            emp2.cell(7, 2, 300)
            emp2.cell(8, 1, "TOTAL INCOME")
            emp2.cell(8, 2, 1800)
            emp2.cell(9, 1, "Witholding Tax")
            emp2.cell(9, 2, 150)
            emp2.cell(10, 1, "Pag-ibig")
            emp2.cell(10, 2, 75)
            emp2.cell(11, 1, "SSS")
            emp2.cell(11, 2, 150)
            emp2.cell(12, 1, "Philhealth")
            emp2.cell(12, 2, 75)
            emp2.cell(13, 1, "Date")
            emp2.cell(14, 2, 150)
            emp2.cell(15, 2, 250)
            emp2.cell(16, 2, 350)
            emp2.cell(17, 1, "TOTAL DEDUCTION")
            emp2.cell(17, 2, 1050)
            emp2.cell(18, 1, "NET PAY")
            emp2.cell(18, 2, 750)
            workbook.save(employee_path)

            output_path = self.processor.process(employee_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            # Find Meals Boracay row - Smith's column should have 0.0
            for row in range(1, sheet.max_row + 1):
                if sheet.cell(row, 1).value == "Meals Boracay":
                    # Column 2 is Doe (50), column 3 should be Smith (0.0)
                    self.assertEqual(sheet.cell(row, 3).value, 0.0)

    def test_dynamic_deduction_label_is_inserted_before_total_deduction(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "deduction_label_dynamic.xlsx")

            workbook = Workbook()
            template = workbook.active
            if template is None:
                raise RuntimeError("Workbook has no active sheet")
            template.title = "PAYROLL CONSOLIDATION"

            template_labels = [
                "Basic Pay",
                "TOTAL INCOME",
                "Witholding Tax",
                "Date",
                "TOTAL DEDUCTION",
                "NET PAY",
            ]
            for i, label in enumerate(template_labels, start=7):
                template.cell(i, 1, label)
            template.cell(12, 2, 0)
            template.cell(13, 2, 0)
            template.cell(14, 2, 0)

            employee = workbook.create_sheet("Doe, J")
            employee.cell(4, 2, "JAN 1-15")
            employee.cell(5, 2, "PROJECT X")
            employee.cell(6, 1, "Basic Pay")
            employee.cell(6, 2, 1000)
            employee.cell(7, 1, "TOTAL INCOME")
            employee.cell(7, 2, 1000)
            employee.cell(8, 1, "Witholding Tax")
            employee.cell(8, 2, 100)
            employee.cell(9, 1, "Loan")
            employee.cell(9, 2, 50)
            employee.cell(10, 1, "TOTAL DEDUCTION")
            employee.cell(10, 2, 150)
            employee.cell(11, 1, "NET PAY")
            employee.cell(11, 2, 850)
            employee.cell(12, 1, "Date")
            employee.cell(13, 2, 10)
            employee.cell(14, 2, 20)
            employee.cell(15, 2, 30)

            workbook.save(input_path)

            output_path = self.processor.process(input_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            output_wb = load_workbook(output_path, data_only=True)
            sheet = output_wb["PAYROLL CONSOLIDATION"]

            loan_row = None
            total_deduction_row = None
            for row in range(1, sheet.max_row + 1):
                label = sheet.cell(row, 1).value
                if label == "Loan":
                    loan_row = row
                if label == "TOTAL DEDUCTION":
                    total_deduction_row = row

            self.assertIsNotNone(
                loan_row, "Employee deduction label should be inserted"
            )
            self.assertIsNotNone(
                total_deduction_row, "TOTAL DEDUCTION row should exist"
            )
            if loan_row is None or total_deduction_row is None:
                self.fail("Expected Loan and TOTAL DEDUCTION rows to be present")
            self.assertLess(loan_row, total_deduction_row)
            self.assertEqual(sheet.cell(loan_row, 2).value, 50)

    def test_blank_label_value_defaults_to_numeric_zero(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "blank_label_value.xlsx")

            workbook = Workbook()
            template = workbook.active
            if template is None:
                raise RuntimeError("Workbook has no active sheet")
            template.title = "PAYROLL CONSOLIDATION"

            template_labels = [
                "Basic Pay",
                "Allowances",
                "TOTAL INCOME",
                "Witholding Tax",
                "Date",
                "TOTAL DEDUCTION",
                "NET PAY",
            ]
            for i, label in enumerate(template_labels, start=7):
                template.cell(i, 1, label)
            template.cell(12, 2, 0)
            template.cell(13, 2, 0)
            template.cell(14, 2, 0)

            employee = workbook.create_sheet("Doe, J")
            employee.cell(4, 2, "JAN 1-15")
            employee.cell(5, 2, "PROJECT X")
            employee.cell(6, 1, "Basic Pay")
            employee.cell(6, 2, 1000)
            employee.cell(7, 1, "Allowances")
            employee.cell(7, 2, "   ")
            employee.cell(8, 1, "TOTAL INCOME")
            employee.cell(8, 2, 1000)
            employee.cell(9, 1, "Witholding Tax")
            employee.cell(9, 2, 100)
            employee.cell(10, 1, "Date")
            employee.cell(11, 2, 10)
            employee.cell(12, 2, 20)
            employee.cell(13, 2, 30)
            employee.cell(14, 1, "TOTAL DEDUCTION")
            employee.cell(14, 2, 160)
            employee.cell(15, 1, "NET PAY")
            employee.cell(15, 2, 840)

            workbook.save(input_path)

            output_path = self.processor.process(input_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            output_wb = load_workbook(output_path, data_only=True)
            sheet = output_wb["PAYROLL CONSOLIDATION"]

            allowances_row = None
            for row in range(1, sheet.max_row + 1):
                if sheet.cell(row, 1).value == "Allowances":
                    allowances_row = row
                    break

            self.assertIsNotNone(allowances_row, "Allowances row should exist")
            if allowances_row is None:
                self.fail("Expected Allowances row to be present")
            self.assertEqual(sheet.cell(allowances_row, 2).value, 0.0)

    def test_extra_label_tie_breaker_orders_by_label_text(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "extra_label_tie_breaker.xlsx")

            workbook = Workbook()
            template = workbook.active
            if template is None:
                raise RuntimeError("Workbook has no active sheet")
            template.title = "PAYROLL CONSOLIDATION"

            template_labels = [
                "Basic Pay",
                "TOTAL INCOME",
                "Witholding Tax",
                "Date",
                "TOTAL DEDUCTION",
                "NET PAY",
            ]
            for i, label in enumerate(template_labels, start=7):
                template.cell(i, 1, label)
            template.cell(12, 2, 0)
            template.cell(13, 2, 0)
            template.cell(14, 2, 0)

            employee_1 = workbook.create_sheet("Zulu, Z")
            employee_1.cell(4, 2, "JAN 1-15")
            employee_1.cell(5, 2, "PROJECT X")
            employee_1.cell(6, 1, "Basic Pay")
            employee_1.cell(6, 2, 1000)
            employee_1.cell(7, 1, "TOTAL INCOME")
            employee_1.cell(7, 2, 1000)
            employee_1.cell(8, 1, "Witholding Tax")
            employee_1.cell(8, 2, 100)
            employee_1.cell(9, 1, "Zeta Fee")
            employee_1.cell(9, 2, 25)
            employee_1.cell(10, 1, "TOTAL DEDUCTION")
            employee_1.cell(10, 2, 125)
            employee_1.cell(11, 1, "NET PAY")
            employee_1.cell(11, 2, 875)
            employee_1.cell(12, 1, "Date")
            employee_1.cell(13, 2, 5)
            employee_1.cell(14, 2, 5)
            employee_1.cell(15, 2, 5)

            employee_2 = workbook.create_sheet("Alpha, A")
            employee_2.cell(4, 2, "JAN 1-15")
            employee_2.cell(5, 2, "PROJECT Y")
            employee_2.cell(6, 1, "Basic Pay")
            employee_2.cell(6, 2, 1000)
            employee_2.cell(7, 1, "TOTAL INCOME")
            employee_2.cell(7, 2, 1000)
            employee_2.cell(8, 1, "Witholding Tax")
            employee_2.cell(8, 2, 100)
            employee_2.cell(9, 1, "Alpha Fee")
            employee_2.cell(9, 2, 25)
            employee_2.cell(10, 1, "TOTAL DEDUCTION")
            employee_2.cell(10, 2, 125)
            employee_2.cell(11, 1, "NET PAY")
            employee_2.cell(11, 2, 875)
            employee_2.cell(12, 1, "Date")
            employee_2.cell(13, 2, 5)
            employee_2.cell(14, 2, 5)
            employee_2.cell(15, 2, 5)

            workbook.save(input_path)

            output_path = self.processor.process(input_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            output_wb = load_workbook(output_path, data_only=True)
            sheet = output_wb["PAYROLL CONSOLIDATION"]

            alpha_row = None
            zeta_row = None
            for row in range(1, sheet.max_row + 1):
                if sheet.cell(row, 1).value == "Alpha Fee":
                    alpha_row = row
                if sheet.cell(row, 1).value == "Zeta Fee":
                    zeta_row = row

            self.assertIsNotNone(alpha_row)
            self.assertIsNotNone(zeta_row)
            if alpha_row is None or zeta_row is None:
                self.fail("Expected both Alpha Fee and Zeta Fee rows to be present")
            self.assertLess(alpha_row, zeta_row)

    def test_label_map_uses_dynamic_cash_advance_count(self):
        workbook = Workbook()
        sheet = workbook.active
        if sheet is None:
            raise RuntimeError("Workbook has no active sheet")
        sheet.title = "Doe, J"
        sheet.cell(6, 1, "Basic Pay")
        sheet.cell(10, 1, "Date")
        sheet.cell(11, 2, 100)
        sheet.cell(12, 2, 200)
        sheet.cell(13, 2, 300)
        sheet.cell(14, 2, 400)
        sheet.cell(15, 2, 500)

        self.processor._cash_advance_count = 5
        label_map = self.processor._build_label_map(sheet)

        self.assertEqual(label_map.get("__cash_advance_0__"), 11)
        self.assertEqual(label_map.get("__cash_advance_1__"), 12)
        self.assertEqual(label_map.get("__cash_advance_2__"), 13)
        self.assertEqual(label_map.get("__cash_advance_3__"), 14)
        self.assertEqual(label_map.get("__cash_advance_4__"), 15)

    def test_template_derived_cash_advance_count(self):
        """Test 1.3: Template-derived cash advance row count (5 rows) defaults missing/blank to 0.0"""
        with tempfile.TemporaryDirectory() as temp_dir:
            # Template with 5 cash advance placeholder rows
            template_labels = [
                "Basic Pay",
                "TOTAL INCOME",
                "Witholding Tax",
                "Date",
            ]
            # Build template with 5 cash advance placeholders (the labels list needs to include them)
            input_path = os.path.join(temp_dir, "template_5ca.xlsx")
            self._build_template_workbook(
                input_path, template_labels, cash_advance_count=5
            )

            # Employee workbook with 5 cash advances
            employee_path = os.path.join(temp_dir, "employee_5ca.xlsx")
            workbook = Workbook()
            template = workbook.active
            if template is None:
                raise RuntimeError("Workbook has no active sheet")
            template.title = "PAYROLL CONSOLIDATION"

            # Copy template structure - write labels and cash advance placeholders
            row = 7
            for label in template_labels:
                template.cell(row, 1, label)
                row += 1

            # Add Cash Advances: header and Date
            template.cell(row, 1, "Cash Advances:")
            template.cell(row + 1, 1, "Date")
            # Add 5 placeholder rows with numeric values in column B
            template.cell(row + 2, 2, 0)
            template.cell(row + 3, 2, 0)
            template.cell(row + 4, 2, 0)
            template.cell(row + 5, 2, 0)
            template.cell(row + 6, 2, 0)
            # Add TOTAL DEDUCTION and NET PAY
            template.cell(row + 7, 1, "TOTAL DEDUCTION")
            template.cell(row + 8, 1, "NET PAY")

            emp = workbook.create_sheet("Doe, J")
            emp.cell(4, 2, "JAN 1-15")
            emp.cell(5, 2, "PROJECT X")

            emp.cell(6, 1, "Basic Pay")
            emp.cell(6, 2, 1000)
            emp.cell(7, 1, "TOTAL INCOME")
            emp.cell(7, 2, 1000)
            emp.cell(8, 1, "Witholding Tax")
            emp.cell(8, 2, 100)
            emp.cell(9, 1, "Date")
            emp.cell(10, 2, 50)
            emp.cell(11, 2, 100)
            emp.cell(12, 2, 150)
            emp.cell(13, 2, 200)
            emp.cell(14, 2, 250)
            emp.cell(15, 1, "TOTAL DEDUCTION")
            emp.cell(15, 2, 850)
            emp.cell(16, 1, "NET PAY")
            emp.cell(16, 2, 150)

            workbook.save(employee_path)

            output_path = self.processor.process(employee_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            # Check that 5 cash advance rows are in output
            # Find Date row, then check next 5 rows
            date_row = None
            for row in range(1, sheet.max_row + 1):
                if sheet.cell(row, 1).value == "Date":
                    date_row = row
                    break

            self.assertIsNotNone(date_row, "Date row should exist")

            # Should have 5 cash advance rows after Date
            if date_row is None:
                self.fail("Expected Date row to be present")
            for i in range(5):
                ca_row = date_row + 1 + i
                value = sheet.cell(ca_row, 2).value
                expected = 50 * (i + 1)
                self.assertEqual(
                    value, expected, f"Cash advance {i + 1} should be {expected}"
                )

    def test_dynamic_totals_include_inserted_labels(self):
        """Test 1.4: Computed TOTAL INCOME/TOTAL DEDUCTION include dynamically inserted labels"""
        with tempfile.TemporaryDirectory() as temp_dir:
            # Template without the extra label
            template_labels = [
                "Basic Pay",
                "Allowances",
                "TOTAL INCOME",
                "Witholding Tax",
                "Pag-ibig",
                "Date",
                "TOTAL DEDUCTION",
                "NET PAY",
            ]
            input_path = os.path.join(temp_dir, "template.xlsx")
            self._build_template_workbook(input_path, template_labels)

            # Employee with extra income label "Meals Boracay" = 100
            employee_path = os.path.join(temp_dir, "with_extra_income.xlsx")
            workbook = Workbook()
            template = workbook.active
            if template is None:
                raise RuntimeError("Workbook has no active sheet")
            template.title = "PAYROLL CONSOLIDATION"
            row = 7
            for label in template_labels:
                template.cell(row, 1, label)
                row += 1

            emp = workbook.create_sheet("Doe, J")
            emp.cell(4, 2, "JAN 1-15")
            emp.cell(5, 2, "PROJECT X")

            emp.cell(6, 1, "Basic Pay")
            emp.cell(6, 2, 1000)
            emp.cell(7, 1, "Allowances")
            emp.cell(7, 2, 200)
            emp.cell(8, 1, "Meals Boracay")  # Extra label
            emp.cell(8, 2, 100)
            emp.cell(9, 1, "TOTAL INCOME")  # Should include Meals Boracay
            emp.cell(9, 2, 1300)  # Would be 1200 without extra
            emp.cell(10, 1, "Witholding Tax")
            emp.cell(10, 2, 100)
            emp.cell(11, 1, "Pag-ibig")
            emp.cell(11, 2, 50)
            emp.cell(12, 1, "Date")
            emp.cell(13, 2, 100)
            emp.cell(14, 2, 200)
            emp.cell(15, 2, 300)
            emp.cell(16, 1, "TOTAL DEDUCTION")
            emp.cell(16, 2, 750)
            emp.cell(17, 1, "NET PAY")
            emp.cell(17, 2, 550)

            workbook.save(employee_path)

            output_path = self.processor.process(employee_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            # Find TOTAL INCOME row and verify it includes the extra label
            total_income_row = None
            for row in range(1, sheet.max_row + 1):
                if sheet.cell(row, 1).value == "TOTAL INCOME":
                    total_income_row = row
                    break

            self.assertIsNotNone(total_income_row, "TOTAL INCOME row should exist")

            # TOTAL INCOME should be computed: Basic Pay (1000) + Allowances (200) + Meals Boracay (100) = 1300
            if total_income_row is None:
                self.fail("Expected TOTAL INCOME row to be present")
            total_income_value = sheet.cell(total_income_row, 2).value
            self.assertEqual(
                total_income_value,
                1300,
                "TOTAL INCOME should include dynamically inserted Meals Boracay label",
            )


class PayrollProcessorFormulaRobustnessTests(unittest.TestCase):
    """Tests for handling formula-backed payroll values in employee sheets.

    These tests verify that:
    1. Line-item values backed by formulas are included in consolidation
    2. Employee total-row formulas do NOT drive consolidated totals (line items do)
    """

    def setUp(self):
        self.processor = PayrollProcessor()

    def _create_employee_workbook_with_formula_line_items(self, path):
        """Create an employee workbook where line-item values are formulas.

        Uses formulas like =1000 (which Excel evaluates to 1000) to test that
        the processor correctly extracts effective numeric values.
        """
        workbook = Workbook()
        active_sheet = workbook.active
        if active_sheet is None:
            raise RuntimeError("Workbook has no active sheet")
        active_sheet.title = "PAYROLL CONSOLIDATION"

        employee = workbook.create_sheet("Doe, J")
        employee.cell(4, 2, "JAN 1-15")
        employee.cell(5, 2, "PROJECT X")

        # Line items as formulas (openpyxl stores formula string, Excel caches value)
        employee.cell(6, 1, "Basic Pay")
        employee.cell(6, 2, "=1000")  # Formula that evaluates to 1000

        employee.cell(7, 1, "Allowances")
        employee.cell(7, 2, "=200")  # Formula that evaluates to 200

        employee.cell(8, 1, "TOTAL INCOME")
        employee.cell(8, 2, 1200)  # Literal value (not a formula)

        employee.cell(9, 1, "Witholding Tax")
        employee.cell(9, 2, "=100")  # Formula

        employee.cell(10, 1, "Pag-ibig")
        employee.cell(10, 2, "=50")  # Formula

        employee.cell(11, 1, "SSS")
        employee.cell(11, 2, "=100")  # Formula

        employee.cell(12, 1, "Philhealth")
        employee.cell(12, 2, "=50")  # Formula

        employee.cell(13, 1, "TOTAL DEDUCTION")
        employee.cell(13, 2, 300)  # Literal value

        employee.cell(14, 1, "NET PAY")
        employee.cell(14, 2, 900)  # Literal value

        employee.cell(15, 1, "Date")
        employee.cell(16, 2, 100)
        employee.cell(17, 2, 200)
        employee.cell(18, 2, 300)

        workbook.save(path)

    def _create_employee_workbook_with_formula_total_rows(self, path):
        """Create an employee workbook where total rows are formulas.

        Tests that consolidated totals are computed from line items, not from
        the employee's TOTAL INCOME/TOTAL DEDUCTION/NET PAY formulas.
        """
        workbook = Workbook()
        active_sheet = workbook.active
        if active_sheet is None:
            raise RuntimeError("Workbook has no active sheet")
        active_sheet.title = "PAYROLL CONSOLIDATION"

        employee = workbook.create_sheet("Smith, A")
        employee.cell(4, 2, "JAN 1-15")
        employee.cell(5, 2, "PROJECT Y")

        # Line items as literal values
        employee.cell(6, 1, "Basic Pay")
        employee.cell(6, 2, 1000)

        employee.cell(7, 1, "Allowances")
        employee.cell(7, 2, 200)

        # TOTAL INCOME as a formula (note: this formula references itself, which is wrong,
        # but tests that we don't use it for consolidation)
        employee.cell(8, 1, "TOTAL INCOME")
        employee.cell(8, 2, "=B6+B7+9999")  # Wrong formula that would give wrong total

        employee.cell(9, 1, "Witholding Tax")
        employee.cell(9, 2, 100)

        employee.cell(10, 1, "Pag-ibig")
        employee.cell(10, 2, 50)

        employee.cell(11, 1, "SSS")
        employee.cell(11, 2, 100)

        employee.cell(12, 1, "Philhealth")
        employee.cell(12, 2, 50)

        # TOTAL DEDUCTION as a formula
        employee.cell(13, 1, "TOTAL DEDUCTION")
        employee.cell(13, 2, "=B9+B10+B11+B12+9999")  # Wrong formula

        # NET PAY as a formula
        employee.cell(14, 1, "NET PAY")
        employee.cell(14, 2, "=B8-B13+9999")  # Wrong formula

        employee.cell(15, 1, "Date")
        employee.cell(16, 2, 100)
        employee.cell(17, 2, 200)
        employee.cell(18, 2, 300)

        workbook.save(path)

    def test_formula_backed_line_items_included_in_consolidation(self):
        """1.2: Formula-backed line-item values should be included in consolidated totals.

        When employee line items have formulas (e.g., =1000), the effective numeric
        value should be extracted and included in TOTAL INCOME/TOTAL DEDUCTION/NET PAY.
        """
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "formula_line_items.xlsx")
            self._create_employee_workbook_with_formula_line_items(input_path)

            output_path = self.processor.process(input_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            # Find the rows
            basic_pay_row = None
            allowances_row = None
            total_income_row = None
            withholding_row = None
            total_deduction_row = None
            net_pay_row = None

            for row in range(1, sheet.max_row + 1):
                label = sheet.cell(row, 1).value
                if label == "Basic Pay":
                    basic_pay_row = row
                elif label == "Allowances":
                    allowances_row = row
                elif label == "TOTAL INCOME":
                    total_income_row = row
                elif label == "Witholding Tax":
                    withholding_row = row
                elif label == "TOTAL DEDUCTION":
                    total_deduction_row = row
                elif label == "NET PAY":
                    net_pay_row = row

            # Verify Basic Pay and Allowances were extracted (should be 1000 and 200)
            self.assertIsNotNone(basic_pay_row, "Basic Pay row should exist")
            self.assertIsNotNone(allowances_row, "Allowances row should exist")
            self.assertEqual(
                sheet.cell(basic_pay_row, 2).value,
                1000,
                "Basic Pay formula value should be resolved to 1000",
            )
            self.assertEqual(
                sheet.cell(allowances_row, 2).value,
                200,
                "Allowances formula value should be resolved to 200",
            )

            # Verify TOTAL INCOME is computed from line items (1000 + 200 = 1200)
            self.assertIsNotNone(total_income_row, "TOTAL INCOME row should exist")
            self.assertEqual(
                sheet.cell(total_income_row, 2).value,
                1200,
                "TOTAL INCOME should be computed from line items (1000 + 200 = 1200)",
            )

            # Verify TOTAL DEDUCTION is computed from line items (100 + 50 + 100 + 50 + cash advances)
            # Note: Cash advances ARE included in TOTAL DEDUCTION per existing behavior
            self.assertIsNotNone(
                total_deduction_row, "TOTAL DEDUCTION row should exist"
            )
            self.assertEqual(
                sheet.cell(total_deduction_row, 2).value,
                900,
                "TOTAL DEDUCTION should be computed from line items including cash advances (100+50+100+50+100+200+300=900)",
            )

            # Verify NET PAY is computed (1200 - 900 = 300)
            self.assertIsNotNone(net_pay_row, "NET PAY row should exist")
            self.assertEqual(
                sheet.cell(net_pay_row, 2).value,
                300,
                "NET PAY should be computed from totals (1200 - 900 = 300)",
            )

    def test_employee_total_row_formulas_not_used_for_consolidation(self):
        """1.3: Employee total-row formulas should NOT drive consolidated totals.

        Even if an employee sheet has TOTAL INCOME/TOTAL DEDUCTION/NET PAY as formulas,
        the consolidation should compute totals from the line items, not use the
        formula results directly.
        """
        with tempfile.TemporaryDirectory() as temp_dir:
            input_path = os.path.join(temp_dir, "formula_totals.xlsx")
            self._create_employee_workbook_with_formula_total_rows(input_path)

            output_path = self.processor.process(input_path)
            self.addCleanup(
                lambda: os.path.exists(output_path) and os.remove(output_path)
            )

            workbook = load_workbook(output_path, data_only=True)
            sheet = workbook["PAYROLL CONSOLIDATION"]

            # Find the rows
            total_income_row = None
            total_deduction_row = None
            net_pay_row = None

            for row in range(1, sheet.max_row + 1):
                label = sheet.cell(row, 1).value
                if label == "TOTAL INCOME":
                    total_income_row = row
                elif label == "TOTAL DEDUCTION":
                    total_deduction_row = row
                elif label == "NET PAY":
                    net_pay_row = row

            # Expected values computed from line items:
            # TOTAL INCOME = Basic Pay (1000) + Allowances (200) = 1200
            # TOTAL DEDUCTION = Withholding (100) + Pag-ibig (50) + SSS (100) + Philhealth (50) + cash advances (100+200+300) = 900
            # NET PAY = 1200 - 900 = 300
            #
            # The employee sheet has WRONG formulas that add 9999 to each:
            # TOTAL INCOME formula would give 1200 + 9999 = 11199
            # TOTAL DEDUCTION formula would give 900 + 9999 = 10899
            # NET PAY formula would give 300 + 9999 = 10299
            #
            # We must NOT use these wrong formula values!

            self.assertIsNotNone(total_income_row, "TOTAL INCOME row should exist")
            self.assertEqual(
                sheet.cell(total_income_row, 2).value,
                1200,
                "TOTAL INCOME should be computed from line items, not employee formula (expected 1000+200=1200, not 11199)",
            )

            self.assertIsNotNone(
                total_deduction_row, "TOTAL DEDUCTION row should exist"
            )
            self.assertEqual(
                sheet.cell(total_deduction_row, 2).value,
                900,
                "TOTAL DEDUCTION should be computed from line items, not employee formula (expected 900, not 10899)",
            )

            self.assertIsNotNone(net_pay_row, "NET PAY row should exist")
            self.assertEqual(
                sheet.cell(net_pay_row, 2).value,
                300,
                "NET PAY should be computed from totals, not employee formula (expected 1200-900=300, not 10299)",
            )


if __name__ == "__main__":
    unittest.main()
