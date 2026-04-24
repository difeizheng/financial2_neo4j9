"""
Test Suite for Financial Knowledge Graph System.
Tests formula parsing, Excel operations, and core functionality.
"""
import unittest
from pathlib import Path
import tempfile
import os

# Add parent directory to path
import sys
sys.path.insert(0, str(Path(__file__).parent.parent))

from core.formula_parser import FormulaParser, parse_formula
from core.excel_parser import ExcelParser
from models import Cell, CellRef, ParsedFormula, CellType


class TestFormulaParser(unittest.TestCase):
    """Test formula parser with all reference types."""

    def setUp(self):
        self.parser = FormulaParser()

    def test_absolute_full_reference(self):
        """Test $I$250 style reference."""
        result = self.parser.parse("=$I$250", "Sheet1")

        self.assertTrue(result.is_valid)
        self.assertEqual(len(result.cell_refs), 1)

        ref = result.cell_refs[0]
        self.assertEqual(ref.sheet, "Sheet1")
        self.assertEqual(ref.col, "I")
        self.assertEqual(ref.row, 250)
        self.assertTrue(ref.absolute_col)
        self.assertTrue(ref.absolute_row)
        self.assertEqual(ref.address, "Sheet1!$I$250")

    def test_absolute_column_reference(self):
        """Test $I250 style reference (absolute column)."""
        result = self.parser.parse("=$I250", "Sheet1")

        self.assertTrue(result.is_valid)
        self.assertEqual(len(result.cell_refs), 1)

        ref = result.cell_refs[0]
        self.assertEqual(ref.col, "I")
        self.assertEqual(ref.row, 250)
        self.assertTrue(ref.absolute_col)
        self.assertFalse(ref.absolute_row)

    def test_absolute_row_reference(self):
        """Test I$250 style reference (absolute row)."""
        result = self.parser.parse("=I$250", "Sheet1")

        self.assertTrue(result.is_valid)
        self.assertEqual(len(result.cell_refs), 1)

        ref = result.cell_refs[0]
        self.assertEqual(ref.col, "I")
        self.assertEqual(ref.row, 250)
        self.assertFalse(ref.absolute_col)
        self.assertTrue(ref.absolute_row)

    def test_relative_reference(self):
        """Test I250 style reference (relative)."""
        result = self.parser.parse("=I250", "Sheet1")

        self.assertTrue(result.is_valid)
        ref = result.cell_refs[0]
        self.assertEqual(ref.col, "I")
        self.assertEqual(ref.row, 250)
        self.assertFalse(ref.absolute_col)
        self.assertFalse(ref.absolute_row)

    def test_cross_sheet_reference(self):
        """Test 参数输入表!$I$250 style reference."""
        result = self.parser.parse("=参数输入表!$I$250", "Sheet1")

        self.assertTrue(result.is_valid)
        self.assertEqual(len(result.cell_refs), 1)

        ref = result.cell_refs[0]
        self.assertEqual(ref.sheet, "参数输入表")
        self.assertEqual(ref.col, "I")
        self.assertEqual(ref.row, 250)

    def test_quoted_sheet_name(self):
        """Test 'Sheet Name'!A1 style reference."""
        result = self.parser.parse("='Sheet Name'!A1", "Sheet1")

        self.assertTrue(result.is_valid)
        ref = result.cell_refs[0]
        self.assertEqual(ref.sheet, "Sheet Name")
        self.assertEqual(ref.col, "A")
        self.assertEqual(ref.row, 1)

    def test_range_reference(self):
        """Test range reference like A1:B10."""
        # Note: Currently parser extracts individual cells from ranges
        result = self.parser.parse("=SUM(A1:B2)", "Sheet1")

        self.assertTrue(result.is_valid)
        # Should extract range start/end
        self.assertTrue(len(result.cell_refs) > 0)

    def test_multiple_references(self):
        """Test formula with multiple references."""
        result = self.parser.parse("=D8+D9+D35", "表1")

        self.assertTrue(result.is_valid)
        self.assertEqual(len(result.cell_refs), 3)

        refs = result.cell_refs
        self.assertEqual(refs[0].col, "D")
        self.assertEqual(refs[0].row, 8)
        self.assertEqual(refs[1].col, "D")
        self.assertEqual(refs[1].row, 9)
        self.assertEqual(refs[2].col, "D")
        self.assertEqual(refs[2].row, 35)

    def test_function_extraction(self):
        """Test function name extraction."""
        result = self.parser.parse("=SUM(A1:A10)", "Sheet1")
        self.assertIn("SUM", result.functions)

        result = self.parser.parse("=IF(A1>0, B1, C1)", "Sheet1")
        self.assertIn("IF", result.functions)

        result = self.parser.parse("=VLOOKUP(A1, 表1!A:B, 2, FALSE)", "Sheet1")
        self.assertIn("VLOOKUP", result.functions)

    def test_complex_formula(self):
        """Test complex financial formula."""
        formula = "=SUM($I$250:$I$260)+$J$250*参数输入表!D4"
        result = self.parser.parse(formula, "Sheet1")

        self.assertTrue(result.is_valid)
        self.assertTrue(len(result.cell_refs) > 0)
        self.assertIn("SUM", result.functions)

    def test_invalid_formula(self):
        """Test invalid formula handling."""
        result = self.parser.parse("not a formula", "Sheet1")
        self.assertFalse(result.is_valid)

    def test_parse_single_ref(self):
        """Test parsing single reference string."""
        ref = self.parser.parse_single_ref("$I$250", "Sheet1")

        self.assertIsNotNone(ref)
        self.assertEqual(ref.col, "I")
        self.assertEqual(ref.row, 250)

        ref = self.parser.parse_single_ref("参数输入表!$B$10", "Sheet1")
        self.assertEqual(ref.sheet, "参数输入表")


class TestCellRef(unittest.TestCase):
    """Test CellRef model."""

    def test_cell_id_generation(self):
        """Test cell ID generation."""
        ref = CellRef(sheet="Sheet1", col="A", row=1,
                     absolute_col=False, absolute_row=False)
        self.assertEqual(ref.cell_id, "Sheet1_1_A")

        ref = CellRef(sheet="参数输入表", col="D", row=4,
                     absolute_col=False, absolute_row=False)
        self.assertEqual(ref.cell_id, "参数输入表_4_D")

    def test_address_formatting(self):
        """Test address formatting."""
        ref = CellRef(sheet="Sheet1", col="A", row=1,
                     absolute_col=True, absolute_row=True)
        self.assertEqual(ref.address, "Sheet1!$A$1")

        ref = CellRef(sheet="Sheet1", col="B", row=10,
                     absolute_col=False, absolute_row=True)
        self.assertEqual(ref.address, "Sheet1!B$10")


class TestExcelParser(unittest.TestCase):
    """Test Excel parsing functionality."""

    def setUp(self):
        self.parser = ExcelParser()

    def test_create_temp_excel(self):
        """Create temporary Excel file for testing."""
        import openpyxl

        # Create temp file
        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "测试表"

            # Write test data
            ws['A1'] = "类别"
            ws['B1'] = "参数"
            ws['A2'] = "工程计划"
            ws['B2'] = "建设期"
            ws['C2'] = 5  # 5 years
            ws['D2'] = "年"

            ws['A3'] = "动态总投资"
            ws['B3'] = 973381.77
            ws['C3'] = "万元"

            # Add formula
            ws['B4'] = "=B3*0.1"

            wb.save(path)
            wb.close()

            # Parse
            cells = self.parser.parse_file(path)

            self.assertTrue(len(cells) > 0)

            # Check cell creation
            cell_values = {c.value: c for c in cells if c.value}

            self.assertIn("类别", cell_values)
            self.assertIn("工程计划", cell_values)
            self.assertIn("建设期", cell_values)

            # Check formula extraction
            formula_cells = [c for c in cells if c.formula_raw]
            self.assertEqual(len(formula_cells), 1)
            self.assertEqual(formula_cells[0].formula_raw, "=B3*0.1")

        finally:
            os.unlink(path)

    def test_header_detection(self):
        """Test header row detection."""
        import openpyxl

        fd, path = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)

        try:
            wb = openpyxl.Workbook()
            ws = wb.active

            # Header with years
            ws['A1'] = "项目"
            ws['B1'] = "单位"
            ws['C1'] = 2023
            ws['D1'] = 2024
            ws['E1'] = 2025

            # Data row
            ws['A2'] = "投资"
            ws['B2'] = "万元"
            ws['C2'] = 100.5
            ws['D2'] = 150.3
            ws['E2'] = 200.0

            wb.save(path)
            wb.close()

            cells = self.parser.parse_file(path)

            # Find time value cells
            time_values = [c for c in cells if c.type == CellType.TIME_VALUE]
            self.assertEqual(len(time_values), 3)

            # Check time periods
            periods = {c.time_period for c in time_values}
            self.assertEqual(periods, {'2023', '2024', '2025'})

        finally:
            os.unlink(path)


class TestCellModel(unittest.TestCase):
    """Test Cell data model."""

    def test_cell_creation(self):
        """Test cell creation from dict."""
        data = {
            "id": "参数输入表_4_D",
            "value": "建设期",
            "sheet": "参数输入表",
            "is_head": False,
            "row": 4,
            "col": "D",
            "row_category": "工程计划"
        }

        cell = Cell(**data)
        self.assertEqual(cell.id, "参数输入表_4_D")
        self.assertEqual(cell.value, "建设期")
        self.assertEqual(cell.sheet, "参数输入表")

    def test_address_property(self):
        """Test address property."""
        cell = Cell(
            id="Sheet1_1_A",
            sheet="Sheet1",
            row=1,
            col="A",
            value="Test"
        )
        self.assertEqual(cell.address, "Sheet1!A1")

    def test_neo4j_conversion(self):
        """Test Neo4j dict conversion."""
        cell = Cell(
            id="Sheet1_1_A",
            sheet="Sheet1",
            row=1,
            col="A",
            value="Test",
            type=CellType.LABEL
        )

        neo4j_dict = cell.to_neo4j_dict()
        self.assertEqual(neo4j_dict['type'], 'label')


class TestIntegration(unittest.TestCase):
    """Integration tests."""

    def test_parse_to_cell_refs(self):
        """Test full parse and cell ref extraction."""
        parser = FormulaParser()

        # Parse formula with multiple refs
        result = parser.parse("=D8+D9+参数输入表!$I$250", "表1")

        # Should have 3 refs
        self.assertEqual(len(result.cell_refs), 3)

        # Check specific refs
        refs = {r.address: r for r in result.cell_refs}
        self.assertIn("表1!D8", refs)
        self.assertIn("表1!D9", refs)
        self.assertIn("参数输入表!$I$250", refs)


def run_tests():
    """Run all tests."""
    loader = unittest.TestLoader()
    suite = unittest.TestSuite()

    # Add test classes
    suite.addTests(loader.loadTestsFromTestCase(TestFormulaParser))
    suite.addTests(loader.loadTestsFromTestCase(TestCellRef))
    suite.addTests(loader.loadTestsFromTestCase(TestExcelParser))
    suite.addTests(loader.loadTestsFromTestCase(TestCellModel))
    suite.addTests(loader.loadTestsFromTestCase(TestIntegration))

    # Run
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)

    return result.wasSuccessful()


if __name__ == "__main__":
    success = run_tests()
    sys.exit(0 if success else 1)
