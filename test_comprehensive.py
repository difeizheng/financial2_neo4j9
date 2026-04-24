"""
Comprehensive test suite for Financial Knowledge Graph System.
Tests edge cases, error handling, and various Excel structures.
"""
import os
import sys
import time
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

import openpyxl
from openpyxl.styles import Font, PatternFill
from main import FinancialKGSystem
from services.neo4j_service import Neo4jService
from core.formula_parser import FormulaParser, CellRef
from core.concept_aggregator import ConceptAggregator
from core.excel_engine import ExcelCalculationEngine


class TestDataGenerator:
    """Generate various Excel test files."""

    @staticmethod
    def create_complex_formulas_file(path: str):
        """Create file with complex formula patterns."""
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "复杂公式"

        # Various formula types
        data = [
            ("A1", 100),
            ("A2", 200),
            ("A3", "=A1+A2"),  # Simple addition
            ("A4", "=SUM(A1:A3)"),  # Range
            ("A5", "=A1*0.1+A2*0.2"),  # Weighted
            ("B1", "=A1"),  # Simple reference
            ("B2", "=$A$1"),  # Absolute reference
            ("B3", "=A$1"),  # Mixed reference
            ("B4", "=$A1"),  # Mixed reference
        ]

        for cell, value in data:
            ws[cell] = value

        # Cross-sheet references
        ws2 = wb.create_sheet("数据源")
        ws2["C1"] = 500
        ws["C1"] = "=数据源!C1"  # Cross-sheet

        wb.save(path)
        wb.close()
        return path

    @staticmethod
    def create_large_file(path: str, rows: int = 1000, cols: int = 10):
        """Create large file for performance testing."""
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "大数据量"

        # Header
        for c in range(1, cols + 1):
            ws.cell(row=1, column=c, value=f"列{c}")

        # Data
        for r in range(2, rows + 1):
            for c in range(1, cols + 1):
                if c == 1:
                    ws.cell(row=r, column=c, value=f"项目{r}")
                elif c == cols:
                    # Formula in last column
                    start_col = openpyxl.utils.get_column_letter(2)
                    end_col = openpyxl.utils.get_column_letter(cols - 1)
                    ws.cell(row=r, column=c, value=f"=SUM({start_col}{r}:{end_col}{r})")
                else:
                    ws.cell(row=r, column=c, value=r * c)

        wb.save(path)
        wb.close()
        return path

    @staticmethod
    def create_special_characters_file(path: str):
        """Create file with special characters in sheet names and content."""
        wb = openpyxl.Workbook()

        # Sheet with Chinese name
        ws1 = wb.active
        ws1.title = "中文-测试"
        ws1["A1"] = "动态总投资"
        ws1["B1"] = 1000000
        ws1["C1"] = "万元"

        # Sheet with spaces
        ws2 = wb.create_sheet("Sheet With Spaces")
        ws2["A1"] = "Test Value"
        ws2["B1"] = "=中文-测试!B1"  # Reference to Chinese sheet

        # Sheet with parentheses
        ws3 = wb.create_sheet("成本(2024)")
        ws3["A1"] = "成本项目"
        ws3["A2"] = "建设期利息"
        ws3["B2"] = "=中文-测试!B1*0.05"

        wb.save(path)
        wb.close()
        return path

    @staticmethod
    def create_time_series_file(path: str):
        """Create file with time series data."""
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "时间序列"

        # Headers with years
        years = list(range(2020, 2031))
        ws["A1"] = "项目"
        for i, year in enumerate(years, 2):
            ws.cell(row=1, column=i, value=year)

        # Data rows
        items = ["营业收入", "总成本", "利润总额", "所得税", "净利润"]
        for row, item in enumerate(items, 2):
            ws.cell(row=row, column=1, value=item)
            for col, year in enumerate(years, 2):
                if item == "营业收入":
                    value = 100000 + (year - 2020) * 10000
                elif item == "总成本":
                    value = 80000 + (year - 2020) * 5000
                elif item == "利润总额":
                    col_letter = openpyxl.utils.get_column_letter(col)
                    ws.cell(row=row, column=col, value=f"={col_letter}2-{col_letter}3")
                    continue
                elif item == "所得税":
                    col_letter = openpyxl.utils.get_column_letter(col)
                    ws.cell(row=row, column=col, value=f"={col_letter}4*0.25")
                    continue
                else:  # 净利润
                    col_letter = openpyxl.utils.get_column_letter(col)
                    ws.cell(row=row, column=col, value=f"={col_letter}4-{col_letter}5")
                    continue
                ws.cell(row=row, column=col, value=value)

        wb.save(path)
        wb.close()
        return path

    @staticmethod
    def create_circular_reference_file(path: str):
        """Create file with circular references (for error handling test)."""
        wb = openpyxl.Workbook()
        ws = wb.active

        # These will create circular reference in Excel
        ws["A1"] = "=A2"
        ws["A2"] = "=A1"

        wb.save(path)
        wb.close()
        return path

    @staticmethod
    def create_empty_and_merged_cells_file(path: str):
        """Create file with empty cells and merged cells."""
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "合并单元格"

        # Merged header
        ws.merge_cells("A1:D1")
        ws["A1"] = "财务模型汇总表"
        ws["A1"].font = Font(bold=True, size=14)

        # Some empty cells in between data
        ws["A3"] = "项目1"
        ws["B3"] = 100
        ws["A4"] = None  # Empty
        ws["B4"] = None
        ws["A5"] = "项目2"
        ws["B5"] = 200

        # Formula with empty cell reference
        ws["B6"] = "=SUM(B3:B5)"

        wb.save(path)
        wb.close()
        return path


class TestRunner:
    """Run comprehensive tests."""

    def __init__(self):
        self.results = []
        self.temp_files = []

    def run_all_tests(self):
        """Run all test cases."""
        print("=" * 70)
        print("Comprehensive Test Suite")
        print("=" * 70)

        tests = [
            ("Formula Parser - Basic", self.test_formula_parser_basic),
            ("Formula Parser - Complex", self.test_formula_parser_complex),
            ("Formula Parser - Cross-sheet", self.test_formula_parser_cross_sheet),
            ("Concept Aggregator - Heuristics", self.test_concept_aggregator),
            ("Excel Parser - Complex Formulas", self.test_excel_parser_complex),
            ("Excel Parser - Large File", self.test_excel_parser_performance),
            ("Excel Parser - Special Chars", self.test_excel_parser_special_chars),
            ("Excel Parser - Time Series", self.test_excel_parser_time_series),
            ("Excel Parser - Empty Cells", self.test_excel_parser_empty_cells),
            ("Full Pipeline - Small File", self.test_full_pipeline_small),
            ("Full Pipeline - With LLM", self.test_full_pipeline_with_llm),
            ("Consistency Check", self.test_consistency_check),
            ("Error Handling", self.test_error_handling),
        ]

        passed = 0
        failed = 0

        for name, test_func in tests:
            try:
                print(f"\n[TEST] {name}...")
                test_func()
                print(f"  [PASS] {name}")
                self.results.append((name, "PASS", None))
                passed += 1
            except Exception as e:
                print(f"  [FAIL] {name}: {e}")
                self.results.append((name, "FAIL", str(e)))
                failed += 1

        # Summary
        print("\n" + "=" * 70)
        print(f"Test Summary: {passed} passed, {failed} failed, {len(tests)} total")
        print("=" * 70)

        # Cleanup
        self.cleanup()

        return failed == 0

    def test_formula_parser_basic(self):
        """Test basic formula parsing."""
        parser = FormulaParser()

        test_cases = [
            ("=A1+B1", 2),
            ("=SUM(A1:A10)", 0),  # Range counts as 0 individual refs
            ("=A1", 1),
            ("=$A$1", 1),
            ("=$A1+B$2", 2),
        ]

        for formula, expected_refs in test_cases:
            result = parser.parse(formula, "Sheet1")
            assert result.is_valid, f"Formula {formula} should be valid"
            assert len(result.cell_refs) == expected_refs, f"Expected {expected_refs} refs in {formula}"

    def test_formula_parser_complex(self):
        """Test complex formula parsing."""
        parser = FormulaParser()

        # Nested functions
        formula = '=IF(A1>B1,SUM(C1:C10),AVERAGE(D1:D10))'
        result = parser.parse(formula, "Sheet1")
        assert result.is_valid

        # Multiple cell refs
        formula = '=A1+B2+C3+D4+E5'
        result = parser.parse(formula, "Sheet1")
        assert len(result.cell_refs) == 5

    def test_formula_parser_cross_sheet(self):
        """Test cross-sheet formula parsing."""
        parser = FormulaParser()

        test_cases = [
            ("=参数输入表!A1", "参数输入表", "A", 1),
            ("='Sheet Name'!B2", "Sheet Name", "B", 2),
            ("=成本表!$C$10", "成本表", "C", 10),
        ]

        for formula, expected_sheet, expected_col, expected_row in test_cases:
            result = parser.parse(formula, "CurrentSheet")
            assert result.is_valid, f"Formula {formula} should be valid"
            assert len(result.cell_refs) == 1
            ref = result.cell_refs[0]
            assert ref.sheet == expected_sheet
            assert ref.col == expected_col
            assert ref.row == expected_row

    def test_concept_aggregator(self):
        """Test concept aggregation heuristics."""
        from models import Cell, CellType

        aggregator = ConceptAggregator(confidence_threshold=0.8)

        # Create mock cells for a concept row
        cells = [
            Cell(id="test_1_A", sheet="Test", row=1, col="A", value="动态总投资", type=CellType.LABEL),
            Cell(id="test_1_B", sheet="Test", row=1, col="B", value=973381.77, type=CellType.VALUE),
            Cell(id="test_1_C", sheet="Test", row=1, col="C", value="万元", type=CellType.UNIT),
            Cell(id="test_1_D", sheet="Test", row=1, col="D", value=100.0, type=CellType.TIME_VALUE, time_period="2023"),
            Cell(id="test_1_E", sheet="Test", row=1, col="E", value=150.0, type=CellType.TIME_VALUE, time_period="2024"),
        ]

        concepts = aggregator.aggregate(cells, "test_model")
        assert len(concepts) > 0, "Should extract at least one concept"

        # Check if the main concept was extracted
        main_concept = next((c for c in concepts if c.name == "动态总投资"), None)
        if main_concept:
            assert main_concept.unit == "万元"
            assert main_concept.total_value == 973381.77

    def test_excel_parser_complex(self):
        """Test parsing complex formulas."""
        path = TestDataGenerator.create_complex_formulas_file("test_complex.xlsx")
        self.temp_files.append(path)

        from core.excel_parser import ExcelParser
        parser = ExcelParser()

        cells = parser.parse_file(path, model_id="test")
        assert len(cells) > 0

        # Check formula cells were parsed
        formula_cells = [c for c in cells if c.formula_raw]
        assert len(formula_cells) > 0, "Should have formula cells"

    def test_excel_parser_performance(self):
        """Test parsing large files."""
        path = TestDataGenerator.create_large_file("test_large.xlsx", rows=500, cols=10)
        self.temp_files.append(path)

        from core.excel_parser import ExcelParser
        parser = ExcelParser()

        start = time.time()
        cells = parser.parse_file(path, model_id="test")
        duration = time.time() - start

        print(f"\n  Parsed {len(cells)} cells in {duration:.2f}s")
        assert len(cells) > 0
        assert duration < 30, f"Parsing took too long: {duration}s"

    def test_excel_parser_special_chars(self):
        """Test parsing files with special characters."""
        path = TestDataGenerator.create_special_characters_file("test_special.xlsx")
        self.temp_files.append(path)

        from core.excel_parser import ExcelParser
        parser = ExcelParser()

        cells = parser.parse_file(path, model_id="test")
        assert len(cells) > 0

        # Check Chinese content
        chinese_cells = [c for c in cells if "动态总投资" in str(c.value)]
        assert len(chinese_cells) > 0, "Should parse Chinese content"

    def test_excel_parser_time_series(self):
        """Test parsing time series data."""
        path = TestDataGenerator.create_time_series_file("test_time_series.xlsx")
        self.temp_files.append(path)

        from core.excel_parser import ExcelParser
        parser = ExcelParser()

        cells = parser.parse_file(path, model_id="test")

        # Check time value detection
        time_values = [c for c in cells if c.type.value == "time_value"]
        print(f"\n  Found {len(time_values)} time value cells")
        assert len(time_values) > 0, "Should detect time values"

    def test_excel_parser_empty_cells(self):
        """Test parsing files with empty and merged cells."""
        path = TestDataGenerator.create_empty_and_merged_cells_file("test_empty.xlsx")
        self.temp_files.append(path)

        from core.excel_parser import ExcelParser
        parser = ExcelParser()

        cells = parser.parse_file(path, model_id="test")
        assert len(cells) > 0

        # Check merged cell header
        header_cells = [c for c in cells if "财务模型" in str(c.value)]
        print(f"\n  Found {len(header_cells)} header cells")

    def test_full_pipeline_small(self):
        """Test full pipeline with small file."""
        path = TestDataGenerator.create_complex_formulas_file("test_pipeline.xlsx")
        self.temp_files.append(path)

        system = FinancialKGSystem()
        try:
            system.connect()
            model = system.process_excel(path, model_name="Pipeline Test", extract_concepts=True)
            assert model.cell_count > 0
            print(f"\n  Processed: {model.cell_count} cells, {model.concept_count} concepts")
        finally:
            system.close()
            # Clean up model from Neo4j
            try:
                system = FinancialKGSystem()
                system.connect()
                system.delete_model(model.id)
                system.close()
            except:
                pass

    def test_full_pipeline_with_llm(self):
        """Test full pipeline with LLM validation."""
        from services.llm_service import get_llm_service

        llm = get_llm_service()
        if not llm.is_available():
            print("\n  [SKIP] LLM not available")
            return

        path = TestDataGenerator.create_special_characters_file("test_llm.xlsx")
        self.temp_files.append(path)

        system = FinancialKGSystem()
        try:
            system.connect()
            model = system.process_excel(
                path,
                model_name="LLM Test",
                extract_concepts=True,
                use_llm=True
            )
            assert model.cell_count > 0
            print(f"\n  Processed with LLM: {model.cell_count} cells")
        finally:
            system.close()

    def test_consistency_check(self):
        """Test consistency checker."""
        path = TestDataGenerator.create_complex_formulas_file("test_consistency.xlsx")
        self.temp_files.append(path)

        system = FinancialKGSystem()
        try:
            system.connect()
            model = system.process_excel(path, model_name="Consistency Test")

            # Check consistency
            report = system.check_consistency(path, model.id, sample_size=20)
            print(f"\n  Consistency: {report.consistency_percentage:.1f}%")
            assert report.consistency_percentage > 80, f"Consistency too low: {report.consistency_percentage}%"
        finally:
            system.close()

    def test_error_handling(self):
        """Test error handling for invalid inputs."""
        system = FinancialKGSystem()

        # Test non-existent file
        try:
            system.process_excel("non_existent_file.xlsx")
            assert False, "Should raise FileNotFoundError"
        except FileNotFoundError:
            pass

        # Test invalid cell ID format
        try:
            system.modify_parameter("test.xlsx", "model_id", "invalid_cell_id", 100)
        except Exception as e:
            # Expected to fail with invalid cell format
            pass

        print("\n  Error handling working correctly")

    def cleanup(self):
        """Clean up temporary files."""
        for path in self.temp_files:
            if os.path.exists(path):
                os.remove(path)
        print(f"\nCleaned up {len(self.temp_files)} temporary files")


def run_real_file_test(file_path: str):
    """Run test with user's real Excel file."""
    print("=" * 70)
    print(f"Real File Test: {file_path}")
    print("=" * 70)

    if not os.path.exists(file_path):
        print(f"[ERROR] File not found: {file_path}")
        return False

    system = FinancialKGSystem()
    try:
        system.connect()
        print("[OK] Connected to Neo4j")

        # Process file
        start = time.time()
        model = system.process_excel(
            file_path,
            model_name=f"Real Test - {Path(file_path).stem}",
            extract_concepts=True,
            use_llm=False  # Can enable if LLM is configured
        )
        duration = time.time() - start

        print(f"\n[OK] Processed in {duration:.2f}s")
        print(f"  Model ID: {model.id}")
        print(f"  Cells: {model.cell_count}")
        print(f"  Concepts: {model.concept_count}")

        # Get statistics
        stats = system.get_model_statistics(model.id)
        print(f"\n[Statistics]")
        print(f"  Total cells in graph: {stats.get('total_cells', 0)}")
        print(f"  Total concepts: {stats.get('total_concepts', 0)}")
        print(f"  Total dependencies: {stats.get('total_dependencies', 0)}")

        # Sample queries
        print(f"\n[Sample Queries]")

        # Find formulas
        formulas = system.neo4j.query_graph(
            "MATCH (c:Cell {model_id: $model_id}) WHERE c.formula_raw IS NOT NULL RETURN count(c) as count",
            {"model_id": model.id}
        )
        if formulas:
            print(f"  Cells with formulas: {formulas[0]['count']}")

        # Find concepts by category
        categories = system.neo4j.query_graph(
            "MATCH (c:Concept {model_id: $model_id}) RETURN c.category as cat, count(c) as count ORDER BY count DESC",
            {"model_id": model.id}
        )
        if categories:
            print(f"  Concepts by category:")
            for cat in categories[:5]:
                print(f"    - {cat['cat']}: {cat['count']}")

        return True

    except Exception as e:
        print(f"[ERROR] {e}")
        import traceback
        traceback.print_exc()
        return False

    finally:
        system.close()


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Comprehensive test suite")
    parser.add_argument("--real-file", help="Path to real Excel file for testing")
    parser.add_argument("--quick", action="store_true", help="Run quick tests only")

    args = parser.parse_args()

    if args.real_file:
        # Test with real file
        run_real_file_test(args.real_file)
    else:
        # Run test suite
        runner = TestRunner()
        success = runner.run_all_tests()
        sys.exit(0 if success else 1)
