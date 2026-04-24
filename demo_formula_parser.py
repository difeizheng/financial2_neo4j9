"""
Demo script to test formula parser with all Excel reference types.
"""
from core.formula_parser import FormulaParser, parse_formula


def test_formula_parser():
    """Test all Excel formula reference types."""
    parser = FormulaParser()

    test_cases = [
        # Local references - all types
        ("=$I$250", "Sheet1", "Absolute full reference ($I$250)"),
        ("=$I250", "Sheet1", "Absolute column, relative row ($I250)"),
        ("=I$250", "Sheet1", "Relative column, absolute row (I$250)"),
        ("=I250", "Sheet1", "Full relative reference (I250)"),

        # Cross-sheet references
        ("=参数输入表!$I$250", "Sheet1", "Cross-sheet absolute reference"),
        ("='Sheet Name'!A1", "Sheet1", "Quoted sheet name with space"),
        ("=表1!B4", "Sheet1", "Chinese sheet name"),

        # Range references
        ("=SUM($I$250:$I$260)", "Sheet1", "Cross-sheet range"),
        ("=A1:B10", "Sheet1", "Local range reference"),
        ("=SUM($A$1:$Z$100)", "Sheet1", "Large range with absolute refs"),

        # Mixed formulas
        ("=D8+D9+D35", "表1", "Multiple local refs"),
        ("=SUM(参数输入表!B4:B10) * 2", "Sheet1", "Cross-sheet function with range"),
        ("=IF(A1>0, 表1!B1, 表1!C1)", "Sheet1", "Conditional with cross-sheet refs"),

        # Complex financial formulas
        ("=SUM($I$250:$I$260)+$J$250", "资金表", "Range + single cell"),
        ("=利润表!C15*0.25+参数输入表!D20", "Sheet1", "Multiple cross-sheet refs"),
    ]

    print("=" * 80)
    print("Excel Formula Parser Test - All Reference Types")
    print("=" * 80)

    all_passed = True
    for formula, sheet, description in test_cases:
        print(f"\nTest: {description}")
        print(f"Formula: {formula}")
        print(f"Context Sheet: {sheet}")

        result = parser.parse(formula, sheet)

        if result.is_valid:
            print(f"✓ Valid")
            print(f"  References found: {len(result.cell_refs)}")
            for ref in result.cell_refs:
                print(f"    - {ref.address} (sheet={ref.sheet}, col={ref.col}, row={ref.row}, "
                      f"abs_col={ref.absolute_col}, abs_row={ref.absolute_row})")
            if result.functions:
                print(f"  Functions: {result.functions}")
        else:
            print(f"✗ Invalid: {result.error_message}")
            all_passed = False

    print("\n" + "=" * 80)
    if all_passed:
        print("All tests PASSED ✓")
    else:
        print("Some tests FAILED ✗")
    print("=" * 80)


if __name__ == "__main__":
    test_formula_parser()
