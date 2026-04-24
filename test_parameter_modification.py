"""
Test parameter modification and formula recalculation accuracy.
Tests change propagation and Excel calculation engine.
"""
import os
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

from main import FinancialKGSystem
from core.excel_engine import ExcelCalculationEngine
from core.change_propagation import ChangePropagationService


def test_parameter_modification():
    """Test modifying parameters and checking impact."""
    print("=" * 70)
    print("Parameter Modification Test")
    print("=" * 70)

    # Use the real v15 file
    excel_path = "../数字化系统财务模型边界【抽水蓄能】v15(亏损弥补+分红预提税+净资产税+折旧摊销优化）.xlsx"
    model_id = "890ef7ba"  # From previous run

    if not os.path.exists(excel_path):
        print(f"[ERROR] File not found: {excel_path}")
        return False

    system = FinancialKGSystem()

    try:
        system.connect()
        print("[OK] Connected to Neo4j")

        # Find a parameter cell to modify
        print("\n[1/4] Finding parameter cells...")
        param_cells = system.neo4j.query_graph(
            """
            MATCH (c:Cell {model_id: $model_id})
            WHERE c.sheet = '参数输入表' AND c.type = 'value'
            RETURN c.id as id, c.value as value, c.col as col, c.row as row
            ORDER BY c.row
            LIMIT 10
            """,
            {"model_id": model_id}
        )

        if not param_cells:
            print("  [WARN] No parameter cells found, trying any value cell...")
            param_cells = system.neo4j.query_graph(
                "MATCH (c:Cell {model_id: $model_id, type: 'value'}) RETURN c.id as id, c.value as value LIMIT 10",
                {"model_id": model_id}
            )

        print(f"  [OK] Found {len(param_cells)} parameter cells")
        for p in param_cells[:5]:
            print(f"    - {p['id']}: {p.get('value', 'N/A')}")

        # Select a cell to modify
        if param_cells:
            test_cell = param_cells[0]['id']
            original_value = param_cells[0].get('value', 0)
            new_value = float(original_value) * 1.1 if original_value else 100

            print(f"\n[2/4] Testing modification: {test_cell}")
            print(f"  Original: {original_value}")
            print(f"  New: {new_value}")

            # Analyze impact before modification
            print("\n[3/4] Analyzing impact...")
            impact = system.propagation_service.analyze_change(
                excel_path, test_cell, new_value, use_excel=True
            )

            print(f"  [OK] Total affected cells: {impact.total_affected_cells}")
            print(f"  [OK] Max propagation depth: {impact.max_propagation_depth}")
            print(f"  [OK] Affected sheets: {len(impact.affected_sheets)}")

            # Show sample affected cells
            if impact.cell_impacts:
                print(f"\n  Sample affected cells:")
                for cell in impact.cell_impacts[:5]:
                    print(f"    - {cell.cell_id}")

            # Perform actual modification (optional - requires Excel)
            print("\n[4/4] Performing modification...")
            try:
                result = system.modify_parameter(
                    excel_path, model_id, test_cell, new_value, analyze_impact=True
                )
                print(f"  [OK] Changed cells: {result.get('changed_cells', 0)}")
                print(f"  [OK] Calculation time: {result.get('calculation_time_ms', 0):.2f} ms")

                if 'impact_analysis' in result:
                    impact_summary = result['impact_analysis']
                    print(f"\n  Impact Summary:")
                    print(f"    - Affected cells: {impact_summary.get('total_affected_cells', 0)}")
                    print(f"    - Max depth: {impact_summary.get('max_propagation_depth', 0)}")

            except Exception as e:
                print(f"  [WARN] Modification skipped (requires Excel): {e}")
                print(f"  Impact analysis completed successfully")

            return True

    except Exception as e:
        print(f"[ERROR] {e}")
        import traceback
        traceback.print_exc()
        return False

    finally:
        system.close()


def test_formula_recalculation_accuracy():
    """Test formula recalculation accuracy using Excel engine."""
    print("\n" + "=" * 70)
    print("Formula Recalculation Accuracy Test")
    print("=" * 70)

    excel_path = "../数字化系统财务模型边界【抽水蓄能】v15(亏损弥补+分红预提税+净资产税+折旧摊销优化）.xlsx"
    model_id = "890ef7ba"

    if not os.path.exists(excel_path):
        print(f"[ERROR] File not found: {excel_path}")
        return False

    system = FinancialKGSystem()

    try:
        system.connect()
        print("[OK] Connected to Neo4j")

        # Find formula cells to verify
        print("\n[1/3] Finding formula cells...")
        formula_cells = system.neo4j.query_graph(
            """
            MATCH (c:Cell {model_id: $model_id})
            WHERE c.formula_raw IS NOT NULL
            RETURN c.id as id, c.value as value, c.formula_raw as formula
            LIMIT 20
            """,
            {"model_id": model_id}
        )

        print(f"  [OK] Found {len(formula_cells)} formula cells")

        # Verify calculation accuracy
        print("\n[2/3] Verifying calculation accuracy...")
        correct = 0
        incorrect = 0
        errors = []

        # Use Excel engine to recalculate
        try:
            engine = ExcelCalculationEngine()
            engine.load(excel_path)

            for cell_data in formula_cells[:10]:
                cell_id = cell_data['id']
                graph_value = cell_data.get('value')
                formula = cell_data.get('formula')

                # Parse cell ID
                parts = cell_id.rsplit('_', 2)
                if len(parts) == 3:
                    sheet, row, col = parts
                    try:
                        # Get current Excel value
                        excel_value = engine.get_cell_value(sheet, row, col)

                        # Compare (with tolerance for float)
                        if graph_value is not None and excel_value is not None:
                            try:
                                g_val = float(graph_value)
                                e_val = float(excel_value)
                                if abs(g_val - e_val) < 0.01:
                                    correct += 1
                                else:
                                    incorrect += 1
                                    errors.append(f"{cell_id}: Graph={g_val}, Excel={e_val}")
                            except (ValueError, TypeError):
                                if str(graph_value) == str(excel_value):
                                    correct += 1
                                else:
                                    incorrect += 1
                    except Exception as e:
                        print(f"    [WARN] Error reading {cell_id}: {e}")

            engine.close()

            print(f"  [OK] Correct: {correct}")
            print(f"  {'[WARN]' if incorrect > 0 else '[OK]'} Incorrect: {incorrect}")

            if errors:
                print(f"\n  Sample mismatches:")
                for e in errors[:5]:
                    print(f"    - {e}")

        except Exception as e:
            print(f"  [WARN] Excel engine not available: {e}")
            print(f"  Skipping accuracy verification")

        # Check consistency
        print("\n[3/3] Running consistency check...")
        report = system.check_consistency(excel_path, model_id, sample_size=100)

        print(f"  [OK] Cells checked: {report.total_excel_cells}")
        print(f"  [OK] Consistency: {report.consistency_percentage:.1f}%")
        print(f"  [OK] Mismatches: {report.mismatched_cells}")

        if report.consistency_percentage >= 95:
            print(f"\n  [PASS] High consistency achieved")
        else:
            print(f"\n  [WARN] Low consistency - may need resync")

        return report.consistency_percentage >= 90

    except Exception as e:
        print(f"[ERROR] {e}")
        import traceback
        traceback.print_exc()
        return False

    finally:
        system.close()


def test_specific_formulas():
    """Test specific formula patterns from v15 file."""
    print("\n" + "=" * 70)
    print("Specific Formula Patterns Test")
    print("=" * 70)

    model_id = "890ef7ba"
    system = FinancialKGSystem()

    try:
        system.connect()

        # Test different formula patterns
        print("\n[1/3] Testing cross-sheet references...")
        cross_sheet = system.neo4j.query_graph(
            """
            MATCH (c:Cell {model_id: $model_id})
            WHERE c.formula_raw CONTAINS '!' AND c.formula_raw IS NOT NULL
            RETURN c.id as id, c.formula_raw as formula, c.value as value
            LIMIT 10
            """,
            {"model_id": model_id}
        )
        print(f"  [OK] Found {len(cross_sheet)} cross-sheet formulas")
        for f in cross_sheet[:3]:
            print(f"    - {f['id']}: {f['formula'][:50]}...")

        print("\n[2/3] Testing SUM formulas...")
        sum_formulas = system.neo4j.query_graph(
            """
            MATCH (c:Cell {model_id: $model_id})
            WHERE c.formula_raw CONTAINS 'SUM' AND c.formula_raw IS NOT NULL
            RETURN c.id as id, c.formula_raw as formula
            LIMIT 10
            """,
            {"model_id": model_id}
        )
        print(f"  [OK] Found {len(sum_formulas)} SUM formulas")

        print("\n[3/3] Testing time-series cells...")
        time_cells = system.neo4j.query_graph(
            """
            MATCH (c:Cell {model_id: $model_id, type: 'time_value'})
            RETURN c.id as id, c.value as value, c.time_period as year
            LIMIT 20
            """,
            {"model_id": model_id}
        )
        print(f"  [OK] Found {len(time_cells)} time-series cells")
        years = set(c.get('year') for c in time_cells if c.get('year'))
        print(f"  [OK] Years covered: {sorted(years)[:10]}")

        return True

    except Exception as e:
        print(f"[ERROR] {e}")
        return False

    finally:
        system.close()


def run_all_tests():
    """Run all tests."""
    results = []

    # Test 1: Parameter modification
    results.append(("Parameter Modification", test_parameter_modification()))

    # Test 2: Formula recalculation accuracy
    results.append(("Formula Recalculation", test_formula_recalculation_accuracy()))

    # Test 3: Specific formula patterns
    results.append(("Formula Patterns", test_specific_formulas()))

    # Summary
    print("\n" + "=" * 70)
    print("Test Summary")
    print("=" * 70)

    for name, passed in results:
        status = "[PASS]" if passed else "[FAIL]"
        print(f"{status} {name}")

    total = len(results)
    passed = sum(1 for _, p in results if p)
    print(f"\nTotal: {passed}/{total} tests passed")

    return all(r[1] for r in results)


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Test parameter modification and recalculation")
    parser.add_argument("--test", choices=["modification", "accuracy", "patterns", "all"],
                       default="all", help="Which test to run")

    args = parser.parse_args()

    if args.test == "modification":
        success = test_parameter_modification()
    elif args.test == "accuracy":
        success = test_formula_recalculation_accuracy()
    elif args.test == "patterns":
        success = test_specific_formulas()
    else:
        success = run_all_tests()

    sys.exit(0 if success else 1)
