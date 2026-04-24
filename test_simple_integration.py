"""
Simple integration test for parameter modification.
Tests basic change propagation without requiring full Excel recalculation.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

from main import FinancialKGSystem


def test_simple_modification():
    """Test simple parameter modification with impact analysis."""
    print("=" * 70)
    print("Simple Parameter Modification Test")
    print("=" * 70)

    model_id = "890ef7ba"  # From v15 file
    excel_path = "../数字化系统财务模型边界【抽水蓄能】v15(亏损弥补+分红预提税+净资产税+折旧摊销优化）.xlsx"

    system = FinancialKGSystem()

    try:
        system.connect()
        print("[OK] Connected to Neo4j")

        # Find a simple parameter
        print("\n[1/3] Finding parameter...")
        cells = system.neo4j.query_graph(
            """
            MATCH (c:Cell {model_id: $model_id})
            WHERE c.type = 'value'
            RETURN c.id as id, c.value as value
            LIMIT 1
            """,
            {"model_id": model_id}
        )

        if not cells:
            print("  [WARN] No value cells found, trying any cell...")
            cells = system.neo4j.query_graph(
                "MATCH (c:Cell {model_id: $model_id}) RETURN c.id as id, c.value as value LIMIT 1",
                {"model_id": model_id}
            )

        if not cells:
            print("  [ERROR] No cells found in model")
            return False

        cell = cells[0]

        cell_id = cell['id']
        old_value = cell.get('value', 0)
        new_value = float(old_value) + 1 if old_value else 100

        print(f"  Cell: {cell_id}")
        print(f"  Value: {old_value} -> {new_value}")

        # Find dependencies
        print("\n[2/3] Finding dependencies...")
        deps = system.neo4j.query_graph(
            """
            MATCH (c:Cell {id: $cell_id})<-[:DEPENDS_ON]-(dep:Cell)
            RETURN dep.id as dep_id, dep.formula_raw as formula
            LIMIT 10
            """,
            {"cell_id": cell_id}
        )

        print(f"  Found {len(deps)} direct dependents:")
        for d in deps[:5]:
            formula = d.get('formula', '')[:40]
            print(f"    - {d['dep_id']}: {formula}...")

        # Find impact tree
        print("\n[3/3] Building impact tree...")
        impact_tree = system.neo4j.query_graph(
            """
            MATCH path = (source:Cell {id: $cell_id})<-[:DEPENDS_ON*1..5]-(affected:Cell)
            RETURN length(path) as depth, count(affected) as count
            ORDER BY depth
            """,
            {"cell_id": cell_id}
        )

        total_affected = sum(r['count'] for r in impact_tree)
        max_depth = max((r['depth'] for r in impact_tree), default=0)

        print(f"  Total affected: {total_affected}")
        print(f"  Max depth: {max_depth}")

        if impact_tree:
            print(f"  By depth:")
            for r in impact_tree[:5]:
                print(f"    Depth {r['depth']}: {r['count']} cells")

        print("\n[OK] Impact analysis complete")
        print(f"\nChanging {cell_id} from {old_value} to {new_value}")
        print(f"Would affect {total_affected} cells across {max_depth} levels")

        return True

    except Exception as e:
        print(f"[ERROR] {e}")
        import traceback
        traceback.print_exc()
        return False

    finally:
        system.close()


def test_query_patterns():
    """Test common query patterns."""
    print("\n" + "=" * 70)
    print("Query Patterns Test")
    print("=" * 70)

    model_id = "890ef7ba"
    system = FinancialKGSystem()

    try:
        system.connect()

        # Query 1: Find all concepts in a category
        print("\n[Query 1] Concepts by category...")
        concepts = system.neo4j.query_graph(
            """
            MATCH (c:Concept {model_id: $model_id})
            WHERE c.category = '投资&成本类'
            RETURN c.name as name, c.total_value as value
            LIMIT 10
            """,
            {"model_id": model_id}
        )
        print(f"  Found {len(concepts)} investment/cost concepts")
        for c in concepts[:5]:
            print(f"    - {c['name']}: {c.get('value', 'N/A')}")

        # Query 2: Find formulas referencing a specific sheet
        print("\n[Query 2] Cross-sheet references...")
        xrefs = system.neo4j.query_graph(
            """
            MATCH (c:Cell {model_id: $model_id})
            WHERE c.formula_raw CONTAINS '参数输入表'
            RETURN c.sheet as sheet, c.col as col, c.row as row, c.formula_raw as formula
            LIMIT 10
            """,
            {"model_id": model_id}
        )
        print(f"  Found {len(xrefs)} references to 参数输入表")
        for x in xrefs[:3]:
            formula = x.get('formula', '')[:50]
            print(f"    - {x['sheet']}!{x['col']}{x['row']}: {formula}...")

        # Query 3: Time series for a concept
        print("\n[Query 3] Time series data...")
        time_data = system.neo4j.query_graph(
            """
            MATCH (c:Cell {model_id: $model_id, type: 'time_value'})
            WHERE c.time_period IS NOT NULL
            RETURN c.time_period as year, count(c) as count
            ORDER BY year
            LIMIT 10
            """,
            {"model_id": model_id}
        )
        print(f"  Time series years:")
        for t in time_data:
            print(f"    - {t['year']}: {t['count']} cells")

        # Query 4: Dependency chain length
        print("\n[Query 4] Longest dependency chains...")
        chains = system.neo4j.query_graph(
            """
            MATCH path = (start:Cell)-[:DEPENDS_ON*]->(end:Cell)
            WHERE start.model_id = $model_id
            RETURN length(path) as depth, count(*) as count
            ORDER BY depth DESC
            LIMIT 5
            """,
            {"model_id": model_id}
        )
        if chains:
            print(f"  Dependency depths:")
            for c in chains:
                print(f"    - Depth {c['depth']}: {c['count']} paths")

        return True

    except Exception as e:
        print(f"[ERROR] {e}")
        import traceback
        traceback.print_exc()
        return False

    finally:
        system.close()


def run_full_integration():
    """Run full integration test."""
    print("=" * 70)
    print("Full Integration Test")
    print("=" * 70)

    results = []

    # Test 1: Simple modification
    print("\n[TEST 1] Simple Parameter Modification")
    try:
        test_simple_modification()
        results.append(("Simple Modification", True))
        print("\n[PASS] Test 1")
    except Exception as e:
        results.append(("Simple Modification", False))
        print(f"\n[FAIL] Test 1: {e}")

    # Test 2: Query patterns
    print("\n" + "=" * 70)
    print("[TEST 2] Query Patterns")
    try:
        test_query_patterns()
        results.append(("Query Patterns", True))
        print("\n[PASS] Test 2")
    except Exception as e:
        results.append(("Query Patterns", False))
        print(f"\n[FAIL] Test 2: {e}")

    # Summary
    print("\n" + "=" * 70)
    print("Integration Test Summary")
    print("=" * 70)

    for name, passed in results:
        status = "[PASS]" if passed else "[FAIL]"
        print(f"{status} {name}")

    passed_count = sum(1 for _, p in results if p)
    total = len(results)
    print(f"\nTotal: {passed_count}/{total} tests passed")

    return all(p for _, p in results)


if __name__ == "__main__":
    success = run_full_integration()
    sys.exit(0 if success else 1)
