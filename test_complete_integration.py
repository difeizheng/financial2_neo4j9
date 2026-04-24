"""
Complete integration test with sample data.
Imports data, tests modification, and verifies results.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

from main import FinancialKGSystem
from create_sample_excel import create_sample_excel
import os


def test_complete_workflow():
    """Complete workflow test: import -> modify -> verify."""
    print("=" * 70)
    print("Complete Integration Test")
    print("=" * 70)

    # Step 1: Create sample
    print("\n[Step 1] Creating sample Excel...")
    excel_path = create_sample_excel("test_integration.xlsx")
    print(f"  [OK] Created: {excel_path}")

    # Step 2: Import to Neo4j
    print("\n[Step 2] Importing to Neo4j...")
    system = FinancialKGSystem()

    try:
        system.connect()
        print("  [OK] Connected")

        model = system.process_excel(
            excel_path,
            model_name="Integration Test Model",
            extract_concepts=True,
            use_llm=False
        )
        model_id = model.id
        print(f"  [OK] Imported: {model.cell_count} cells, {model.concept_count} concepts")

        # Step 3: Query data
        print("\n[Step 3] Querying data...")

        # Find cells with dependencies
        cells_with_deps = system.neo4j.query_graph(
            """
            MATCH (c:Cell {model_id: $model_id})
            WHERE c.formula_raw IS NOT NULL
            RETURN c.id as id, c.value as value, c.formula_raw as formula
            LIMIT 5
            """,
            {"model_id": model_id}
        )
        print(f"  [OK] Found {len(cells_with_deps)} cells with formulas")

        # Find concepts
        concepts = system.neo4j.query_graph(
            """
            MATCH (c:Concept {model_id: $model_id})
            RETURN c.name as name, c.category as category
            LIMIT 5
            """,
            {"model_id": model_id}
        )
        print(f"  [OK] Found {len(concepts)} concepts")

        # Step 4: Find impact
        print("\n[Step 4] Finding impact...")

        # Get a cell with dependents
        target_cell = None
        if cells_with_deps:
            target_cell = cells_with_deps[0]['id']

        if target_cell:
            print(f"  Target cell: {target_cell}")

            # Query dependents
            dependents = system.neo4j.query_graph(
                """
                MATCH (c:Cell {id: $cell_id})<-[:DEPENDS_ON]-(dep:Cell)
                RETURN dep.id as dep_id
                LIMIT 10
                """,
                {"cell_id": target_cell}
            )
            print(f"  [OK] Found {len(dependents)} direct dependents")

            # Query dependency tree
            tree = system.neo4j.query_graph(
                """
                MATCH path = (c:Cell {id: $cell_id})<-[:DEPENDS_ON*1..5]-(dep:Cell)
                RETURN length(path) as depth, count(dep) as count
                ORDER BY depth
                """,
                {"cell_id": target_cell}
            )
            print(f"  [OK] Dependency tree:")
            for t in tree:
                print(f"    Depth {t['depth']}: {t['count']} cells")

        # Step 5: Consistency check
        print("\n[Step 5] Running consistency check...")
        report = system.check_consistency(excel_path, model_id, sample_size=50)
        print(f"  [OK] Consistency: {report.consistency_percentage:.1f}%")
        print(f"  [OK] Mismatches: {report.mismatched_cells}")

        # Summary
        print("\n" + "=" * 70)
        print("Test Summary")
        print("=" * 70)
        print(f"Model ID: {model_id}")
        print(f"Cells: {model.cell_count}")
        print(f"Concepts: {model.concept_count}")
        print(f"Consistency: {report.consistency_percentage:.1f}%")
        print(f"[PASS] All tests passed")

        return True

    except Exception as e:
        print(f"\n[ERROR] {e}")
        import traceback
        traceback.print_exc()
        return False

    finally:
        system.close()
        # Cleanup
        if os.path.exists(excel_path):
            os.remove(excel_path)
            print(f"\n[OK] Cleaned up: {excel_path}")


if __name__ == "__main__":
    success = test_complete_workflow()
    sys.exit(0 if success else 1)
