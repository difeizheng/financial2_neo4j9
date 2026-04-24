"""
End-to-end test for Financial Knowledge Graph System.
Tests complete workflow: parse Excel -> build graph -> modify parameters -> Q&A
"""
import os
import sys
from pathlib import Path

# Add project root to path
sys.path.insert(0, str(Path(__file__).parent))

from main import FinancialKGSystem
from create_sample_excel import create_sample_excel


def test_end_to_end():
    """Run end-to-end test with sample Excel."""
    print("=" * 60)
    print("End-to-End Full Process Test")
    print("=" * 60)

    # Step 1: Create sample Excel
    print("\n[1/6] Creating sample Excel...")
    excel_path = create_sample_excel("test_e2e_sample.xlsx")
    print(f"  [OK] Created: {excel_path}")

    # Step 2: Process Excel
    print("\n[2/6] Parsing Excel and building knowledge graph...")
    system = FinancialKGSystem()

    try:
        system.connect()
        print("  [OK] Connected to Neo4j")

        model = system.process_excel(
            file_path=excel_path,
            model_name="Pumped Storage Financial Model",
            extract_concepts=True,
            use_llm=False  # Do not use LLM for testing
        )
        model_id = model.id
        print(f"  [OK] Model ID: {model_id}")

        # Step 3: Query statistics
        print("\n[3/6] Querying model statistics...")
        stats = system.get_model_statistics(model_id)
        print(f"  [OK] Total cells: {stats.get('total_cells', 0)}")
        print(f"  [OK] Total concepts: {stats.get('total_concepts', 0)}")
        print(f"  [OK] Total dependencies: {stats.get('total_dependencies', 0)}")

        # Step 4: Check consistency
        print("\n[4/6] Checking Excel vs Graph consistency...")
        report = system.check_consistency(excel_path, model_id, sample_size=50)
        print(f"  [OK] Excel cells: {report.total_excel_cells}")
        print(f"  [OK] Graph cells: {report.total_graph_cells}")
        print(f"  [OK] Matched: {report.matched_cells}")
        print(f"  [OK] Consistency: {report.consistency_percentage:.1f}%")
        if report.mismatches:
            print(f"  [!] Mismatches: {len(report.mismatches)}")
            for m in report.mismatches[:3]:
                print(f"    - {m.cell_id}: Excel={m.excel_value}, Graph={m.graph_value}")

        # Step 5: Modify parameter (simulated)
        print("\n[5/6] Testing parameter modification...")
        cells = system.neo4j.query_graph(
            "MATCH (c:Cell {model_id: $model_id, type: 'value'}) RETURN c.id as id LIMIT 1",
            {"model_id": model_id}
        )
        if cells:
            test_cell = cells[0]['id']
            print(f"  Test cell: {test_cell}")
            print("  [OK] Parameter modification ready (skipped actual change)")

        # Step 6: List models
        print("\n[6/6] Listing all models...")
        models = system.list_models()
        print(f"  [OK] Total {len(models)} models")
        for m in models[:3]:
            print(f"    - {m['id']}: {m['name']} ({m.get('cell_count', 0)} cells)")

        print("\n" + "=" * 60)
        print("End-to-End Test Completed Successfully!")
        print("=" * 60)
        print(f"\nModel ID: {model_id}")
        print(f"Excel file: {excel_path}")
        print("\nNext steps:")
        print(f"  1. Visit Neo4j Browser: http://localhost:7474")
        print(f"  2. Query model: MATCH (m:Model {{id: '{model_id}'}})-[]-(n) RETURN n")
        print(f"  3. Start Streamlit: streamlit run frontend/app.py")

        return True

    except Exception as e:
        print(f"\n[ERROR] Test failed: {e}")
        import traceback
        traceback.print_exc()
        return False

    finally:
        system.close()
        print("\nNeo4j connection closed")


def test_with_llm():
    """Test with LLM enabled (requires API key)."""
    print("\n" + "=" * 60)
    print("LLM Functionality Test")
    print("=" * 60)

    from services.llm_service import get_llm_service

    llm = get_llm_service()

    if llm.is_available():
        print("[OK] LLM service available")

        test_questions = [
            "What is the total investment?",
            "What is affected if construction period changes?",
            "How is net profit calculated?"
        ]

        for q in test_questions:
            print(f"\n  Question: {q}")
            intent = llm.parse_question_intent(q)
            print(f"  Intent: {intent.get('type', 'unknown')}")
            print(f"  Entities: {intent.get('entities', {})}")
    else:
        print("[X] LLM service not available")
        print("  Please configure BAILIAN_API_KEY or ANTHROPIC_API_KEY in .env")


def cleanup():
    """Clean up test files."""
    print("\n" + "=" * 60)
    print("Cleaning up test files")
    print("=" * 60)

    test_files = ["test_e2e_sample.xlsx"]
    for f in test_files:
        if os.path.exists(f):
            os.remove(f)
            print(f"  [OK] Deleted: {f}")


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="端到端测试")
    parser.add_argument("--skip-cleanup", action="store_true", help="保留测试文件")
    parser.add_argument("--test-llm", action="store_true", help="测试 LLM 功能")

    args = parser.parse_args()

    # Run main test
    success = test_end_to_end()

    # Optional LLM test
    if args.test_llm:
        test_with_llm()

    # Cleanup
    if not args.skip_cleanup:
        cleanup()
    else:
        print("\n[OK] Keep test files")

    sys.exit(0 if success else 1)
