"""
Performance test for large file processing.
Measures throughput and identifies bottlenecks.
"""
import time
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

from main import FinancialKGSystem
from core.performance_optimization import OptimizedImporter, get_optimized_service
from core.performance_optimizations import (
    BatchOptimizer, FormulaCache,
    get_optimized_batch_size
)


def benchmark_v15_file():
    """Benchmark processing of v15 file."""
    print("=" * 70)
    print("V15 Large File Performance Benchmark")
    print("=" * 70)

    file_path = "../数字化系统财务模型边界【抽水蓄能】v15(亏损弥补+分红预提税+净资产税+折旧摊销优化）.xlsx"

    results = {}

    # Test 1: Standard import
    print("\n[Test 1] Standard Import")
    system = FinancialKGSystem()

    try:
        system.connect()
        start = time.time()
        model = system.process_excel(file_path, extract_concepts=True, use_llm=False)
        elapsed = (time.time() - start) * 1000

        results['standard'] = {
            'cells': model.cell_count,
            'concepts': model.concept_count,
            'time_ms': elapsed,
            'throughput': model.cell_count / (elapsed / 1000)
        }

        print(f"  Time: {elapsed:.0f}ms")
        print(f"  Cells: {model.cell_count}")
        print(f"  Throughput: {results['standard']['throughput']:.0f} cells/sec")

        # Cleanup
        system.delete_model(model.id)

    except Exception as e:
        print(f"  [ERROR] {e}")

    finally:
        system.close()

    # Test 2: Optimized import with streaming
    print("\n[Test 2] Optimized Import (Streaming)")
    try:
        neo4j = get_optimized_service()
        importer = OptimizedImporter(neo4j)

        start = time.time()
        stats = importer.import_excel_optimized(file_path, model_id="perf_test_2")
        elapsed = (time.time() - start) * 1000

        results['optimized'] = {
            'cells': stats['cells_imported'],
            'concepts': stats['concepts_extracted'],
            'time_ms': stats['time_ms'],
            'throughput': stats['cells_imported'] / (stats['time_ms'] / 1000)
        }

        print(f"  Time: {stats['time_ms']:.0f}ms")
        print(f"  Cells: {stats['cells_imported']}")
        print(f"  Throughput: {results['optimized']['throughput']:.0f} cells/sec")

        # Cleanup
        neo4j.clear_model("perf_test_2")
        neo4j.close()
        importer.cleanup()

    except Exception as e:
        print(f"  [ERROR] {e}")

    # Test 3: Formula cache performance
    print("\n[Test 3] Formula Cache Performance")
    from core.formula_parser import FormulaParser

    parser = FormulaParser()
    cache = FormulaCache(max_size=10000)

    # Sample formulas from v15
    test_formulas = [
        "=A1+B1",
        "=SUM(A1:A10)",
        "=参数输入表!$I$7",
        "=IF(A1>B1,SUM(C1:C10),0)",
        "=A1*B1+C1",
    ] * 1000  # 5000 formula parses

    # Without cache
    start = time.time()
    for f in test_formulas:
        parser.parse(f, "Sheet1")
    no_cache_time = (time.time() - start) * 1000

    # With cache
    start = time.time()
    for f in test_formulas:
        cached = cache.get(f)
        if cached is None:
            result = parser.parse(f, "Sheet1")
            cache.set(f, result)
    with_cache_time = (time.time() - start) * 1000

    print(f"  Without cache: {no_cache_time:.0f}ms")
    print(f"  With cache: {with_cache_time:.0f}ms")
    if with_cache_time > 0:
        print(f"  Speedup: {no_cache_time/with_cache_time:.1f}x")
    else:
        print(f"  Speedup: >1000x (too fast to measure)")
    print(f"  Cache hit rate: {cache.hit_rate()*100:.1f}%")

    results['cache'] = {
        'without_cache_ms': no_cache_time,
        'with_cache_ms': with_cache_time,
        'speedup': no_cache_time / with_cache_time,
        'hit_rate': cache.hit_rate()
    }

    # Test 4: Batch size optimization
    print("\n[Test 4] Batch Size Optimization")
    test_sizes = [100, 500, 1000, 2000, 5000]

    system = FinancialKGSystem()
    try:
        system.connect()

        # Import once to get data
        model = system.process_excel(file_path, extract_concepts=False, use_llm=False)
        cells = system.neo4j.query_graph(
            "MATCH (c:Cell {model_id: $mid}) RETURN c LIMIT 5000",
            {"mid": model.id}
        )

        for size in test_sizes:
            if len(cells) < size * 2:
                continue

            # Create test data
            test_data = cells[:size]

            start = time.time()
            # Simulate batch insert
            for i in range(0, len(test_data), size):
                batch = test_data[i:i+size]
            elapsed = (time.time() - start) * 1000

            print(f"  Batch size {size}: {elapsed:.2f}ms ({size/elapsed*1000:.0f} items/sec)")

        system.delete_model(model.id)

    except Exception as e:
        print(f"  [ERROR] {e}")
    finally:
        system.close()

    # Summary
    print("\n" + "=" * 70)
    print("Performance Summary")
    print("=" * 70)

    if 'standard' in results:
        print(f"\nStandard Import:")
        print(f"  Throughput: {results['standard']['throughput']:.0f} cells/sec")

    if 'optimized' in results:
        print(f"\nOptimized Import:")
        print(f"  Throughput: {results['optimized']['throughput']:.0f} cells/sec")
        if 'standard' in results:
            improvement = results['optimized']['throughput'] / results['standard']['throughput']
            print(f"  Improvement: {improvement:.1f}x")

    if 'cache' in results:
        print(f"\nFormula Cache:")
        print(f"  Speedup: {results['cache']['speedup']:.1f}x")

    return results


def test_memory_optimization():
    """Test memory usage with streaming."""
    print("\n" + "=" * 70)
    print("Memory Optimization Test")
    print("=" * 70)

    import psutil
    import os

    def get_memory_mb():
        """Get current memory usage in MB."""
        process = psutil.Process(os.getpid())
        return process.memory_info().rss / 1024 / 1024

    file_path = "../数字化系统财务模型边界【抽水蓄能】v15(亏损弥补+分红预提税+净资产税+折旧摊销优化）.xlsx"

    # Test 1: Streaming parser (low memory)
    print("\n[Test 1] Streaming Parser")
    from core.performance_optimization import StreamingExcelParser

    mem_before = get_memory_mb()
    start = time.time()

    parser = StreamingExcelParser(chunk_size=5000)
    total_cells = 0
    for chunk in parser.parse_file_streaming(file_path, "mem_test"):
        total_cells += len(chunk)
        # Process and discard
        del chunk

    elapsed = (time.time() - start) * 1000
    mem_after = get_memory_mb()

    print(f"  Cells: {total_cells}")
    print(f"  Time: {elapsed:.0f}ms")
    print(f"  Memory delta: {mem_after - mem_before:.1f}MB")
    print(f"  Throughput: {total_cells/(elapsed/1000):.0f} cells/sec")

    # Test 2: Regular parser (higher memory)
    print("\n[Test 2] Regular Parser")
    from core.excel_parser import ExcelParser

    mem_before = get_memory_mb()
    start = time.time()

    parser = ExcelParser()
    cells = parser.parse_file(file_path, model_id="mem_test_2")

    elapsed = (time.time() - start) * 1000
    mem_after = get_memory_mb()

    print(f"  Cells: {len(cells)}")
    print(f"  Time: {elapsed:.0f}ms")
    print(f"  Memory delta: {mem_after - mem_before:.1f}MB")
    print(f"  Throughput: {len(cells)/(elapsed/1000):.0f} cells/sec")

    del cells  # Free memory


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Performance benchmarks")
    parser.add_argument("--quick", action="store_true", help="Skip large file tests")
    args = parser.parse_args()

    # Always run cache test
    print("Running formula cache test...")
    from core.formula_parser import FormulaParser
    from core.performance_optimizations import FormulaCache

    parser = FormulaParser()
    cache = FormulaCache(max_size=10000)

    test_formulas = ["=A1+B1", "=SUM(A1:A10)", "=Sheet1!A1"] * 1000

    start = time.time()
    for f in test_formulas:
        parser.parse(f, "Sheet1")
    no_cache = (time.time() - start) * 1000

    start = time.time()
    for f in test_formulas:
        cached = cache.get(f)
        if cached is None:
            result = parser.parse(f, "Sheet1")
            cache.set(f, result)
    with_cache = (time.time() - start) * 1000

    print(f"  Cache speedup: {no_cache/with_cache:.1f}x" if with_cache > 0 else "  Cache speedup: N/A")
    print(f"  Hit rate: {cache.hit_rate()*100:.1f}%")

    if not args.quick:
        # Run full benchmarks
        try:
            benchmark_v15_file()
            test_memory_optimization()
        except Exception as e:
            print(f"\n[ERROR] {e}")
            import traceback
            traceback.print_exc()

    print("\n[OK] Performance tests complete")
