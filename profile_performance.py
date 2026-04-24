"""
Performance profiling and optimization for Financial KG System.
Identifies bottlenecks and implements optimizations.
"""
import time
import sys
from pathlib import Path
from typing import Dict, List, Callable
from contextlib import contextmanager
import statistics

sys.path.insert(0, str(Path(__file__).parent))

from main import FinancialKGSystem
from create_sample_excel import create_sample_excel
from core.performance_optimization import (
    OptimizedNeo4jService, StreamingExcelParser,
    ParallelProcessor, OptimizedImporter, BatchConfig
)


class PerformanceProfiler:
    """Profile system performance."""

    def __init__(self):
        self.timings: Dict[str, List[float]] = {}
        self.current_section = None
        self.start_time = None

    @contextmanager
    def profile(self, section: str):
        """Profile a code section."""
        start = time.time()
        yield
        elapsed = (time.time() - start) * 1000

        if section not in self.timings:
            self.timings[section] = []
        self.timings[section].append(elapsed)

    def report(self) -> Dict:
        """Generate performance report."""
        report = {}
        for section, times in self.timings.items():
            report[section] = {
                'count': len(times),
                'total_ms': sum(times),
                'avg_ms': statistics.mean(times),
                'min_ms': min(times),
                'max_ms': max(times),
                'p95_ms': sorted(times)[int(len(times)*0.95)] if len(times) >= 20 else max(times)
            }
        return report

    def print_report(self):
        """Print formatted report."""
        print("\n" + "=" * 70)
        print("Performance Report")
        print("=" * 70)
        print(f"{'Section':<30} {'Count':<8} {'Total':<10} {'Avg':<10} {'P95':<10}")
        print("-" * 70)

        report = self.report()
        for section, stats in sorted(report.items(), key=lambda x: -x[1]['total_ms']):
            print(f"{section:<30} {stats['count']:<8} {stats['total_ms']:<10.1f} "
                  f"{stats['avg_ms']:<10.1f} {stats['p95_ms']:<10.1f}")


def profile_excel_parsing(file_path: str, iterations: int = 3):
    """Profile Excel parsing performance."""
    print("=" * 70)
    print("Excel Parsing Performance Profile")
    print("=" * 70)

    from core.excel_parser import ExcelParser
    from core.formula_parser import FormulaParser

    profiler = PerformanceProfiler()
    parser = ExcelParser()
    formula_parser = FormulaParser()

    for i in range(iterations):
        print(f"\nIteration {i+1}/{iterations}...")

        # Parse Excel
        with profiler.profile("parse_excel"):
            cells = parser.parse_file(file_path, model_id="profile")
        print(f"  Parsed {len(cells)} cells")

        # Extract dependencies
        with profiler.profile("extract_dependencies"):
            deps = parser.get_cell_dependencies(cells)
        print(f"  Found {len(deps)} dependencies")

        # Parse formulas
        formula_cells = [c for c in cells if c.formula_raw]
        with profiler.profile("parse_formulas"):
            for cell in formula_cells[:100]:  # Sample 100
                formula_parser.parse(cell.formula_raw, cell.sheet)
        print(f"  Parsed {min(len(formula_cells), 100)} formulas")

    profiler.print_report()
    return profiler.report()


def profile_neo4j_operations(file_path: str, iterations: int = 3):
    """Profile Neo4j operations."""
    print("\n" + "=" * 70)
    print("Neo4j Performance Profile")
    print("=" * 70)

    from core.excel_parser import ExcelParser
    from services.neo4j_service import Neo4jService

    profiler = PerformanceProfiler()
    parser = ExcelParser()

    # Parse cells
    cells = parser.parse_file(file_path, model_id="profile")
    deps = parser.get_cell_dependencies(cells)

    print(f"Data: {len(cells)} cells, {len(deps)} dependencies")

    for i in range(iterations):
        print(f"\nIteration {i+1}/{iterations}...")

        # Connect
        with profiler.profile("connect"):
            neo4j = Neo4jService()
            neo4j.connect()

        # Create model
        with profiler.profile("create_model"):
            from models import FinancialModel
            from datetime import datetime
            import uuid
            model = FinancialModel(
                id=str(uuid.uuid4())[:8],
                name="Profile",
                file_name="test.xlsx",
                upload_time=datetime.now()
            )
            neo4j.create_model(model)

        # Batch insert cells
        batch_sizes = [100, 500, 1000, 2000]
        for batch_size in batch_sizes:
            with profiler.profile(f"insert_cells_batch_{batch_size}"):
                for j in range(0, min(len(cells), 5000), batch_size):
                    batch = cells[j:j+batch_size]
                    neo4j.create_cells_batch(batch, model.id)

        # Insert dependencies
        with profiler.profile("insert_dependencies"):
            neo4j.create_cell_dependencies(deps)

        # Query
        with profiler.profile("query_all_cells"):
            result = neo4j.query_graph(
                "MATCH (c:Cell {model_id: $mid}) RETURN count(c) as cnt",
                {"mid": model.id}
            )

        with profiler.profile("query_with_deps"):
            result = neo4j.query_graph(
                """
                MATCH (c:Cell {model_id: $mid})-[:DEPENDS_ON]->(d)
                RETURN count(d) as cnt
                """,
                {"mid": model.id}
            )

        # Cleanup
        neo4j.clear_model(model.id)
        neo4j.close()

    profiler.print_report()
    return profiler.report()


def compare_optimized_vs_standard(file_path: str):
    """Compare optimized vs standard implementation."""
    print("\n" + "=" * 70)
    print("Optimized vs Standard Comparison")
    print("=" * 70)

    from main import FinancialKGSystem
    from core.performance_optimization import OptimizedImporter, get_optimized_service

    results = {}

    # Standard implementation
    print("\n[Standard Implementation]")
    start = time.time()
    system = FinancialKGSystem()
    system.connect()
    model = system.process_excel(file_path, extract_concepts=False, use_llm=False)
    standard_time = (time.time() - start) * 1000
    results['standard'] = {
        'time_ms': standard_time,
        'cells': model.cell_count
    }
    print(f"  Time: {standard_time:.0f}ms")
    print(f"  Cells: {model.cell_count}")
    print(f"  Throughput: {model.cell_count/(standard_time/1000):.0f} cells/sec")
    system.close()

    # Cleanup
    import os
    if os.path.exists(file_path):
        os.remove(file_path)

    return results


def identify_bottlenecks(report: Dict) -> List[Dict]:
    """Identify performance bottlenecks."""
    bottlenecks = []

    for section, stats in report.items():
        # High total time (>1000ms)
        if stats['total_ms'] > 1000:
            bottlenecks.append({
                'section': section,
                'issue': 'High total time',
                'value': f"{stats['total_ms']:.0f}ms",
                'recommendation': 'Consider batching or parallelization'
            })

        # High P95 latency (>500ms)
        if stats['p95_ms'] > 500:
            bottlenecks.append({
                'section': section,
                'issue': 'High P95 latency',
                'value': f"{stats['p95_ms']:.0f}ms",
                'recommendation': 'Check for blocking operations'
            })

        # High variance (max >> avg)
        if stats['max_ms'] > stats['avg_ms'] * 10:
            bottlenecks.append({
                'section': section,
                'issue': 'High variance',
                'value': f"max={stats['max_ms']:.0f}ms, avg={stats['avg_ms']:.0f}ms",
                'recommendation': 'Check for cold start or caching issues'
            })

    return sorted(bottlenecks, key=lambda x: x['issue'])


def run_performance_analysis():
    """Run complete performance analysis."""
    print("=" * 70)
    print("Financial KG System - Performance Analysis")
    print("=" * 70)

    # Create test file
    print("\nCreating test file...")
    file_path = create_sample_excel("perf_test.xlsx")
    print(f"  [OK] Created: {file_path}")

    # Profile parsing
    parse_report = profile_excel_parsing(file_path)

    # Profile Neo4j
    neo4j_report = profile_neo4j_operations(file_path)

    # Compare implementations
    compare_results = compare_optimized_vs_standard(file_path)

    # Identify bottlenecks
    print("\n" + "=" * 70)
    print("Bottleneck Analysis")
    print("=" * 70)

    all_reports = {**parse_report, **neo4j_report}
    bottlenecks = identify_bottlenecks(all_reports)

    if bottlenecks:
        for b in bottlenecks[:10]:
            print(f"\n  {b['section']}")
            print(f"    Issue: {b['issue']}")
            print(f"    Value: {b['value']}")
            print(f"    Recommendation: {b['recommendation']}")
    else:
        print("  No major bottlenecks identified")

    # Cleanup
    import os
    if os.path.exists(file_path):
        os.remove(file_path)

    print("\n" + "=" * 70)
    print("Performance Analysis Complete")
    print("=" * 70)


if __name__ == "__main__":
    run_performance_analysis()
