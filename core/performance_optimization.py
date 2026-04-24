"""
Performance Optimizations for Financial Knowledge Graph System.

This module provides optimized batch operations and indexing for handling
large Excel files with 100k+ cells efficiently.
"""
from typing import List, Dict, Optional, Iterator, Tuple, Any
from dataclasses import dataclass
from collections import defaultdict
import asyncio
from concurrent.futures import ThreadPoolExecutor, ProcessPoolExecutor
import json
import hashlib

from models import Cell, Concept
from services.neo4j_service import Neo4jService


@dataclass
class BatchConfig:
    """Configuration for batch operations."""
    cell_batch_size: int = 1000
    dependency_batch_size: int = 500
    concept_batch_size: int = 100
    max_workers: int = 4
    use_parallel_processing: bool = True
    chunk_size_for_indexing: int = 5000


class OptimizedNeo4jService(Neo4jService):
    """
    Extended Neo4j service with performance optimizations.
    """

    def __init__(self, *args, batch_config: Optional[BatchConfig] = None, **kwargs):
        super().__init__(*args, **kwargs)
        self.config = batch_config or BatchConfig()
        self._batch_buffer: List[Dict] = []
        self._dependency_buffer: List[Dict] = []

    def create_cells_batch_optimized(self, cells: List[Cell], model_id: str) -> Dict[str, Any]:
        """
        Optimized batch creation with progress tracking.

        Args:
            cells: List of cells to create
            model_id: Model ID

        Returns:
            Dict with statistics
        """
        stats = {
            'total': len(cells),
            'created': 0,
            'errors': 0,
            'batches': 0,
            'time_ms': 0
        }

        import time
        start_time = time.time()

        # Process in batches
        batch_size = self.config.cell_batch_size

        with self.session() as session:
            for i in range(0, len(cells), batch_size):
                batch = cells[i:i + batch_size]

                # Prepare batch data
                cell_data = []
                for cell in batch:
                    data = cell.to_neo4j_dict()
                    data['model_id'] = model_id
                    cell_data.append(data)

                # Use UNWIND for efficient batch insert
                query = """
                UNWIND $cells AS cell
                MERGE (c:Cell {id: cell.id})
                SET c += cell
                WITH c, cell
                MATCH (m:Model {id: cell.model_id})
                MERGE (m)-[:HAS_CELL]->(c)
                """

                try:
                    session.run(query, cells=cell_data)
                    stats['created'] += len(batch)
                    stats['batches'] += 1
                except Exception as e:
                    print(f"Batch error: {e}")
                    stats['errors'] += len(batch)

        stats['time_ms'] = (time.time() - start_time) * 1000
        return stats

    def create_cell_dependencies_optimized(self, dependencies: Dict[str, List[str]]) -> Dict[str, Any]:
        """
        Optimized dependency creation using batching.

        Args:
            dependencies: Dict mapping cell_id -> list of cell_ids it depends on

        Returns:
            Dict with statistics
        """
        stats = {
            'total_relationships': 0,
            'created': 0,
            'errors': 0,
            'batches': 0,
            'time_ms': 0
        }

        import time
        start_time = time.time()

        # Flatten dependencies into list of (source, target)
        rels = []
        for target_id, source_ids in dependencies.items():
            for source_id in source_ids:
                rels.append({
                    'target_id': target_id,
                    'source_id': source_id
                })
                stats['total_relationships'] += 1

        batch_size = self.config.dependency_batch_size

        with self.session() as session:
            for i in range(0, len(rels), batch_size):
                batch = rels[i:i + batch_size]

                query = """
                UNWIND $rels AS rel
                MATCH (target:Cell {id: rel.target_id})
                MATCH (source:Cell {id: rel.source_id})
                MERGE (target)-[:DEPENDS_ON]->(source)
                """

                try:
                    session.run(query, rels=batch)
                    stats['created'] += len(batch)
                    stats['batches'] += 1
                except Exception as e:
                    print(f"Dependency batch error: {e}")
                    stats['errors'] += len(batch)

        stats['time_ms'] = (time.time() - start_time) * 1000
        return stats

    def create_indexes(self):
        """Create additional indexes for performance."""
        with self.session() as session:
            indexes = [
                "CREATE INDEX cell_model IF NOT EXISTS FOR (c:Cell) ON (c.model_id)",
                "CREATE INDEX cell_sheet IF NOT EXISTS FOR (c:Cell) ON (c.sheet)",
                "CREATE INDEX cell_row IF NOT EXISTS FOR (c:Cell) ON (c.row)",
                "CREATE INDEX cell_type IF NOT EXISTS FOR (c:Cell) ON (c.type)",
                "CREATE INDEX concept_model IF NOT EXISTS FOR (c:Concept) ON (c.model_id)",
                "CREATE INDEX concept_category IF NOT EXISTS FOR (c:Concept) ON (c.category)",
            ]

            for index_query in indexes:
                try:
                    session.run(index_query)
                    print(f"Created index: {index_query}")
                except Exception as e:
                    print(f"Index creation warning: {e}")


class StreamingExcelParser:
    """
    Streaming Excel parser for very large files.
    Processes cells in chunks to reduce memory usage.
    """

    def __init__(self, chunk_size: int = 10000):
        self.chunk_size = chunk_size
        self.processed_count = 0

    def parse_file_streaming(self, file_path: str, model_id: str) -> Iterator[List[Cell]]:
        """
        Parse Excel file in streaming fashion.

        Yields:
            Lists of Cell objects in chunks
        """
        import openpyxl

        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=False)

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            current_chunk = []

            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        # Create cell (simplified)
                        col_letter = self._get_col_letter(cell.column)
                        cell_obj = Cell(
                            id=f"{sheet_name}_{cell.row}_{col_letter}",
                            model_id=model_id,
                            sheet=sheet_name,
                            row=cell.row,
                            col=col_letter,
                            value=str(cell.value) if cell.value else None,
                            formula_raw=cell.value if isinstance(cell.value, str) and cell.value.startswith('=') else None,
                            data_type=self._get_data_type(cell),
                            type=self._infer_type(cell.value),
                            confidence=1.0
                        )

                        current_chunk.append(cell_obj)
                        self.processed_count += 1

                        if len(current_chunk) >= self.chunk_size:
                            yield current_chunk
                            current_chunk = []

            # Yield remaining cells
            if current_chunk:
                yield current_chunk

        wb.close()

    @staticmethod
    def _get_col_letter(col_num: int) -> str:
        """Convert column number to letter."""
        col = ""
        while col_num > 0:
            col_num, remainder = divmod(col_num - 1, 26)
            col = chr(ord('A') + remainder) + col
        return col

    @staticmethod
    def _get_data_type(cell) -> str:
        """Determine data type."""
        value = cell.value
        if value is None:
            return "null"
        if isinstance(value, bool):
            return "boolean"
        if isinstance(value, (int, float)):
            return "number"
        if isinstance(value, str):
            return "formula" if value.startswith('=') else "string"
        return "unknown"

    @staticmethod
    def _infer_type(value) -> str:
        """Infer semantic type."""
        if value is None:
            return "unknown"
        if isinstance(value, (int, float)):
            return "value"
        if isinstance(value, str):
            if value.startswith('='):
                return "value"  # Formula produces a value
            if any(unit in value for unit in ['万元', '亿元', '元', '%']):
                return "unit"
            return "label"
        return "unknown"


class ParallelProcessor:
    """
    Parallel processing for CPU-intensive operations.
    """

    def __init__(self, max_workers: int = 4):
        self.max_workers = max_workers
        self.executor = ThreadPoolExecutor(max_workers=max_workers)

    def process_concepts_parallel(self, cells: List[Cell],
                                  model_id: str) -> List[Concept]:
        """
        Process concept extraction in parallel.

        Args:
            cells: List of cells
            model_id: Model ID

        Returns:
            List of Concept objects
        """
        from core.concept_aggregator import ConceptAggregator

        # Group cells by sheet and row
        groups = defaultdict(list)
        for cell in cells:
            groups[(cell.sheet, cell.row)].append(cell)

        # Process groups in parallel
        aggregator = ConceptAggregator()
        concepts = []

        # Submit tasks
        futures = []
        for (sheet, row), row_cells in groups.items():
            future = self.executor.submit(
                self._extract_concepts_from_row,
                aggregator, row_cells, sheet, row, model_id
            )
            futures.append(future)

        # Collect results
        for future in futures:
            result = future.result()
            if result:
                concepts.extend(result)

        return concepts

    @staticmethod
    def _extract_concepts_from_row(aggregator, row_cells, sheet, row, model_id):
        """Extract concepts from a single row."""
        concept = aggregator._try_create_concept(row_cells, sheet, row, model_id)
        return [concept] if concept else []

    def shutdown(self):
        """Shutdown executor."""
        self.executor.shutdown(wait=True)


class CacheManager:
    """
    Simple in-memory cache for frequently accessed data.
    """

    def __init__(self, max_size: int = 10000):
        self.cache: Dict[str, Any] = {}
        self.max_size = max_size

    def get(self, key: str) -> Optional[Any]:
        """Get cached value."""
        return self.cache.get(key)

    def set(self, key: str, value: Any):
        """Set cached value."""
        if len(self.cache) >= self.max_size:
            # Simple LRU: remove oldest
            oldest_key = next(iter(self.cache))
            del self.cache[oldest_key]
        self.cache[key] = value

    def clear(self):
        """Clear cache."""
        self.cache.clear()


class OptimizedImporter:
    """
    High-level optimized import workflow.
    """

    def __init__(self, neo4j_service: OptimizedNeo4jService,
                 batch_config: Optional[BatchConfig] = None):
        self.neo4j = neo4j_service
        self.config = batch_config or BatchConfig()
        self.parser = StreamingExcelParser(chunk_size=self.config.chunk_size_for_indexing)
        self.parallel = ParallelProcessor(max_workers=self.config.max_workers)
        self.cache = CacheManager()

    def import_excel_optimized(self, file_path: str, model_id: str) -> Dict[str, Any]:
        """
        Optimized Excel import with streaming and parallel processing.

        Args:
            file_path: Path to Excel file
            model_id: Model ID

        Returns:
            Import statistics
        """
        import time
        start_time = time.time()

        stats = {
            'cells_imported': 0,
            'dependencies_created': 0,
            'concepts_extracted': 0,
            'time_ms': 0,
            'phases': {}
        }

        # Phase 1: Stream and import cells
        print("Phase 1: Importing cells...")
        phase_start = time.time()

        all_cells = []
        for chunk in self.parser.parse_file_streaming(file_path, model_id):
            # Import chunk
            result = self.neo4j.create_cells_batch_optimized(chunk, model_id)
            stats['cells_imported'] += result['created']
            all_cells.extend(chunk)

            if stats['cells_imported'] % 10000 == 0:
                print(f"  Imported {stats['cells_imported']} cells...")

        stats['phases']['cell_import'] = (time.time() - phase_start) * 1000

        # Phase 2: Extract and import dependencies
        print("Phase 2: Extracting dependencies...")
        phase_start = time.time()

        from core.formula_parser import FormulaParser
        parser = FormulaParser()
        dependencies = {}

        for cell in all_cells:
            if cell.formula_raw:
                parsed = parser.parse(cell.formula_raw, cell.sheet)
                if parsed.is_valid:
                    deps = [ref.cell_id for ref in parsed.cell_refs]
                    if deps:
                        dependencies[cell.id] = deps

        dep_result = self.neo4j.create_cell_dependencies_optimized(dependencies)
        stats['dependencies_created'] = dep_result['created']
        stats['phases']['dependency_import'] = (time.time() - phase_start) * 1000

        # Phase 3: Extract concepts (parallel)
        print("Phase 3: Extracting concepts...")
        phase_start = time.time()

        concepts = self.parallel.process_concepts_parallel(all_cells, model_id)

        # Import concepts in batches
        batch_size = self.config.concept_batch_size
        for i in range(0, len(concepts), batch_size):
            batch = concepts[i:i + batch_size]
            self.neo4j.create_concepts(batch, model_id)
            stats['concepts_extracted'] += len(batch)

        stats['phases']['concept_extraction'] = (time.time() - phase_start) * 1000

        # Final stats
        stats['time_ms'] = (time.time() - start_time) * 1000

        print(f"\nImport complete!")
        print(f"  Cells: {stats['cells_imported']}")
        print(f"  Dependencies: {stats['dependencies_created']}")
        print(f"  Concepts: {stats['concepts_extracted']}")
        print(f"  Time: {stats['time_ms']:.2f} ms")

        return stats

    def cleanup(self):
        """Cleanup resources."""
        self.parallel.shutdown()
        self.cache.clear()


# Convenience functions
def get_optimized_service(uri: str = "bolt://localhost:7687",
                         username: str = "neo4j",
                         password: str = "password") -> OptimizedNeo4jService:
    """Get optimized Neo4j service."""
    service = OptimizedNeo4jService(uri, username, password)
    service.connect()
    service.create_indexes()
    return service


def import_large_excel(file_path: str, model_id: str) -> Dict[str, Any]:
    """
    Import large Excel file with optimizations.

    Args:
        file_path: Path to Excel file
        model_id: Model ID

    Returns:
        Import statistics
    """
    neo4j = get_optimized_service()
    try:
        importer = OptimizedImporter(neo4j)
        stats = importer.import_excel_optimized(file_path, model_id)
        return stats
    finally:
        importer.cleanup()
        neo4j.close()
