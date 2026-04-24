"""
Performance optimizations for Financial KG System.
Implements batching, caching, and parallel processing optimizations.
"""
import time
import asyncio
from typing import List, Dict, Any, Iterator
from concurrent.futures import ThreadPoolExecutor
import functools
from dataclasses import dataclass


@dataclass
class BatchOptimizer:
    """Optimize batch operations for Neo4j."""

    batch_size: int = 2000
    max_retries: int = 3
    retry_delay: float = 0.1

    def batch_iterator(self, items: List[Any]) -> Iterator[List[Any]]:
        """Iterate over items in batches."""
        for i in range(0, len(items), self.batch_size):
            yield items[i:i + self.batch_size]

    def execute_with_retry(self, func, *args, **kwargs):
        """Execute function with retry logic."""
        for attempt in range(self.max_retries):
            try:
                return func(*args, **kwargs)
            except Exception as e:
                if attempt == self.max_retries - 1:
                    raise
                time.sleep(self.retry_delay * (2 ** attempt))


class FormulaCache:
    """Cache for parsed formulas to avoid re-parsing."""

    def __init__(self, max_size: int = 10000):
        self.cache: Dict[str, Any] = {}
        self.max_size = max_size
        self.hits = 0
        self.misses = 0

    def get(self, key: str) -> Any:
        """Get cached formula parse result."""
        if key in self.cache:
            self.hits += 1
            return self.cache[key]
        self.misses += 1
        return None

    def set(self, key: str, value: Any):
        """Cache formula parse result."""
        if len(self.cache) >= self.max_size:
            # LRU: remove oldest 10%
            keys_to_remove = list(self.cache.keys())[:self.max_size // 10]
            for k in keys_to_remove:
                del self.cache[k]
        self.cache[key] = value

    def hit_rate(self) -> float:
        """Calculate cache hit rate."""
        total = self.hits + self.misses
        return self.hits / total if total > 0 else 0.0

    def stats(self) -> Dict:
        """Get cache statistics."""
        return {
            'size': len(self.cache),
            'hits': self.hits,
            'misses': self.misses,
            'hit_rate': self.hit_rate()
        }


class ParallelExcelProcessor:
    """Process Excel files in parallel."""

    def __init__(self, max_workers: int = 4):
        self.max_workers = max_workers
        self.executor = ThreadPoolExecutor(max_workers=max_workers)

    def process_sheets_parallel(self, workbook, model_id: str, process_func):
        """Process multiple sheets in parallel."""
        from concurrent.futures import as_completed

        futures = {}
        for sheet_name in workbook.sheetnames:
            future = self.executor.submit(
                process_func,
                workbook[sheet_name],
                sheet_name,
                model_id
            )
            futures[future] = sheet_name

        results = {}
        for future in as_completed(futures):
            sheet_name = futures[future]
            try:
                results[sheet_name] = future.result()
            except Exception as e:
                print(f"Error processing {sheet_name}: {e}")

        return results

    def shutdown(self):
        """Shutdown executor."""
        self.executor.shutdown(wait=True)


class IndexOptimizer:
    """Optimize Neo4j indexes for performance."""

    ESSENTIAL_INDEXES = [
        # Cell lookups
        "CREATE INDEX cell_id_idx IF NOT EXISTS FOR (c:Cell) ON (c.id)",
        "CREATE INDEX cell_model_idx IF NOT EXISTS FOR (c:Cell) ON (c.model_id)",
        "CREATE INDEX cell_sheet_idx IF NOT EXISTS FOR (c:Cell) ON (c.sheet)",
        "CREATE INDEX cell_type_idx IF NOT EXISTS FOR (c:Cell) ON (c.type)",
        "CREATE INDEX cell_formula_idx IF NOT EXISTS FOR (c:Cell) ON (c.formula_raw)",

        # Concept lookups
        "CREATE INDEX concept_model_idx IF NOT EXISTS FOR (c:Concept) ON (c.model_id)",
        "CREATE INDEX concept_name_idx IF NOT EXISTS FOR (c:Concept) ON (c.name)",

        # Model lookups
        "CREATE INDEX model_id_idx IF NOT EXISTS FOR (m:Model) ON (m.id)",

        # Relationship indexes
        "CREATE INDEX depends_on_target_idx IF NOT EXISTS FOR ()-[r:DEPENDS_ON]-() ON (r.formula)",
    ]

    @classmethod
    def create_indexes(cls, session):
        """Create all essential indexes."""
        created = 0
        for query in cls.ESSENTIAL_INDEXES:
            try:
                session.run(query)
                created += 1
            except Exception as e:
                print(f"Index warning: {e}")
        return created


class StreamingChunkProcessor:
    """Process Excel in chunks to reduce memory usage."""

    def __init__(self, chunk_size: int = 1000):
        self.chunk_size = chunk_size

    def process_streaming(self, file_path: str, model_id: str, process_chunk_func):
        """Process Excel file in streaming mode."""
        import openpyxl

        wb = openpyxl.load_workbook(file_path, read_only=True, data_only=False)
        total_processed = 0

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            current_chunk = []

            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        current_chunk.append(cell)

                        if len(current_chunk) >= self.chunk_size:
                            process_chunk_func(current_chunk, sheet_name, model_id)
                            total_processed += len(current_chunk)
                            current_chunk = []

            # Process remaining
            if current_chunk:
                process_chunk_func(current_chunk, sheet_name, model_id)
                total_processed += len(current_chunk)

        wb.close()
        return total_processed


def memoize(maxsize: int = 128):
    """Memoization decorator for expensive functions."""
    def decorator(func):
        cache = {}
        keys = []

        @functools.wraps(func)
        def wrapper(*args, **kwargs):
            key = str(args) + str(kwargs)

            if key in cache:
                return cache[key]

            result = func(*args, **kwargs)

            if len(keys) >= maxsize:
                oldest_key = keys.pop(0)
                del cache[oldest_key]

            cache[key] = result
            keys.append(key)
            return result

        wrapper.cache_info = lambda: {
            'size': len(cache),
            'maxsize': maxsize
        }
        wrapper.cache_clear = lambda: (cache.clear(), keys.clear())

        return wrapper
    return decorator


class ConnectionPool:
    """Simple connection pool for Neo4j."""

    def __init__(self, uri: str, username: str, password: str, pool_size: int = 5):
        self.uri = uri
        self.username = username
        self.password = password
        self.pool_size = pool_size
        self._connections = []
        self._in_use = set()

    def get_connection(self):
        """Get connection from pool."""
        # Simple implementation - return new connection
        from neo4j import GraphDatabase
        return GraphDatabase.driver(self.uri, auth=(self.username, self.password))

    def return_connection(self, conn):
        """Return connection to pool."""
        conn.close()


# Global formula cache
formula_cache = FormulaCache(max_size=50000)


def get_optimized_batch_size(total_items: int) -> int:
    """Calculate optimal batch size based on total items."""
    if total_items < 1000:
        return 100
    elif total_items < 10000:
        return 500
    elif total_items < 50000:
        return 1000
    else:
        return 2000


def optimize_cypher_query(query: str) -> str:
    """Optimize Cypher query for performance."""
    optimizations = [
        # Add explicit labels where possible
        ("MATCH (c)", "MATCH (c:Cell)"),
        # Use parameterized queries
        # Avoid cartesian products
        (", (d:Cell)", "\nMATCH (d:Cell)"),
    ]

    optimized = query
    for pattern, replacement in optimizations:
        optimized = optimized.replace(pattern, replacement)

    return optimized


def batch_insert_with_progress(items: List[Any],
                               insert_func,
                               batch_size: int = None,
                               progress_callback=None):
    """Insert items in batches with progress tracking."""
    if batch_size is None:
        batch_size = get_optimized_batch_size(len(items))

    total = len(items)
    processed = 0
    batches = 0
    start_time = time.time()

    for i in range(0, total, batch_size):
        batch = items[i:i + batch_size]
        insert_func(batch)

        processed += len(batch)
        batches += 1

        if progress_callback:
            progress = processed / total * 100
            elapsed = time.time() - start_time
            rate = processed / elapsed if elapsed > 0 else 0
            progress_callback(processed, total, progress, rate)

    return {
        'total': total,
        'batches': batches,
        'time_ms': (time.time() - start_time) * 1000
    }


# Export optimizations
__all__ = [
    'BatchOptimizer',
    'FormulaCache',
    'ParallelExcelProcessor',
    'IndexOptimizer',
    'StreamingChunkProcessor',
    'memoize',
    'ConnectionPool',
    'formula_cache',
    'get_optimized_batch_size',
    'optimize_cypher_query',
    'batch_insert_with_progress',
]
