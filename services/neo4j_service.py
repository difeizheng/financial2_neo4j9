"""
Neo4j Service for Financial Knowledge Graph.
Handles all database operations for Cell and Concept nodes.
"""
from typing import List, Dict, Optional, Any
from neo4j import GraphDatabase, Driver, Session
from contextlib import contextmanager
import json

from models import Cell, Concept, FinancialModel


class Neo4jService:
    """Service for interacting with Neo4j graph database."""

    def __init__(self, uri: str = "bolt://localhost:7687",
                 username: str = "neo4j", password: str = "password"):
        self.uri = uri
        self.username = username
        self.password = password
        self._driver: Optional[Driver] = None

    def connect(self):
        """Establish connection to Neo4j."""
        self._driver = GraphDatabase.driver(
            self.uri,
            auth=(self.username, self.password)
        )
        # Verify connection
        self._driver.verify_connectivity()
        return self

    def close(self):
        """Close database connection."""
        if self._driver:
            self._driver.close()
            self._driver = None

    @contextmanager
    def session(self):
        """Context manager for database sessions."""
        if not self._driver:
            raise RuntimeError("Not connected to Neo4j. Call connect() first.")

        session = self._driver.session()
        try:
            yield session
        finally:
            session.close()

    def init_schema(self):
        """Initialize database schema (constraints and indexes)."""
        with self.session() as session:
            # Constraints
            constraints = [
                "CREATE CONSTRAINT cell_id IF NOT EXISTS FOR (c:Cell) REQUIRE c.id IS UNIQUE",
                "CREATE CONSTRAINT concept_id IF NOT EXISTS FOR (c:Concept) REQUIRE c.id IS UNIQUE",
                "CREATE CONSTRAINT sheet_name IF NOT EXISTS FOR (s:Sheet) REQUIRE s.name IS UNIQUE",
                "CREATE CONSTRAINT model_id IF NOT EXISTS FOR (m:Model) REQUIRE m.id IS UNIQUE",
            ]

            for constraint in constraints:
                try:
                    session.run(constraint)
                except Exception as e:
                    print(f"Constraint creation warning (may already exist): {e}")

            # Indexes
            indexes = [
                "CREATE INDEX cell_sheet_row_col IF NOT EXISTS FOR (c:Cell) ON (c.sheet, c.row, c.col)",
                "CREATE INDEX cell_type IF NOT EXISTS FOR (c:Cell) ON (c.type)",
                "CREATE INDEX concept_name IF NOT EXISTS FOR (c:Concept) ON (c.name)",
            ]

            for index in indexes:
                try:
                    session.run(index)
                except Exception as e:
                    print(f"Index creation warning: {e}")

    def create_cells_batch(self, cells: List[Cell], model_id: str):
        """Create multiple Cell nodes in batch."""
        with self.session() as session:
            # Prepare data for bulk insert
            cell_data = []
            for cell in cells:
                data = cell.to_neo4j_dict()
                data['model_id'] = model_id
                cell_data.append(data)

            # Use UNWIND for efficient batch insert
            query = """
            UNWIND $cells AS cell
            MERGE (c:Cell {id: cell.id})
            SET c = cell
            WITH c, cell
            MATCH (m:Model {id: $model_id})
            MERGE (m)-[:HAS_CELL]->(c)
            """

            # Batch in chunks of 1000
            chunk_size = 1000
            for i in range(0, len(cell_data), chunk_size):
                chunk = cell_data[i:i + chunk_size]
                session.run(query, cells=chunk, model_id=model_id)

    def create_cell_dependencies(self, dependencies: Dict[str, List[str]]):
        """
        Create DEPENDS_ON relationships between cells.

        Args:
            dependencies: Dict mapping cell_id -> list of cell_ids it depends on
        """
        with self.session() as session:
            # Build relationships list
            rels = []
            for target_id, source_ids in dependencies.items():
                for source_id in source_ids:
                    rels.append({
                        'target_id': target_id,
                        'source_id': source_id
                    })

            query = """
            UNWIND $rels AS rel
            MATCH (target:Cell {id: rel.target_id})
            MATCH (source:Cell {id: rel.source_id})
            MERGE (target)-[:DEPENDS_ON]->(source)
            """

            # Batch in chunks
            chunk_size = 1000
            for i in range(0, len(rels), chunk_size):
                chunk = rels[i:i + chunk_size]
                session.run(query, rels=chunk)

    def create_concepts(self, concepts: List[Concept], model_id: str):
        """Create Concept nodes and link to their source cells."""
        with self.session() as session:
            for concept in concepts:
                # Create concept node
                concept_query = """
                MERGE (c:Concept {id: $id})
                SET c.name = $name,
                    c.category = $category,
                    c.description = $description,
                    c.unit = $unit,
                    c.total_value = $total_value,
                    c.time_series = $time_series,
                    c.confidence = $confidence,
                    c.model_id = $model_id
                """

                session.run(
                    concept_query,
                    id=concept.id,
                    name=concept.name,
                    category=concept.category,
                    description=concept.description,
                    unit=concept.unit,
                    total_value=concept.total_value,
                    time_series=concept.time_series,
                    confidence=concept.confidence,
                    model_id=model_id
                )

                # Link to source cells
                for cell_id in concept.source_cells:
                    link_query = """
                    MATCH (concept:Concept {id: $concept_id})
                    MATCH (cell:Cell {id: $cell_id})
                    MERGE (concept)-[:SEMANTIC_PART]->(cell)
                    """
                    session.run(link_query, concept_id=concept.id, cell_id=cell_id)

    def get_cell(self, cell_id: str) -> Optional[Cell]:
        """Get a cell by ID."""
        with self.session() as session:
            result = session.run(
                "MATCH (c:Cell {id: $id}) RETURN c",
                id=cell_id
            )
            record = result.single()
            if record:
                return Cell(**record['c'])
            return None

    def get_cells_by_sheet(self, sheet_name: str, model_id: str) -> List[Cell]:
        """Get all cells in a sheet."""
        with self.session() as session:
            result = session.run(
                """
                MATCH (c:Cell {sheet: $sheet, model_id: $model_id})
                RETURN c ORDER BY c.row, c.col
                """,
                sheet=sheet_name,
                model_id=model_id
            )
            return [Cell(**record['c']) for record in result]

    def get_cell_dependencies(self, cell_id: str) -> List[str]:
        """Get cells that this cell depends on."""
        with self.session() as session:
            result = session.run(
                """
                MATCH (c:Cell {id: $id})-[:DEPENDS_ON]->(dep:Cell)
                RETURN dep.id as dep_id
                """,
                id=cell_id
            )
            return [record['dep_id'] for record in result]

    def get_cell_dependents(self, cell_id: str) -> List[str]:
        """Get cells that depend on this cell (reverse dependencies)."""
        with self.session() as session:
            result = session.run(
                """
                MATCH (c:Cell {id: $id})<-[:DEPENDS_ON]-(dep:Cell)
                RETURN dep.id as dep_id
                """,
                id=cell_id
            )
            return [record['dep_id'] for record in result]

    def update_cell_value(self, cell_id: str, new_value: str):
        """Update a cell's value."""
        with self.session() as session:
            session.run(
                """
                MATCH (c:Cell {id: $id})
                SET c.value = $value, c.last_updated = datetime()
                """,
                id=cell_id,
                value=new_value
            )

    def get_impact_graph(self, cell_id: str, max_depth: int = 10) -> Dict:
        """
        Get the impact graph starting from a cell.
        Returns all cells that would be affected if this cell changes.
        """
        with self.session() as session:
            result = session.run(
                """
                MATCH path = (start:Cell {id: $id})-[:DEPENDS_ON*1..$max_depth]->(affected:Cell)
                RETURN affected.id as cell_id,
                       length(path) as distance,
                       [n in nodes(path) | n.id] as path_nodes
                ORDER BY distance
                """,
                id=cell_id,
                max_depth=max_depth
            )

            impacts = []
            for record in result:
                impacts.append({
                    'cell_id': record['cell_id'],
                    'distance': record['distance'],
                    'path': record['path_nodes']
                })

            return {
                'source_cell': cell_id,
                'affected_cells': impacts,
                'total_affected': len(impacts)
            }

    def create_model(self, model: FinancialModel):
        """Create a financial model node."""
        with self.session() as session:
            session.run(
                """
                MERGE (m:Model {id: $id})
                SET m.name = $name,
                    m.file_name = $file_name,
                    m.upload_time = datetime(),
                    m.status = $status,
                    m.cell_count = $cell_count,
                    m.concept_count = $concept_count
                """,
                id=model.id,
                name=model.name,
                file_name=model.file_name,
                status=model.status,
                cell_count=model.cell_count,
                concept_count=model.concept_count
            )

    def get_model(self, model_id: str) -> Optional[FinancialModel]:
        """Get a model by ID."""
        with self.session() as session:
            result = session.run(
                "MATCH (m:Model {id: $id}) RETURN m",
                id=model_id
            )
            record = result.single()
            if record:
                return FinancialModel(**record['m'])
            return None

    def query_graph(self, cypher: str, parameters: Optional[Dict] = None) -> List[Dict]:
        """Execute a custom Cypher query."""
        with self.session() as session:
            result = session.run(cypher, parameters or {})
            return [record.data() for record in result]

    def clear_model(self, model_id: str):
        """Delete all data for a specific model."""
        with self.session() as session:
            session.run(
                """
                MATCH (m:Model {id: $model_id})
                OPTIONAL MATCH (m)-[:HAS_CELL]->(c:Cell)
                OPTIONAL MATCH (m)-[:HAS_CONCEPT]->(concept:Concept)
                DETACH DELETE c, concept, m
                """,
                model_id=model_id
            )

    def get_statistics(self, model_id: str) -> Dict[str, Any]:
        """Get statistics for a model."""
        with self.session() as session:
            result = session.run(
                """
                MATCH (m:Model {id: $model_id})
                OPTIONAL MATCH (m)-[:HAS_CELL]->(c:Cell)
                OPTIONAL MATCH (c)-[:DEPENDS_ON]->(dep:Cell)
                OPTIONAL MATCH (m)-[:HAS_CONCEPT]->(concept:Concept)
                RETURN
                    count(DISTINCT c) as cell_count,
                    count(DISTINCT dep) as dependency_count,
                    count(DISTINCT concept) as concept_count,
                    avg(c.confidence) as avg_confidence
                """,
                model_id=model_id
            )
            record = result.single()
            return {
                'cell_count': record['cell_count'],
                'dependency_count': record['dependency_count'],
                'concept_count': record['concept_count'],
                'avg_confidence': record['avg_confidence']
            }
