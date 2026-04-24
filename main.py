"""
Main Integration Module.
Orchestrates the complete workflow: parsing, aggregation, persistence, and sync.
"""
from typing import Optional, List, Dict, Any
from pathlib import Path
import uuid
from datetime import datetime

from models import Cell, Concept, FinancialModel
from core.excel_parser import ExcelParser
from core.formula_parser import FormulaParser
from core.concept_aggregator import ConceptAggregator
from core.excel_engine import ExcelCalculationEngine, CalculationManager
from core.change_propagation import ChangePropagationService
from core.consistency_checker import ConsistencyChecker, ComprehensiveConsistencyReport
from services.neo4j_service import Neo4jService
from services.llm_service import get_llm_service
from services.rag_service import RAGService
from config import config


class FinancialKGSystem:
    """
    Main orchestration class for the Financial Knowledge Graph System.
    Coordinates all components for end-to-end workflows.
    """

    def __init__(self, neo4j_uri: Optional[str] = None,
                 neo4j_user: Optional[str] = None,
                 neo4j_password: Optional[str] = None):
        """
        Initialize the system.

        Args:
            neo4j_uri: Neo4j connection URI (default from config)
            neo4j_user: Neo4j username (default from config)
            neo4j_password: Neo4j password (default from config)
        """
        # Database service
        self.neo4j = Neo4jService(
            uri=neo4j_uri or config.NEO4J_URI,
            username=neo4j_user or config.NEO4J_USERNAME,
            password=neo4j_password or config.NEO4J_PASSWORD
        )

        # Parsers
        self.excel_parser = ExcelParser()
        self.formula_parser = FormulaParser()
        self.concept_aggregator = ConceptAggregator(
            confidence_threshold=config.DEFAULT_CONFIDENCE_THRESHOLD
        )

        # Calculation and propagation
        self.calc_manager = CalculationManager(self.neo4j)
        self.propagation_service = ChangePropagationService(self.neo4j)
        self.consistency_checker = ConsistencyChecker(self.neo4j)

        # AI services
        self.llm = get_llm_service()
        self.rag = RAGService(self.neo4j)

        self._connected = False

    def connect(self) -> 'FinancialKGSystem':
        """Connect to Neo4j and initialize schema."""
        if not self._connected:
            self.neo4j.connect()
            self.neo4j.init_schema()
            self._connected = True
        return self

    def close(self):
        """Close connections."""
        self.neo4j.close()
        self._connected = False

    def process_excel(self, file_path: str, model_name: Optional[str] = None,
                     extract_concepts: bool = True,
                     use_llm: bool = False) -> FinancialModel:
        """
        Process an Excel file end-to-end.

        Args:
            file_path: Path to Excel file
            model_name: Optional model name (uses filename if not provided)
            extract_concepts: Whether to extract business concepts
            use_llm: Whether to use LLM for validation

        Returns:
            FinancialModel with all extracted data
        """
        if not self._connected:
            self.connect()

        file_path = Path(file_path)
        if not file_path.exists():
            raise FileNotFoundError(f"File not found: {file_path}")

        # Generate model ID and name
        model_id = str(uuid.uuid4())[:8]
        model_name = model_name or file_path.stem

        # Create model node
        model = FinancialModel(
            id=model_id,
            name=model_name,
            file_name=file_path.name,
            file_path=str(file_path),
            status="parsing",
            upload_time=datetime.now()
        )

        self.neo4j.create_model(model)

        try:
            # Step 1: Parse Excel
            print(f"Step 1/4: Parsing Excel file...")
            cells = self.excel_parser.parse_file(str(file_path), model_id=model_id)
            model.cell_count = len(cells)
            print(f"  [OK] Extracted {len(cells)} cells")

            # Step 2: Extract formulas and dependencies
            print(f"Step 2/4: Extracting dependencies...")
            dependencies = self.excel_parser.get_cell_dependencies(cells)
            print(f"  [OK] Found {len(dependencies)} formula dependencies")

            # Step 3: Save to Neo4j
            print(f"Step 3/4: Saving to Neo4j...")
            self.neo4j.create_cells_batch(cells, model_id)
            self.neo4j.create_cell_dependencies(dependencies)
            print(f"  [OK] Saved to graph database")

            # Step 4: Extract concepts
            concepts = []
            if extract_concepts:
                print(f"Step 4/4: Extracting business concepts...")
                concepts = self.concept_aggregator.aggregate(cells, model_id)

                # LLM validation if enabled
                if use_llm and self.llm.is_available():
                    print(f"  Validating with LLM...")
                    concepts = self._validate_concepts_with_llm(concepts, cells)

                self.neo4j.create_concepts(concepts, model_id)
                model.concept_count = len(concepts)
                print(f"  [OK] Extracted {len(concepts)} concepts")

            # Update model status
            model.status = "parsed"
            self.neo4j.create_model(model)

            print(f"\n[SUCCESS] Model processing complete!")
            print(f"   Model ID: {model_id}")
            print(f"   Cells: {model.cell_count}")
            print(f"   Concepts: {model.concept_count}")

            return model

        except Exception as e:
            model.status = "error"
            self.neo4j.create_model(model)
            raise RuntimeError(f"Failed to process Excel: {e}")

    def _validate_concepts_with_llm(self, concepts: List[Concept],
                                   cells: List[Cell]) -> List[Concept]:
        """Validate low-confidence concepts with LLM."""
        validated = []

        for concept in concepts:
            if concept.confidence < config.DEFAULT_CONFIDENCE_THRESHOLD:
                # Get source cells
                source_cells = [c for c in cells if c.id in concept.source_cells]

                # Validate
                result = self.llm.validate_concept(concept, source_cells)

                if result.is_valid:
                    concept.confidence = result.confidence
                    if result.corrected_name:
                        concept.name = result.corrected_name
                    if result.corrected_category:
                        concept.category = result.corrected_category
                    concept.aggregation_method = RecognitionMethod.LLM

            validated.append(concept)

        return validated

    def modify_parameter(self, file_path: str, model_id: str,
                        cell_id: str, new_value: Any,
                        analyze_impact: bool = True) -> Dict:
        """
        Modify a parameter and trigger recalculation.

        Args:
            file_path: Path to Excel file
            model_id: Model ID
            cell_id: Cell ID to modify (format: "sheet_row_col")
            new_value: New value
            analyze_impact: Whether to analyze impact

        Returns:
            Dict with results
        """
        if not self._connected:
            self.connect()

        # Modify and recalculate
        print(f"Modifying cell {cell_id}...")
        excel_result = self.calc_manager.modify_and_calculate(
            file_path,
            [{'cell_id': cell_id, 'value': new_value}],
            model_id
        )

        result = {
            'cell_id': cell_id,
            'new_value': new_value,
            'changed_cells': len(excel_result.changed_cells),
            'calculation_time_ms': excel_result.calculation_time_ms,
            'success': excel_result.success
        }

        if analyze_impact:
            print(f"Analyzing impact...")
            impact = self.propagation_service.analyze_change(
                file_path, cell_id, new_value, use_excel=True
            )
            result['impact_analysis'] = impact.to_dict()

        return result

    def check_consistency(self, file_path: str, model_id: str,
                         sample_size: Optional[int] = None) -> ComprehensiveConsistencyReport:
        """
        Check consistency between Excel and graph.

        Args:
            file_path: Path to Excel file
            model_id: Model ID
            sample_size: Optional sample size for quick check

        Returns:
            ComprehensiveConsistencyReport
        """
        if not self._connected:
            self.connect()

        return self.consistency_checker.check(
            file_path, model_id, sample_size=sample_size
        )

    def sync_to_graph(self, file_path: str, model_id: str,
                     dry_run: bool = False) -> Dict:
        """
        Synchronize Excel changes to graph.

        Args:
            file_path: Path to Excel file
            model_id: Model ID
            dry_run: If True, only report changes

        Returns:
            Summary of changes
        """
        if not self._connected:
            self.connect()

        return self.consistency_checker.sync_excel_to_graph(
            file_path, model_id, dry_run
        )

    def answer_question(self, question: str, model_id: str) -> str:
        """
        Answer a question about the model.

        Args:
            question: Natural language question
            model_id: Model ID

        Returns:
            Generated answer
        """
        if not self._connected:
            self.connect()

        return self.rag.answer(question, model_id)

    def get_model_statistics(self, model_id: str) -> Dict[str, Any]:
        """Get statistics for a model."""
        if not self._connected:
            self.connect()

        return self.neo4j.get_statistics(model_id)

    def list_models(self) -> List[Dict]:
        """List all models in the system."""
        if not self._connected:
            self.connect()

        query = """
        MATCH (m:Model)
        RETURN m.id as id, m.name as name, m.file_name as file_name,
               m.upload_time as upload_time, m.status as status,
               m.cell_count as cell_count, m.concept_count as concept_count
        ORDER BY m.upload_time DESC
        """

        return self.neo4j.query_graph(query, {})

    def delete_model(self, model_id: str):
        """Delete a model and all associated data."""
        if not self._connected:
            self.connect()

        self.neo4j.clear_model(model_id)
        print(f"Model {model_id} deleted")

    def export_model(self, model_id: str, output_path: str):
        """Export model data to JSON."""
        if not self._connected:
            self.connect()

        # Get all cells
        cells = self.neo4j.query_graph(
            "MATCH (c:Cell {model_id: $model_id}) RETURN c",
            {"model_id": model_id}
        )

        # Get all concepts
        concepts = self.neo4j.query_graph(
            "MATCH (c:Concept {model_id: $model_id}) RETURN c",
            {"model_id": model_id}
        )

        # Get dependencies
        deps = self.neo4j.query_graph(
            """
            MATCH (a:Cell {model_id: $model_id})-[r:DEPENDS_ON]->(b:Cell)
            RETURN a.id as from, b.id as to, r.formula as formula
            """,
            {"model_id": model_id}
        )

        data = {
            'model_id': model_id,
            'exported_at': datetime.now().isoformat(),
            'cells': [c['c'] for c in cells],
            'concepts': [c['c'] for c in concepts],
            'dependencies': deps
        }

        import json
        with open(output_path, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

        print(f"Model exported to {output_path}")

    def __enter__(self):
        self.connect()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.close()
        return False


# Convenience functions
def process_excel(file_path: str, **kwargs) -> FinancialModel:
    """Process an Excel file."""
    with FinancialKGSystem() as system:
        return system.process_excel(file_path, **kwargs)


def analyze_impact(file_path: str, model_id: str,
                  cell_id: str, new_value: Any) -> Dict:
    """Analyze impact of a parameter change."""
    with FinancialKGSystem() as system:
        return system.modify_parameter(
            file_path, model_id, cell_id, new_value, analyze_impact=True
        )


def ask_question(question: str, model_id: str) -> str:
    """Ask a question about a model."""
    with FinancialKGSystem() as system:
        return system.answer_question(question, model_id)


# CLI entry point
if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Financial Knowledge Graph System")
    parser.add_argument("command", choices=["parse", "check", "sync", "list", "delete"])
    parser.add_argument("--file", "-f", help="Excel file path")
    parser.add_argument("--model-id", "-m", help="Model ID")
    parser.add_argument("--cell-id", "-c", help="Cell ID")
    parser.add_argument("--value", "-v", help="New value")
    parser.add_argument("--dry-run", action="store_true", help="Dry run mode")

    args = parser.parse_args()

    if args.command == "parse" and args.file:
        model = process_excel(args.file)
        print(f"Model ID: {model.id}")

    elif args.command == "list":
        with FinancialKGSystem() as system:
            models = system.list_models()
            print(f"Found {len(models)} models:")
            for m in models:
                print(f"  {m['id']}: {m['name']} ({m['cell_count']} cells)")

    elif args.command == "delete" and args.model_id:
        with FinancialKGSystem() as system:
            system.delete_model(args.model_id)

    else:
        parser.print_help()
