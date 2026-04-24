"""
Change Propagation Service.
Tracks and analyzes impact of cell value changes through the dependency graph.
"""
from typing import List, Dict, Set, Optional, Any
from dataclasses import dataclass, field
from collections import defaultdict
import json

from models import Cell, Concept
from services.neo4j_service import Neo4jService
from core.excel_engine import CalculationManager, RecalculationResult


@dataclass
class ImpactNode:
    """Node in the impact tree."""
    cell_id: str
    sheet: str
    col: str
    row: int
    old_value: Any
    new_value: Any
    depth: int = 0
    children: List['ImpactNode'] = field(default_factory=list)
    is_direct: bool = True  # Directly changed vs propagated


@dataclass
class ConceptImpact:
    """Impact on a business concept."""
    concept_id: str
    concept_name: str
    category: Optional[str]
    affected_metrics: List[str] = field(default_factory=list)
    severity: str = "low"  # low/medium/high/critical


@dataclass
class ChangePropagationResult:
    """Complete result of change propagation analysis."""
    source_cell_id: str
    source_sheet: str
    source_col: str
    source_row: int
    old_value: Any
    new_value: Any

    # Impact statistics
    total_affected_cells: int
    max_propagation_depth: int
    affected_sheets: Set[str]

    # Detailed impacts
    cell_impacts: List[ImpactNode] = field(default_factory=list)
    concept_impacts: List[ConceptImpact] = field(default_factory=list)

    # Execution info
    calculation_time_ms: float = 0.0
    excel_result: Optional[RecalculationResult] = None

    def to_dict(self) -> Dict:
        """Convert to dictionary for serialization."""
        return {
            'source': {
                'cell_id': self.source_cell_id,
                'sheet': self.source_sheet,
                'col': self.source_col,
                'row': self.source_row,
                'old_value': str(self.old_value) if self.old_value else None,
                'new_value': str(self.new_value) if self.new_value else None
            },
            'statistics': {
                'total_affected_cells': self.total_affected_cells,
                'max_depth': self.max_propagation_depth,
                'affected_sheets': list(self.affected_sheets),
                'calculation_time_ms': self.calculation_time_ms
            },
            'concept_impacts': [
                {
                    'name': ci.concept_name,
                    'category': ci.category,
                    'severity': ci.severity,
                    'metrics': ci.affected_metrics
                }
                for ci in self.concept_impacts
            ],
            'cell_impacts': self._flatten_impacts(self.cell_impacts)
        }

    def _flatten_impacts(self, nodes: List[ImpactNode], result: List = None) -> List:
        """Flatten impact tree to list."""
        if result is None:
            result = []

        for node in nodes:
            result.append({
                'cell_id': node.cell_id,
                'sheet': node.sheet,
                'position': f"{node.col}{node.row}",
                'old_value': str(node.old_value)[:50] if node.old_value else None,
                'new_value': str(node.new_value)[:50] if node.new_value else None,
                'depth': node.depth,
                'is_direct': node.is_direct
            })
            self._flatten_impacts(node.children, result)

        return result


class ChangePropagationService:
    """
    Service for analyzing change propagation through the knowledge graph.
    Combines Excel calculation with graph traversal for comprehensive analysis.
    """

    def __init__(self, neo4j_service: Neo4jService):
        self.neo4j = neo4j_service
        self.calc_manager = CalculationManager(neo4j_service)

    def analyze_change(self, file_path: str, cell_id: str, new_value: Any,
                      use_excel: bool = True) -> ChangePropagationResult:
        """
        Analyze impact of changing a cell value.

        Args:
            file_path: Path to Excel file
            cell_id: Cell ID (format: "sheet_row_col")
            new_value: New value to set
            use_excel: Whether to use Excel for calculation (vs graph-only)

        Returns:
            ChangePropagationResult with full impact analysis
        """
        # Parse cell ID
        sheet, row, col = self._parse_cell_id(cell_id)

        if use_excel:
            return self._analyze_with_excel(file_path, cell_id, sheet, col, row, new_value)
        else:
            return self._analyze_with_graph(cell_id, sheet, col, row, new_value)

    def _analyze_with_excel(self, file_path: str, cell_id: str,
                           sheet: str, col: str, row: int,
                           new_value: Any) -> ChangePropagationResult:
        """Analyze using Excel calculation engine."""
        # Run Excel calculation
        excel_result = self.calc_manager.analyze_impact(
            file_path, sheet, col, row, new_value
        )

        # Build impact tree
        cell_changes = excel_result.get('changed_cells', [])

        # Group by depth (simplified - actual depth requires dependency tree)
        root_node = ImpactNode(
            cell_id=cell_id,
            sheet=sheet,
            col=col,
            row=row,
            old_value=excel_result.get('old_value'),
            new_value=new_value,
            depth=0,
            is_direct=True
        )

        # Add child nodes
        for change in cell_changes:
            if change['cell_id'] != cell_id:
                child = ImpactNode(
                    cell_id=change['cell_id'],
                    sheet=change['sheet'],
                    col=change.get('col', ''),
                    row=change.get('row', 0),
                    old_value=change.get('old_value'),
                    new_value=change.get('new_value'),
                    depth=1,  # Simplified
                    is_direct=change['sheet'] == sheet
                )
                root_node.children.append(child)

        # Analyze concept impacts
        concept_impacts = self._analyze_concept_impacts(
            [c['cell_id'] for c in cell_changes]
        )

        # Get affected sheets
        affected_sheets = set(c['sheet'] for c in cell_changes)
        affected_sheets.add(sheet)

        return ChangePropagationResult(
            source_cell_id=cell_id,
            source_sheet=sheet,
            source_col=col,
            source_row=row,
            old_value=excel_result.get('old_value'),
            new_value=new_value,
            total_affected_cells=len(cell_changes),
            max_propagation_depth=self._calculate_max_depth(root_node),
            affected_sheets=affected_sheets,
            cell_impacts=[root_node],
            concept_impacts=concept_impacts,
            calculation_time_ms=excel_result.get('calculation_time_ms', 0)
        )

    def _analyze_with_graph(self, cell_id: str, sheet: str, col: str, row: int,
                           new_value: Any) -> ChangePropagationResult:
        """Analyze using only the graph (faster, no Excel needed)."""
        # Get dependent cells from graph
        dependent_ids = self._get_all_dependents(cell_id)

        # Build impact tree via graph traversal
        visited = set()
        root_node = self._build_impact_tree_bfs(cell_id, visited)

        # Analyze concept impacts
        all_affected = [cell_id] + list(dependent_ids)
        concept_impacts = self._analyze_concept_impacts(all_affected)

        # Get affected sheets
        affected_sheets = set()
        for cid in all_affected:
            parts = cid.split('_')
            if len(parts) >= 1:
                affected_sheets.add(parts[0])

        return ChangePropagationResult(
            source_cell_id=cell_id,
            source_sheet=sheet,
            source_col=col,
            source_row=row,
            old_value=None,  # Would need to query from graph
            new_value=new_value,
            total_affected_cells=len(dependent_ids),
            max_propagation_depth=self._calculate_max_depth(root_node),
            affected_sheets=affected_sheets,
            cell_impacts=[root_node],
            concept_impacts=concept_impacts,
            calculation_time_ms=0  # Graph-only is fast
        )

    def _get_all_dependents(self, cell_id: str, max_depth: int = 10) -> Set[str]:
        """Get all cells that depend on this cell using BFS."""
        dependents = set()
        queue = [(cell_id, 0)]
        visited = {cell_id}

        while queue:
            current_id, depth = queue.pop(0)

            if depth >= max_depth:
                continue

            # Query Neo4j for direct dependents
            try:
                direct_deps = self.neo4j.get_cell_dependents(current_id)
                for dep_id in direct_deps:
                    if dep_id not in visited:
                        visited.add(dep_id)
                        dependents.add(dep_id)
                        queue.append((dep_id, depth + 1))
            except Exception as e:
                print(f"Error querying dependents for {current_id}: {e}")

        return dependents

    def _build_impact_tree_bfs(self, root_cell_id: str,
                               visited: Set[str]) -> ImpactNode:
        """Build impact tree using BFS traversal."""
        # Parse root cell info
        sheet, row, col = self._parse_cell_id(root_cell_id)

        root = ImpactNode(
            cell_id=root_cell_id,
            sheet=sheet,
            col=col,
            row=row,
            old_value=None,
            new_value=None,
            depth=0
        )

        queue = [(root, 0)]
        visited.add(root_cell_id)

        while queue:
            parent, depth = queue.pop(0)

            if depth >= 10:  # Max depth
                continue

            try:
                direct_deps = self.neo4j.get_cell_dependents(parent.cell_id)

                for dep_id in direct_deps:
                    if dep_id not in visited:
                        visited.add(dep_id)

                        dep_sheet, dep_row, dep_col = self._parse_cell_id(dep_id)

                        child = ImpactNode(
                            cell_id=dep_id,
                            sheet=dep_sheet,
                            col=dep_col,
                            row=dep_row,
                            old_value=None,
                            new_value=None,
                            depth=depth + 1,
                            is_direct=(dep_sheet == parent.sheet)
                        )

                        parent.children.append(child)
                        queue.append((child, depth + 1))

            except Exception as e:
                print(f"Error building tree at {parent.cell_id}: {e}")

        return root

    def _analyze_concept_impacts(self, affected_cell_ids: List[str]) -> List[ConceptImpact]:
        """Analyze which concepts are affected by cell changes."""
        concept_impacts = []

        # Query Neo4j for concepts containing these cells
        if not affected_cell_ids:
            return concept_impacts

        try:
            query = """
            UNWIND $cell_ids AS cell_id
            MATCH (c:Cell {id: cell_id})-[:SEMANTIC_PART]-(concept:Concept)
            RETURN concept, count(*) as affected_count
            ORDER BY affected_count DESC
            """

            results = self.neo4j.query_graph(query, {"cell_ids": affected_cell_ids[:100]})

            for result in results:
                concept_data = result['concept']
                affected_count = result['affected_count']

                # Determine severity
                if affected_count >= 5:
                    severity = "critical"
                elif affected_count >= 3:
                    severity = "high"
                elif affected_count >= 2:
                    severity = "medium"
                else:
                    severity = "low"

                impact = ConceptImpact(
                    concept_id=concept_data.get('id'),
                    concept_name=concept_data.get('name', 'Unknown'),
                    category=concept_data.get('category'),
                    affected_metrics=[f"{affected_count} cells"],
                    severity=severity
                )
                concept_impacts.append(impact)

        except Exception as e:
            print(f"Error analyzing concept impacts: {e}")

        return concept_impacts

    def _parse_cell_id(self, cell_id: str) -> tuple:
        """Parse cell ID into (sheet, row, col)."""
        # Format: "sheet_row_col" where row is number, col is letter
        parts = cell_id.rsplit('_', 2)

        if len(parts) >= 3:
            # Handle sheet names with underscores
            sheet = '_'.join(parts[:-2])
            row = int(parts[-2])
            col = parts[-1]
            return sheet, row, col

        # Fallback
        return cell_id, 0, ""

    def _calculate_max_depth(self, node: ImpactNode, current_depth: int = 0) -> int:
        """Calculate maximum depth of impact tree."""
        if not node.children:
            return current_depth

        max_child_depth = 0
        for child in node.children:
            child_depth = self._calculate_max_depth(child, current_depth + 1)
            max_child_depth = max(max_child_depth, child_depth)

        return max(max_child_depth, current_depth)

    def get_change_history(self, model_id: str, limit: int = 50) -> List[Dict]:
        """Get history of changes for a model."""
        # This would query a change log table in SQLite
        # For now, return placeholder
        return []

    def export_impact_report(self, result: ChangePropagationResult,
                            format: str = "json") -> str:
        """Export impact analysis to file."""
        if format == "json":
            return json.dumps(result.to_dict(), ensure_ascii=False, indent=2)
        elif format == "markdown":
            return self._to_markdown(result)
        else:
            raise ValueError(f"Unsupported format: {format}")

    def _to_markdown(self, result: ChangePropagationResult) -> str:
        """Convert result to markdown report."""
        lines = [
            "# 变更影响分析报告",
            "",
            f"## 变更信息",
            f"- **源单元格**: {result.source_cell_id}",
            f"- **新值**: {result.new_value}",
            f"- **旧值**: {result.old_value}",
            "",
            f"## 影响统计",
            f"- **受影响单元格数**: {result.total_affected_cells}",
            f"- **最大传播深度**: {result.max_propagation_depth}",
            f"- **受影响工作表**: {', '.join(result.affected_sheets)}",
            f"- **计算耗时**: {result.calculation_time_ms:.2f} ms",
            "",
            "## 受影响业务概念",
        ]

        for ci in result.concept_impacts:
            lines.append(f"- **{ci.concept_name}** ({ci.category or '无分类'}) - 严重程度: {ci.severity}")

        lines.extend(["", "## 详细变更", ""])

        for cell in result.cell_impacts:
            lines.extend(self._format_impact_tree(cell, 0))

        return '\n'.join(lines)

    def _format_impact_tree(self, node: ImpactNode, depth: int) -> List[str]:
        """Format impact tree as markdown list."""
        indent = "  " * depth
        value_change = f"{node.old_value} → {node.new_value}" if node.old_value else str(node.new_value)

        lines = [f"{indent}- {node.cell_id}: {value_change}"]

        for child in node.children:
            lines.extend(self._format_impact_tree(child, depth + 1))

        return lines


# Convenience function
def analyze_change_impact(file_path: str, cell_id: str, new_value: Any,
                         neo4j_service: Neo4jService,
                         use_excel: bool = True) -> ChangePropagationResult:
    """Analyze impact of a cell change."""
    service = ChangePropagationService(neo4j_service)
    return service.analyze_change(file_path, cell_id, new_value, use_excel)
