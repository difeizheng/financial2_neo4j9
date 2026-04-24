"""
Consistency Checker - Validates alignment between Excel and Neo4j graph data.
Provides detailed mismatch reports and synchronization utilities.
"""
from typing import Dict, List, Optional, Any
from dataclasses import dataclass, field
from pathlib import Path
import json
from datetime import datetime

import openpyxl

from models import Cell, ConsistencyReport
from services.neo4j_service import Neo4jService


@dataclass
class MismatchDetail:
    """Details of a single mismatch."""
    cell_id: str
    sheet: str
    col: str
    row: int
    excel_value: Optional[str]
    graph_value: Optional[str]
    mismatch_type: str  # 'value_mismatch', 'missing_in_graph', 'missing_in_excel'
    severity: str = "high"  # high/medium/low
    description: str = ""


@dataclass
class FormulaValidationResult:
    """Result of formula validation."""
    cell_id: str
    excel_formula: Optional[str]
    graph_formula: Optional[str]
    matches: bool
    normalized_excel: Optional[str] = None
    normalized_graph: Optional[str] = None


@dataclass
class ComprehensiveConsistencyReport:
    """Extended consistency report with detailed analysis."""
    # Timing
    check_time: datetime
    duration_ms: float

    # Model info
    model_id: str
    file_path: str

    # Summary
    total_excel_cells: int
    total_graph_cells: int
    matched_cells: int
    mismatched_cells: int
    missing_in_graph: int
    missing_in_excel: int
    formula_mismatches: int

    # Details
    mismatches: List[MismatchDetail] = field(default_factory=list)
    formula_validations: List[FormulaValidationResult] = field(default_factory=list)

    # Analysis
    mismatch_by_sheet: Dict[str, int] = field(default_factory=dict)
    mismatch_by_type: Dict[str, int] = field(default_factory=dict)

    # Recommendations
    recommendations: List[str] = field(default_factory=list)

    @property
    def is_consistent(self) -> bool:
        """Check if data is fully consistent."""
        return (self.mismatched_cells == 0 and
                self.missing_in_graph == 0 and
                self.missing_in_excel == 0 and
                self.formula_mismatches == 0)

    @property
    def consistency_percentage(self) -> float:
        """Calculate overall consistency percentage."""
        total = self.total_excel_cells + self.total_graph_cells
        if total == 0:
            return 100.0
        consistent = (self.matched_cells * 2)
        return (consistent / total) * 100

    def to_dict(self) -> Dict[str, Any]:
        """Convert to dictionary."""
        return {
            'check_time': self.check_time.isoformat(),
            'duration_ms': self.duration_ms,
            'model_id': self.model_id,
            'file_path': self.file_path,
            'summary': {
                'total_excel_cells': self.total_excel_cells,
                'total_graph_cells': self.total_graph_cells,
                'matched_cells': self.matched_cells,
                'mismatched_cells': self.mismatched_cells,
                'missing_in_graph': self.missing_in_graph,
                'missing_in_excel': self.missing_in_excel,
                'formula_mismatches': self.formula_mismatches,
                'is_consistent': self.is_consistent,
                'consistency_percentage': round(self.consistency_percentage, 2)
            },
            'analysis': {
                'by_sheet': self.mismatch_by_sheet,
                'by_type': self.mismatch_by_type
            },
            'mismatches': [
                {
                    'cell_id': m.cell_id,
                    'position': f"{m.sheet}!{m.col}{m.row}",
                    'excel_value': str(m.excel_value)[:100] if m.excel_value else None,
                    'graph_value': str(m.graph_value)[:100] if m.graph_value else None,
                    'type': m.mismatch_type,
                    'severity': m.severity
                }
                for m in self.mismatches[:100]  # Limit to 100
            ],
            'recommendations': self.recommendations
        }


class ConsistencyChecker:
    """
    Validates consistency between Excel file and Neo4j graph data.
    Performs comprehensive checks on values, formulas, and structure.
    """

    def __init__(self, neo4j_service: Neo4jService):
        self.neo4j = neo4j_service

    def check(self, file_path: str, model_id: str,
             check_formulas: bool = True,
             sample_size: Optional[int] = None) -> ComprehensiveConsistencyReport:
        """
        Run full consistency check.

        Args:
            file_path: Path to Excel file
            model_id: Model ID in Neo4j
            check_formulas: Also validate formula consistency
            sample_size: Limit to N cells for quick check (None for full)

        Returns:
            ComprehensiveConsistencyReport
        """
        import time

        start_time = time.time()

        # Load Excel data
        excel_data = self._load_excel_data(file_path, sample_size)

        # Load graph data
        graph_data = self._load_graph_data(model_id, sample_size)

        # Compare
        mismatches = self._compare_data(excel_data, graph_data)

        # Validate formulas
        formula_validations = []
        if check_formulas:
            formula_validations = self._validate_formulas(excel_data, graph_data)

        # Build report
        duration_ms = (time.time() - start_time) * 1000

        report = self._build_report(
            excel_data=excel_data,
            graph_data=graph_data,
            mismatches=mismatches,
            formula_validations=formula_validations,
            model_id=model_id,
            file_path=file_path,
            duration_ms=duration_ms
        )

        return report

    def _load_excel_data(self, file_path: str,
                        sample_size: Optional[int] = None) -> Dict[str, Dict]:
        """Load current state from Excel file."""
        data = {}

        wb = openpyxl.load_workbook(file_path, data_only=False)

        cell_count = 0
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]

            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        col_letter = self._num_to_col(cell.column)
                        cell_id = f"{sheet_name}_{cell.row}_{col_letter}"

                        data[cell_id] = {
                            'sheet': sheet_name,
                            'row': cell.row,
                            'col': col_letter,
                            'value': str(cell.value),
                            'formula': cell.value if isinstance(cell.value, str) and cell.value.startswith('=') else None
                        }

                        cell_count += 1
                        if sample_size and cell_count >= sample_size:
                            break

                if sample_size and cell_count >= sample_size:
                    break

        wb.close()
        return data

    def _load_graph_data(self, model_id: str,
                        sample_size: Optional[int] = None) -> Dict[str, Dict]:
        """Load current state from Neo4j graph."""
        # Query Neo4j for cells
        query = """
        MATCH (m:Model {id: $model_id})-[:HAS_CELL]->(c:Cell)
        RETURN c.id as id, c.value as value, c.formula_raw as formula,
               c.sheet as sheet, c.row as row, c.col as col
        """

        if sample_size:
            query += f" LIMIT {sample_size}"

        try:
            results = self.neo4j.query_graph(query, {"model_id": model_id})

            data = {}
            for result in results:
                cell_id = result.get('id')
                if cell_id:
                    data[cell_id] = {
                        'value': result.get('value'),
                        'formula': result.get('formula'),
                        'sheet': result.get('sheet'),
                        'row': result.get('row'),
                        'col': result.get('col')
                    }

            return data

        except Exception as e:
            print(f"Error loading graph data: {e}")
            return {}

    def _compare_data(self, excel_data: Dict, graph_data: Dict) -> List[MismatchDetail]:
        """Compare Excel and graph data."""
        mismatches = []

        # Check for mismatches and missing in graph
        for cell_id, excel_cell in excel_data.items():
            graph_cell = graph_data.get(cell_id)

            if graph_cell is None:
                mismatches.append(MismatchDetail(
                    cell_id=cell_id,
                    sheet=excel_cell['sheet'],
                    col=excel_cell['col'],
                    row=excel_cell['row'],
                    excel_value=excel_cell['value'],
                    graph_value=None,
                    mismatch_type='missing_in_graph',
                    severity='medium',
                    description=f"Cell exists in Excel but not in graph"
                ))
            elif not self._values_equal(excel_cell['value'], graph_cell['value']):
                mismatches.append(MismatchDetail(
                    cell_id=cell_id,
                    sheet=excel_cell['sheet'],
                    col=excel_cell['col'],
                    row=excel_cell['row'],
                    excel_value=excel_cell['value'],
                    graph_value=graph_cell['value'],
                    mismatch_type='value_mismatch',
                    severity='high',
                    description=f"Value mismatch: '{excel_cell['value']}' vs '{graph_cell['value']}'"
                ))

        # Check for missing in Excel
        for cell_id in graph_data:
            if cell_id not in excel_data:
                graph_cell = graph_data[cell_id]
                mismatches.append(MismatchDetail(
                    cell_id=cell_id,
                    sheet=graph_cell['sheet'],
                    col=graph_cell['col'],
                    row=graph_cell['row'],
                    excel_value=None,
                    graph_value=graph_cell['value'],
                    mismatch_type='missing_in_excel',
                    severity='low',
                    description=f"Cell exists in graph but not in Excel"
                ))

        return mismatches

    def _values_equal(self, v1: Optional[str], v2: Optional[str]) -> bool:
        """Check if two values are equal (with type coercion)."""
        if v1 == v2:
            return True

        if v1 is None or v2 is None:
            return False

        # Try numeric comparison
        try:
            n1 = float(str(v1).replace(',', ''))
            n2 = float(str(v2).replace(',', ''))
            return abs(n1 - n2) < 0.0001  # Allow small floating point differences
        except (ValueError, TypeError):
            pass

        # String comparison (normalized)
        return str(v1).strip() == str(v2).strip()

    def _validate_formulas(self, excel_data: Dict,
                          graph_data: Dict) -> List[FormulaValidationResult]:
        """Validate formula consistency."""
        validations = []

        for cell_id, excel_cell in excel_data.items():
            if excel_cell.get('formula'):
                graph_cell = graph_data.get(cell_id)

                if graph_cell:
                    excel_formula = excel_cell['formula']
                    graph_formula = graph_cell.get('formula')

                    # Normalize formulas for comparison
                    norm_excel = self._normalize_formula(excel_formula)
                    norm_graph = self._normalize_formula(graph_formula) if graph_formula else None

                    validations.append(FormulaValidationResult(
                        cell_id=cell_id,
                        excel_formula=excel_formula,
                        graph_formula=graph_formula,
                        matches=norm_excel == norm_graph,
                        normalized_excel=norm_excel,
                        normalized_graph=norm_graph
                    ))

        return validations

    def _normalize_formula(self, formula: Optional[str]) -> Optional[str]:
        """Normalize formula for comparison."""
        if not formula:
            return None

        # Remove leading =
        normalized = formula.lstrip('=')

        # Remove spaces
        normalized = normalized.replace(' ', '')

        # Convert to uppercase
        normalized = normalized.upper()

        return normalized

    def _build_report(self, excel_data: Dict, graph_data: Dict,
                     mismatches: List[MismatchDetail],
                     formula_validations: List[FormulaValidationResult],
                     model_id: str, file_path: str,
                     duration_ms: float) -> ComprehensiveConsistencyReport:
        """Build comprehensive report."""
        # Count by type
        mismatch_by_type = {}
        mismatch_by_sheet = {}
        formula_mismatches = sum(1 for v in formula_validations if not v.matches)

        for m in mismatches:
            # By type
            mismatch_by_type[m.mismatch_type] = mismatch_by_type.get(m.mismatch_type, 0) + 1

            # By sheet
            mismatch_by_sheet[m.sheet] = mismatch_by_sheet.get(m.sheet, 0) + 1

        # Generate recommendations
        recommendations = self._generate_recommendations(
            mismatches, formula_validations, mismatch_by_type
        )

        return ComprehensiveConsistencyReport(
            check_time=datetime.now(),
            duration_ms=duration_ms,
            model_id=model_id,
            file_path=file_path,
            total_excel_cells=len(excel_data),
            total_graph_cells=len(graph_data),
            matched_cells=len(excel_data) - len([m for m in mismatches if m.mismatch_type == 'value_mismatch']),
            mismatched_cells=len([m for m in mismatches if m.mismatch_type == 'value_mismatch']),
            missing_in_graph=len([m for m in mismatches if m.mismatch_type == 'missing_in_graph']),
            missing_in_excel=len([m for m in mismatches if m.mismatch_type == 'missing_in_excel']),
            formula_mismatches=formula_mismatches,
            mismatches=mismatches,
            formula_validations=formula_validations,
            mismatch_by_sheet=mismatch_by_sheet,
            mismatch_by_type=mismatch_by_type,
            recommendations=recommendations
        )

    def _generate_recommendations(self, mismatches: List[MismatchDetail],
                                 formula_validations: List[FormulaValidationResult],
                                 mismatch_by_type: Dict[str, int]) -> List[str]:
        """Generate actionable recommendations."""
        recommendations = []

        if mismatch_by_type.get('missing_in_graph', 0) > 0:
            count = mismatch_by_type['missing_in_graph']
            recommendations.append(
                f"发现 {count} 个单元格存在于Excel但未导入图谱。建议重新运行Excel解析流程。"
            )

        if mismatch_by_type.get('value_mismatch', 0) > 0:
            count = mismatch_by_type['value_mismatch']
            recommendations.append(
                f"发现 {count} 个单元格数值不一致。这可能是由于模型重算后未同步到图谱。建议运行同步流程。"
            )

        if len(formula_validations) > 0 and sum(1 for v in formula_validations if not v.matches) > 0:
            recommendations.append(
                "发现公式不匹配。建议检查公式解析逻辑，确保所有引用类型（包括跨sheet引用）正确解析。"
            )

        if not recommendations:
            recommendations.append("数据一致性良好。未发现显著差异。")

        return recommendations

    def sync_excel_to_graph(self, file_path: str, model_id: str,
                           dry_run: bool = True) -> Dict:
        """
        Synchronize Excel changes to graph.

        Args:
            file_path: Path to Excel file
            model_id: Model ID
            dry_run: If True, only report what would change

        Returns:
            Summary of changes
        """
        # Run consistency check
        report = self.check(file_path, model_id, check_formulas=False)

        changes = {
            'cells_to_update': [],
            'cells_to_add': [],
            'cells_to_remove': [],
            'dry_run': dry_run
        }

        for mismatch in report.mismatches:
            if mismatch.mismatch_type == 'value_mismatch':
                changes['cells_to_update'].append({
                    'cell_id': mismatch.cell_id,
                    'old_value': mismatch.graph_value,
                    'new_value': mismatch.excel_value
                })
            elif mismatch.mismatch_type == 'missing_in_graph':
                changes['cells_to_add'].append({
                    'cell_id': mismatch.cell_id,
                    'value': mismatch.excel_value
                })
            elif mismatch.mismatch_type == 'missing_in_excel':
                changes['cells_to_remove'].append({
                    'cell_id': mismatch.cell_id,
                    'value': mismatch.graph_value
                })

        if not dry_run:
            # Apply changes to Neo4j
            for update in changes['cells_to_update']:
                try:
                    self.neo4j.update_cell_value(
                        update['cell_id'],
                        str(update['new_value'])
                    )
                except Exception as e:
                    print(f"Failed to update {update['cell_id']}: {e}")

        return changes

    @staticmethod
    def _num_to_col(num: int) -> str:
        """Convert column number to letter."""
        col = ""
        while num > 0:
            num, remainder = divmod(num - 1, 26)
            col = chr(ord('A') + remainder) + col
        return col


# Convenience functions
def check_consistency(file_path: str, model_id: str,
                     neo4j_service: Neo4jService,
                     sample_size: Optional[int] = None) -> ComprehensiveConsistencyReport:
    """Run consistency check."""
    checker = ConsistencyChecker(neo4j_service)
    return checker.check(file_path, model_id, sample_size=sample_size)


def export_report(report: ComprehensiveConsistencyReport,
                 output_path: str, format: str = "json"):
    """Export report to file."""
    if format == "json":
        with open(output_path, 'w', encoding='utf-8') as f:
            json.dump(report.to_dict(), f, ensure_ascii=False, indent=2)
    elif format == "markdown":
        # Generate markdown report
        md = generate_markdown_report(report)
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(md)


def generate_markdown_report(report: ComprehensiveConsistencyReport) -> str:
    """Generate markdown report."""
    lines = [
        "# 数据一致性检查报告",
        "",
        f"**检查时间**: {report.check_time.strftime('%Y-%m-%d %H:%M:%S')}",
        f"**检查耗时**: {report.duration_ms:.2f} ms",
        f"**模型ID**: {report.model_id}",
        f"**文件路径**: {report.file_path}",
        "",
        "## 摘要",
        "",
        f"| 指标 | 数值 |",
        f"|:---|---:|",
        f"| Excel单元格数 | {report.total_excel_cells} |",
        f"| 图谱单元格数 | {report.total_graph_cells} |",
        f"| 匹配单元格数 | {report.matched_cells} |",
        f"| 数值不匹配 | {report.mismatched_cells} |",
        f"| Excel中缺失 | {report.missing_in_excel} |",
        f"| 图谱中缺失 | {report.missing_in_graph} |",
        f"| 公式不匹配 | {report.formula_mismatches} |",
        f"| **一致性** | {report.consistency_percentage:.1f}% |",
        "",
        "## 按Sheet统计",
        "",
    ]

    for sheet, count in report.mismatch_by_sheet.items():
        lines.append(f"- **{sheet}**: {count} 个差异")

    lines.extend(["", "## 建议", ""])
    for rec in report.recommendations:
        lines.append(f"- {rec}")

    lines.extend(["", "## 详细差异", ""])
    for m in report.mismatches[:50]:  # Limit to 50
        lines.append(f"### {m.cell_id}")
        lines.append(f"- 位置: {m.sheet}!{m.col}{m.row}")
        lines.append(f"- 类型: {m.mismatch_type}")
        lines.append(f"- Excel: {str(m.excel_value)[:100]}")
        lines.append(f"- 图谱: {str(m.graph_value)[:100]}")
        lines.append(f"- 严重程度: {m.severity}")
        lines.append("")

    return '\n'.join(lines)
