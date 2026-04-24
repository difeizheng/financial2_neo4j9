"""
Concept Aggregator - Heuristic + LLM validation for business concept extraction.
Aggregates Cell nodes into higher-level Concept nodes using rule-based heuristics.
"""
from typing import List, Dict, Optional, Tuple, Set
from collections import defaultdict
import re

from models import Cell, Concept, CellType, RecognitionMethod, SemanticPart


class ConceptRowPattern:
    """Pattern definition for recognizing concept rows."""

    # Row patterns: what columns typically contain in a concept row
    LABEL_COLS = ['A', 'B', 'C']           # Columns that usually contain labels
    VALUE_COLS = ['C', 'D', 'E']           # Columns that usually contain values
    UNIT_COLS = ['D', 'E']                 # Columns that usually contain units
    TIME_SERIES_START = ['E', 'F', 'G']    # Where time series typically start

    # Chinese number patterns for detecting value columns
    NUMBER_PATTERN = re.compile(r'^-?[\d,]+(\.\d+)?$')

    # Unit keywords
    UNIT_KEYWORDS = ['万元', '亿元', '元', '%', '万元/年', 'kWh', 'MW', '天', '年', '月', '个']


class ConceptAggregator:
    """
    Aggregate cells into business concepts using heuristic rules.

    A "concept row" typically looks like:
    Row N: [label] [value] [unit] [time_value_2023] [time_value_2024] ...

    Example from financial model:
    Row 7: 动态总投资(自主) | 973381.77 | 万元 | 100.00 | 150.00 | ...
           [label]          [value]     [unit] [2023]   [2024]
    """

    NUMBER_PATTERN = re.compile(r'^-?[\d,]+(\.\d+)?$')
    UNIT_KEYWORDS = ['万元', '亿元', '元', '%', '万元/年', 'kWh', 'MW', '天', '年', '月', '个']
    YEAR_PATTERN = re.compile(r'20\d{2}')

    def __init__(self, confidence_threshold: float = 0.8):
        self.confidence_threshold = confidence_threshold
        self._year_columns: Dict[str, str] = {}  # col -> year mapping

    def aggregate(self, cells: List[Cell], model_id: Optional[str] = None) -> List[Concept]:
        """
        Main entry: aggregate cells into concepts.

        Returns:
            List of Concept nodes with links to source cells
        """
        concepts: List[Concept] = []

        # Group cells by sheet and row
        sheet_row_groups = self._group_by_sheet_row(cells)

        for (sheet, row), row_cells in sheet_row_groups.items():
            # Try to detect if this row forms a concept
            concept = self._try_create_concept(row_cells, sheet, row, model_id)
            if concept:
                concepts.append(concept)

        return concepts

    def _group_by_sheet_row(self, cells: List[Cell]) -> Dict[Tuple[str, int], List[Cell]]:
        """Group cells by sheet and row."""
        groups = defaultdict(list)
        for cell in cells:
            groups[(cell.sheet, cell.row)].append(cell)
        return groups

    def _try_create_concept(self, row_cells: List[Cell],
                           sheet: str, row: int,
                           model_id: Optional[str]) -> Optional[Concept]:
        """
        Try to create a concept from cells in a row.
        Returns None if row doesn't match concept pattern.
        """
        # Build column -> cell lookup
        col_map = {c.col: c for c in row_cells}

        # Pattern 1: Financial item row (label + value + optional unit + time series)
        concept = self._detect_financial_item(col_map, sheet, row, model_id)
        if concept:
            return concept

        # Pattern 2: Section total row
        concept = self._detect_total_row(col_map, sheet, row, model_id)
        if concept:
            return concept

        # Pattern 3: Parameter row (label + value, no time series)
        concept = self._detect_parameter_row(col_map, sheet, row, model_id)
        if concept:
            return concept

        return None

    def _detect_financial_item(self, col_map: Dict[str, Cell],
                               sheet: str, row: int,
                               model_id: Optional[str]) -> Optional[Concept]:
        """
        Detect financial item pattern: label | value | unit | [time series...]

        Example:
        B7="动态总投资(自主)", C7=973381.77, D7="万元", E7...=time values
        """
        # Find label cell (typically in column A, B, or C)
        label_cell = None
        for col in ['A', 'B', 'C']:
            if col in col_map:
                cell = col_map[col]
                if self._is_label_cell(cell):
                    label_cell = cell
                    break

        if not label_cell:
            return None

        # Find value cell (numeric, typically adjacent to label)
        value_cell = None
        label_col_idx = self._col_to_num(label_cell.col)
        for offset in [1, 2]:
            check_col = self._num_to_col(label_col_idx + offset)
            if check_col in col_map:
                cell = col_map[check_col]
                if self._is_value_cell(cell):
                    value_cell = cell
                    break

        if not value_cell:
            return None

        # Find unit cell (optional)
        unit_cell = None
        value_col_idx = self._col_to_num(value_cell.col)
        for offset in [1, 2]:
            check_col = self._num_to_col(value_col_idx + offset)
            if check_col in col_map:
                cell = col_map[check_col]
                if self._is_unit_cell(cell):
                    unit_cell = cell
                    break

        # Collect time series values
        time_series_cells = []
        start_col = self._num_to_col(value_col_idx + (2 if unit_cell else 1))
        start_col_idx = self._col_to_num(start_col)

        for col_idx in range(start_col_idx, start_col_idx + 30):  # Check up to 30 columns
            col = self._num_to_col(col_idx)
            if col in col_map:
                cell = col_map[col]
                if self._is_time_value_cell(cell):
                    time_series_cells.append(cell)

        # Build concept
        source_cells = [label_cell.id]
        if value_cell:
            source_cells.append(value_cell.id)
        if unit_cell:
            source_cells.append(unit_cell.id)
        for tc in time_series_cells:
            source_cells.append(tc.id)

        # Parse total value
        total_value = self._parse_number(value_cell.value) if value_cell else None

        concept = Concept(
            id=f"concept_{sheet}_{row}_{label_cell.col}",
            model_id=model_id,
            name=label_cell.value or f"Item_{row}",
            category=self._infer_category(sheet, label_cell.value),
            unit=unit_cell.value if unit_cell else None,
            total_value=total_value,
            time_series=len(time_series_cells) > 0,
            confidence=0.9 if unit_cell else 0.8,  # Higher confidence with unit
            aggregation_method=RecognitionMethod.HEURISTIC,
            source_cells=source_cells
        )

        return concept

    def _detect_total_row(self, col_map: Dict[str, Cell],
                         sheet: str, row: int,
                         model_id: Optional[str]) -> Optional[Concept]:
        """
        Detect total/sum row pattern.

        Example:
        B15="合计", C15=sum_value, D15="万元"
        """
        # Look for total keywords in label column
        total_keywords = ['合计', '总计', '小计', 'Total', 'Sum']

        label_cell = None
        for col in ['A', 'B', 'C']:
            if col in col_map:
                cell = col_map[col]
                if cell.value and any(kw in str(cell.value) for kw in total_keywords):
                    label_cell = cell
                    break

        if not label_cell:
            return None

        # Find value cell (must be numeric)
        value_cell = None
        for col in ['C', 'D', 'E']:
            if col in col_map:
                cell = col_map[col]
                if self._is_value_cell(cell):
                    value_cell = cell
                    break

        if not value_cell:
            return None

        source_cells = [label_cell.id, value_cell.id]

        concept = Concept(
            id=f"concept_total_{sheet}_{row}",
            model_id=model_id,
            name=f"{label_cell.value}",
            category="合计",
            unit=None,
            total_value=self._parse_number(value_cell.value),
            time_series=False,
            confidence=0.85,
            aggregation_method=RecognitionMethod.HEURISTIC,
            source_cells=source_cells
        )

        return concept

    def _detect_parameter_row(self, col_map: Dict[str, Cell],
                             sheet: str, row: int,
                             model_id: Optional[str]) -> Optional[Concept]:
        """
        Detect simple parameter row: label | value (no time series)

        Example from 参数输入表:
        B4="工程计划", D4="建设期"
        """
        # In 参数输入表, the pattern is: category | seq | label | value
        if '参数' in sheet:
            b_cell = col_map.get('B')
            d_cell = col_map.get('D')

            if b_cell and d_cell:
                # This is a parameter definition
                category = b_cell.value
                param_name = d_cell.value

                # Find value in column E or F
                value_cell = col_map.get('E') or col_map.get('F')

                source_cells = [b_cell.id, d_cell.id]
                if value_cell:
                    source_cells.append(value_cell.id)

                concept = Concept(
                    id=f"concept_param_{sheet}_{row}",
                    model_id=model_id,
                    name=f"{category}_{param_name}",
                    category=category,
                    unit=None,
                    total_value=self._parse_number(value_cell.value) if value_cell else None,
                    time_series=False,
                    confidence=0.75,
                    aggregation_method=RecognitionMethod.HEURISTIC,
                    source_cells=source_cells
                )

                return concept

        return None

    def _is_label_cell(self, cell: Cell) -> bool:
        """Check if cell is a label (text, not number, not unit)."""
        if not cell.value:
            return False
        val = str(cell.value).strip()
        # Not a pure number
        if self.NUMBER_PATTERN.match(val.replace(',', '')):
            return False
        # Not a unit
        if val in self.UNIT_KEYWORDS:
            return False
        # Has Chinese characters or descriptive text
        return len(val) > 0

    def _is_value_cell(self, cell: Cell) -> bool:
        """Check if cell contains a numeric value."""
        if not cell.value:
            return False
        val = str(cell.value).replace(',', '').strip()
        return self.NUMBER_PATTERN.match(val) is not None

    def _is_unit_cell(self, cell: Cell) -> bool:
        """Check if cell contains a unit."""
        if not cell.value:
            return False
        val = str(cell.value).strip()
        return val in self.UNIT_KEYWORDS

    def _is_time_value_cell(self, cell: Cell) -> bool:
        """Check if cell contains a time series value."""
        # Must be numeric
        if not self._is_value_cell(cell):
            return False
        # And column should be after typical value/unit columns
        col_idx = self._col_to_num(cell.col)
        return col_idx >= 5  # Column E or later

    def _parse_number(self, value: Optional[str]) -> Optional[float]:
        """Parse numeric value from string."""
        if not value:
            return None
        try:
            cleaned = str(value).replace(',', '').replace('万元', '').replace('元', '').strip()
            return float(cleaned)
        except (ValueError, TypeError):
            return None

    def _infer_category(self, sheet: str, label: Optional[str]) -> Optional[str]:
        """Infer category from sheet name and label."""
        category_map = {
            '参数输入表': '参数',
            '资金': '资金筹措',
            '成本': '成本费用',
            '收入': '收入预测',
            '利润': '利润分析',
            '现金流': '现金流量',
            '资产': '资产负债',
        }

        for key, cat in category_map.items():
            if key in sheet:
                return cat

        return sheet if sheet else None

    @staticmethod
    def _col_to_num(col: str) -> int:
        """Convert column letter to number (A=1)."""
        num = 0
        for char in col.upper():
            num = num * 26 + (ord(char) - ord('A') + 1)
        return num

    @staticmethod
    def _num_to_col(num: int) -> str:
        """Convert number to column letter."""
        col = ""
        while num > 0:
            num, remainder = divmod(num - 1, 26)
            col = chr(ord('A') + remainder) + col
        return col


def aggregate_concepts(cells: List[Cell],
                       model_id: Optional[str] = None,
                       confidence_threshold: float = 0.8) -> List[Concept]:
    """Convenience function to aggregate cells into concepts."""
    aggregator = ConceptAggregator(confidence_threshold)
    return aggregator.aggregate(cells, model_id)


# Test
if __name__ == "__main__":
    from models import Cell, CellType

    # Simulate row 7 from example
    test_cells = [
        Cell(id="表1_7_B", sheet="表1-资金筹措及还本付息表", row=7, col="B",
             value="动态总投资(自主投资)", type=CellType.LABEL),
        Cell(id="表1_7_C", sheet="表1-资金筹措及还本付息表", row=7, col="C",
             value="973381.77", type=CellType.VALUE),
        Cell(id="表1_7_D", sheet="表1-资金筹措及还本付息表", row=7, col="D",
             value="万元", type=CellType.UNIT),
        Cell(id="表1_7_E", sheet="表1-资金筹措及还本付息表", row=7, col="E",
             value="100.00", type=CellType.TIME_VALUE, time_period="2023"),
        Cell(id="表1_7_F", sheet="表1-资金筹措及还本付息表", row=7, col="F",
             value="150.00", type=CellType.TIME_VALUE, time_period="2024"),
    ]

    aggregator = ConceptAggregator()
    concepts = aggregator.aggregate(test_cells)

    print(f"Detected {len(concepts)} concepts:")
    for c in concepts:
        print(f"  - {c.name}: {c.total_value} {c.unit} (confidence={c.confidence})")
        print(f"    sources: {c.source_cells}")
