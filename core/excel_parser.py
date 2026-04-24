"""
Excel Parser for Financial Knowledge Graph System.
Extracts all non-empty cells with formulas, handles merged cells,
infers semantic types using heuristics.
"""
import re
from typing import List, Dict, Optional, Tuple, Any
from pathlib import Path
import openpyxl
from openpyxl.cell.cell import Cell as OpenpyxlCell
from openpyxl.worksheet.worksheet import Worksheet

from models import Cell, CellType, RecognitionMethod
from core.formula_parser import FormulaParser


class ExcelParser:
    """
    Parse Excel files and extract cell data for knowledge graph.
    Handles formulas, merged cells, and semantic type inference.
    """

    # Patterns for semantic type detection
    YEAR_PATTERN = re.compile(r'20\d{2}')  # 2023, 2024, etc.
    UNIT_PATTERN = re.compile(r'(万元|亿元|元|美元|%|万元/年|万元/月|kWh|MW|GW|天|年|月)')
    NUMBER_PATTERN = re.compile(r'^-?[\d,]+(\.\d+)?$')

    # Keywords for classification
    TOTAL_KEYWORDS = ['合计', '总计', '小计', 'sum', 'total', '小計']
    SECTION_KEYWORDS = ['工程计划', '投资', '成本', '费用', '收入', '利润', '现金流']

    def __init__(self):
        self.formula_parser = FormulaParser()
        self._merged_cells_map: Dict[str, str] = {}  # Maps merged cell to main cell

    def parse_file(self, file_path: str, model_id: Optional[str] = None) -> List[Cell]:
        """
        Parse an Excel file and return all non-empty cells.

        Args:
            file_path: Path to Excel file
            model_id: Optional model identifier to associate with cells

        Returns:
            List of Cell objects
        """
        file_path = Path(file_path)
        if not file_path.exists():
            raise FileNotFoundError(f"Excel file not found: {file_path}")

        wb = openpyxl.load_workbook(file_path, data_only=False)

        all_cells: List[Cell] = []

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            sheet_cells = self._parse_sheet(ws, sheet_name, model_id)
            all_cells.extend(sheet_cells)

        wb.close()

        # Post-processing: infer row/column categories
        self._infer_categories(all_cells)

        return all_cells

    def _parse_sheet(self, ws: Worksheet, sheet_name: str, model_id: Optional[str]) -> List[Cell]:
        """Parse a single worksheet."""
        cells: List[Cell] = []

        # Build merged cells map
        self._build_merged_map(ws, sheet_name)

        # Detect header rows (first 3 rows typically contain headers)
        header_info = self._detect_headers(ws)

        for row in ws.iter_rows():
            for cell in row:
                if self._should_skip_cell(cell):
                    continue

                cell_obj = self._create_cell(cell, sheet_name, model_id, header_info)
                if cell_obj:
                    cells.append(cell_obj)

        return cells

    def _build_merged_map(self, ws: Worksheet, sheet_name: str):
        """Build a map of merged cells to their main cell."""
        self._merged_cells_map = {}

        for merged_range in ws.merged_cells.ranges:
            # Get the top-left cell (the one with the value)
            min_row, min_col, max_row, max_col = (
                merged_range.min_row,
                merged_range.min_col,
                merged_range.max_row,
                merged_range.max_col
            )

            main_cell_id = f"{sheet_name}_{min_row}_{self._num_to_col(min_col)}"

            # Map all cells in the range to the main cell
            for row in range(min_row, max_row + 1):
                for col in range(min_col, max_col + 1):
                    cell_id = f"{sheet_name}_{row}_{self._num_to_col(col)}"
                    self._merged_cells_map[cell_id] = main_cell_id

    def _should_skip_cell(self, cell: OpenpyxlCell) -> bool:
        """Determine if a cell should be skipped (empty or redundant)."""
        # Skip None values
        if cell.value is None or cell.value == '':
            return True

        # Skip if this is part of a merged cell but not the main cell
        # (We'll handle merged cells by creating one node with merged range info)

        return False

    def _create_cell(self, cell: OpenpyxlCell, sheet_name: str,
                     model_id: Optional[str], header_info: Dict) -> Optional[Cell]:
        """Create a Cell object from openpyxl cell."""
        row = cell.row
        col = self._num_to_col(cell.column)
        cell_id = f"{sheet_name}_{row}_{col}"

        # Get value and formula
        value = str(cell.value) if cell.value is not None else None
        formula = cell.value if isinstance(cell.value, str) and cell.value.startswith('=') else None

        # If data_only=True was used, we can't get formulas directly
        # So we check if it looks like a calculated value might have formula

        # Determine data type
        data_type = self._get_data_type(cell)

        # Infer cell type using heuristics
        cell_type = self._infer_cell_type(cell, value, row, header_info)

        # Check if merged
        is_merged = cell_id in self._merged_cells_map
        merge_range = None
        if is_merged:
            # Find merge range by looking up this cell
            for merged_range in cell.parent.merged_cells.ranges:
                if (merged_range.min_row <= row <= merged_range.max_row and
                    merged_range.min_col <= cell.column <= merged_range.max_col):
                    merge_range = f"{self._num_to_col(merged_range.min_col)}{merged_range.min_row}:{self._num_to_col(merged_range.max_col)}{merged_range.max_row}"
                    break

        # Detect time period for time_value cells
        time_period = None
        if cell_type == CellType.TIME_VALUE:
            time_period = self._extract_time_period(cell, header_info)

        return Cell(
            id=cell_id,
            model_id=model_id,
            sheet=sheet_name,
            row=row,
            col=col,
            value=value,
            formula_raw=formula,
            data_type=data_type,
            type=cell_type,
            is_head=self._is_header_row(row, header_info),
            row_category=None,  # Will be inferred in post-processing
            col_category=None,  # Will be inferred in post-processing
            time_period=time_period,
            confidence=1.0 if cell_type != CellType.UNKNOWN else 0.5,
            recognition_method=RecognitionMethod.HEURISTIC,
            is_merged=is_merged,
            merge_range=merge_range,
            original_address=f"{sheet_name}!{col}{row}"
        )

    def _detect_headers(self, ws: Worksheet) -> Dict:
        """
        Detect header rows and columns in the sheet.
        Returns dict with header information.
        """
        header_info = {
            'header_rows': set(),
            'year_columns': {},  # col_letter -> year
            'category_rows': {},  # row_num -> category name
        }

        # Check first 5 rows for headers
        for row_idx in range(1, min(6, ws.max_row + 1)):
            row = ws[row_idx]
            for cell in row:
                if cell.value is not None:
                    cell_value_str = str(cell.value)
                    # Check for year in cell (as string or number)
                    year_match = self.YEAR_PATTERN.search(cell_value_str)
                    if year_match:
                        header_info['header_rows'].add(row_idx)
                        col_letter = self._num_to_col(cell.column)
                        header_info['year_columns'][col_letter] = year_match.group()

        return header_info

    def _infer_cell_type(self, cell: OpenpyxlCell, value: Optional[str],
                         row: int, header_info: Dict) -> CellType:
        """Infer semantic type of cell using heuristics."""
        if not value:
            return CellType.UNKNOWN

        val_str = str(value).strip()

        # Check if header row
        if row in header_info.get('header_rows', set()):
            return CellType.HEAD

        # Check for section headers (merged cells in early rows)
        if cell.parent.merged_cells and row <= 3:
            for merged_range in cell.parent.merged_cells.ranges:
                if merged_range.min_row == row and cell.row == row:
                    return CellType.SECTION_HEADER

        # Check for total row
        if any(kw in val_str for kw in self.TOTAL_KEYWORDS):
            return CellType.TOTAL_ROW

        # Check if it's a number
        is_number = self.NUMBER_PATTERN.match(val_str.replace(',', '')) is not None

        # Check for unit (usually follows a value)
        if self.UNIT_PATTERN.match(val_str) and not is_number:
            return CellType.UNIT

        # Check for time value (number in year column)
        col_letter = self._num_to_col(cell.column)
        if is_number and col_letter in header_info.get('year_columns', {}):
            return CellType.TIME_VALUE

        # Check for value (standalone number)
        if is_number:
            return CellType.VALUE

        # Check for label (text that describes something)
        if len(val_str) > 0 and not is_number:
            # If this looks like a parameter name
            if any(kw in val_str for kw in self.SECTION_KEYWORDS):
                return CellType.ITEM_LABEL
            return CellType.LABEL

        return CellType.UNKNOWN

    def _extract_time_period(self, cell: OpenpyxlCell, header_info: Dict) -> Optional[str]:
        """Extract year/time period for time_value cells."""
        col_letter = self._num_to_col(cell.column)
        return header_info.get('year_columns', {}).get(col_letter)

    def _is_header_row(self, row: int, header_info: Dict) -> bool:
        """Check if row is a header row."""
        return row in header_info.get('header_rows', set())

    def _get_data_type(self, cell: OpenpyxlCell) -> str:
        """Determine data type of cell value."""
        value = cell.value

        if value is None:
            return "null"
        if isinstance(value, bool):
            return "boolean"
        if isinstance(value, (int, float)):
            return "number"
        if isinstance(value, str):
            if value.startswith('='):
                return "formula"
            return "string"

        return "unknown"

    def _infer_categories(self, cells: List[Cell]):
        """
        Post-processing: infer row and column categories.
        Uses heuristics to group cells into logical categories.
        """
        # Group by sheet and row
        by_sheet_row: Dict[Tuple[str, int], List[Cell]] = {}
        for cell in cells:
            key = (cell.sheet, cell.row)
            if key not in by_sheet_row:
                by_sheet_row[key] = []
            by_sheet_row[key].append(cell)

        # Infer row categories from section headers and item labels
        for (sheet, row), row_cells in by_sheet_row.items():
            # Find section header for this row
            section_header = None
            for c in row_cells:
                if c.type == CellType.SECTION_HEADER:
                    section_header = c.value
                    break
                if c.type == CellType.ITEM_LABEL:
                    # Use item label as category hint
                    pass

            if section_header:
                for c in row_cells:
                    c.row_category = section_header

        # Group by sheet and column for column categories
        by_sheet_col: Dict[Tuple[str, str], List[Cell]] = {}
        for cell in cells:
            key = (cell.sheet, cell.col)
            if key not in by_sheet_col:
                by_sheet_col[key] = []
            by_sheet_col[key].append(cell)

        # Infer column categories from header cells
        for (sheet, col), col_cells in by_sheet_col.items():
            header_cell = None
            for c in col_cells:
                if c.is_head or c.type == CellType.HEAD:
                    header_cell = c
                    break

            if header_cell:
                for c in col_cells:
                    c.col_category = header_cell.value

    @staticmethod
    def _num_to_col(num: int) -> str:
        """Convert column number to letter (1 -> A, 27 -> AA)."""
        col = ""
        while num > 0:
            num, remainder = divmod(num - 1, 26)
            col = chr(ord('A') + remainder) + col
        return col

    def get_cell_dependencies(self, cells: List[Cell]) -> Dict[str, List[str]]:
        """
        Extract dependency graph from cell formulas.

        Returns:
            Dict mapping cell_id -> list of cell_ids it depends on
        """
        dependencies: Dict[str, List[str]] = {}

        for cell in cells:
            if not cell.formula_raw:
                continue

            parsed = self.formula_parser.parse(cell.formula_raw, cell.sheet)
            if parsed.is_valid:
                deps = [ref.cell_id for ref in parsed.cell_refs]
                dependencies[cell.id] = deps

        return dependencies


def parse_excel(file_path: str, model_id: Optional[str] = None) -> List[Cell]:
    """Convenience function to parse Excel file."""
    parser = ExcelParser()
    return parser.parse_file(file_path, model_id)


# Test with sample data
if __name__ == "__main__":
    import json

    # Test with the provided node.json structure
    sample_data = [
        {
            "id": "参数输入表_3_B",
            "value": "类别",
            "sheet": "参数输入表",
            "is_head": True,
            "row": 3, "col": "B"
        },
        {
            "id": "参数输入表_4_B",
            "value": "工程计划",
            "sheet": "参数输入表",
            "is_head": False,
            "row_category": "工程计划",
            "row": 4, "col": "B"
        },
        {
            "id": "参数输入表_4_D",
            "value": "建设期",
            "sheet": "参数输入表",
            "row_category": "工程计划",
            "row": 4, "col": "D"
        }
    ]

    print("Sample data validation:")
    for data in sample_data:
        try:
            cell = Cell(**data)
            print(f"✓ {cell.id}: {cell.value} (type={cell.type})")
        except Exception as e:
            print(f"✗ {data['id']}: {e}")
