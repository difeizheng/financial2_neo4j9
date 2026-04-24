"""
Excel Calculation Engine using xlwings.
Provides reliable formula recalculation and change tracking.
"""
import os
import tempfile
import shutil
from typing import Dict, List, Optional, Tuple, Any
from dataclasses import dataclass
from pathlib import Path

import xlwings as xw


@dataclass
class CellChange:
    """Record of a cell change."""
    cell_id: str
    sheet: str
    row: int
    col: str
    old_value: Any
    new_value: Any
    formula: Optional[str] = None


@dataclass
class RecalculationResult:
    """Result of Excel recalculation."""
    changed_cells: List[CellChange]
    calculation_time_ms: float
    errors: List[str]
    success: bool


class ExcelCalculationEngine:
    """
    Excel calculation engine using xlwings.
    Ensures 100% accurate formula evaluation using actual Excel engine.
    """

    def __init__(self):
        self.workbook = None
        self.file_path = None
        self.temp_dir = None

    def load(self, file_path: str) -> 'ExcelCalculationEngine':
        """
        Load an Excel file.

        Args:
            file_path: Path to Excel file

        Returns:
            Self for chaining
        """
        self.file_path = file_path

        if not os.path.exists(file_path):
            raise FileNotFoundError(f"Excel file not found: {file_path}")

        return self

    def set_cell_value(self, sheet: str, col: str, row: int,
                      value: Any) -> 'ExcelCalculationEngine':
        """
        Set a cell value without recalculating.

        Args:
            sheet: Sheet name
            col: Column letter (e.g., 'A', 'B')
            row: Row number (1-based)
            value: New value

        Returns:
            Self for chaining
        """
        if self.workbook is None:
            self._open_workbook()

        try:
            ws = self.workbook.sheets[sheet]
            address = f"{col}{row}"
            ws.range(address).value = value
        except Exception as e:
            raise ValueError(f"Failed to set cell {sheet}!{col}{row}: {e}")

        return self

    def calculate(self) -> RecalculationResult:
        """
        Trigger full workbook recalculation.

        Returns:
            RecalculationResult with all changed cells
        """
        import time

        if self.workbook is None:
            self._open_workbook()

        # Capture state before calculation
        before_state = self._capture_cell_values()

        # Trigger calculation
        start_time = time.time()
        errors = []

        try:
            self.workbook.app.calculate()
        except Exception as e:
            errors.append(f"Calculation error: {e}")

        calculation_time = (time.time() - start_time) * 1000

        # Capture state after calculation
        after_state = self._capture_cell_values()

        # Detect changes
        changed_cells = self._detect_changes(before_state, after_state)

        return RecalculationResult(
            changed_cells=changed_cells,
            calculation_time_ms=calculation_time,
            errors=errors,
            success=len(errors) == 0
        )

    def get_cell_value(self, sheet: str, col: str, row: int) -> Any:
        """Get current cell value."""
        if self.workbook is None:
            self._open_workbook()

        ws = self.workbook.sheets[sheet]
        return ws.range(f"{col}{row}").value

    def get_cell_formula(self, sheet: str, col: str, row: int) -> Optional[str]:
        """Get cell formula if exists."""
        if self.workbook is None:
            self._open_workbook()

        ws = self.workbook.sheets[sheet]
        formula = ws.range(f"{col}{row}").formula

        # xlwings returns formula without leading = for non-formula cells
        if formula and formula.startswith('='):
            return formula
        return None

    def get_sheet_data(self, sheet: str) -> Dict[str, Any]:
        """Get all data from a sheet as dict."""
        if self.workbook is None:
            self._open_workbook()

        ws = self.workbook.sheets[sheet]
        used_range = ws.used_range

        data = {}
        for row in range(1, used_range.rows.count + 1):
            for col in range(1, used_range.columns.count + 1):
                cell = used_range(row, col)
                address = f"{self._num_to_col(col)}{row}"
                data[address] = {
                    'value': cell.value,
                    'formula': cell.formula if cell.formula.startswith('=') else None
                }

        return data

    def find_dependents(self, sheet: str, col: str, row: int) -> List[Tuple[str, str, int]]:
        """
        Find cells that depend on this cell using Excel's dependency tree.

        Returns:
            List of (sheet, col, row) tuples
        """
        if self.workbook is None:
            self._open_workbook()

        # Note: xlwings doesn't directly expose Excel's dependency tree
        # This is a simplified implementation
        # For full accuracy, we'd need to use Excel's API directly via COM

        dependents = []
        address = f"{col}{row}"

        # Iterate all sheets and look for formulas referencing this cell
        for ws in self.workbook.sheets:
            used_range = ws.used_range

            for r in range(1, min(used_range.rows.count + 1, 1000)):  # Limit for performance
                for c in range(1, min(used_range.columns.count + 1, 100)):
                    cell = used_range(r, c)
                    formula = cell.formula

                    if formula and formula.startswith('='):
                        # Simple string search for dependency
                        # This is not perfect but works for many cases
                        cell_ref = f"{sheet}!{address}"
                        local_ref = address

                        if cell_ref in formula or local_ref in formula:
                            dependents.append((ws.name, self._num_to_col(c), r))

        return dependents

    def save(self, output_path: Optional[str] = None):
        """Save workbook."""
        if self.workbook is None:
            return

        if output_path:
            self.workbook.save(output_path)
        else:
            self.workbook.save()

    def close(self):
        """Close workbook and clean up."""
        if self.workbook:
            try:
                self.workbook.close()
            except:
                pass
            self.workbook = None

        if self.temp_dir and os.path.exists(self.temp_dir):
            shutil.rmtree(self.temp_dir)
            self.temp_dir = None

    def _open_workbook(self):
        """Open workbook in xlwings."""
        if not self.file_path:
            raise ValueError("No file loaded. Call load() first.")

        # Create temp copy to avoid modifying original
        self.temp_dir = tempfile.mkdtemp()
        temp_path = os.path.join(self.temp_dir, "model.xlsx")
        shutil.copy2(self.file_path, temp_path)

        # Open with xlwings
        # Use App() to avoid interfering with user's Excel
        app = xw.App(visible=False)
        self.workbook = app.books.open(temp_path)

    def _capture_cell_values(self) -> Dict[str, Any]:
        """Capture all cell values for change detection."""
        state = {}

        for ws in self.workbook.sheets:
            sheet_name = ws.name
            used_range = ws.used_range

            # Limit capture range for performance
            max_rows = min(used_range.rows.count, 500)
            max_cols = min(used_range.columns.count, 100)

            for row in range(1, max_rows + 1):
                for col in range(1, max_cols + 1):
                    cell = used_range(row, col)
                    if cell.value is not None:
                        cell_id = f"{sheet_name}_{row}_{self._num_to_col(col)}"
                        state[cell_id] = {
                            'sheet': sheet_name,
                            'row': row,
                            'col': self._num_to_col(col),
                            'value': cell.value,
                            'formula': cell.formula if cell.formula.startswith('=') else None
                        }

        return state

    def _detect_changes(self, before: Dict, after: Dict) -> List[CellChange]:
        """Detect changed cells between two states."""
        changes = []

        for cell_id, after_data in after.items():
            before_data = before.get(cell_id)

            if before_data is None:
                # New cell
                changes.append(CellChange(
                    cell_id=cell_id,
                    sheet=after_data['sheet'],
                    row=after_data['row'],
                    col=after_data['col'],
                    old_value=None,
                    new_value=after_data['value'],
                    formula=after_data['formula']
                ))
            elif before_data['value'] != after_data['value']:
                # Changed cell
                changes.append(CellChange(
                    cell_id=cell_id,
                    sheet=after_data['sheet'],
                    row=after_data['row'],
                    col=after_data['col'],
                    old_value=before_data['value'],
                    new_value=after_data['value'],
                    formula=after_data['formula']
                ))

        return changes

    @staticmethod
    def _num_to_col(num: int) -> str:
        """Convert column number to letter."""
        col = ""
        while num > 0:
            num, remainder = divmod(num - 1, 26)
            col = chr(ord('A') + remainder) + col
        return col

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.close()
        return False


class CalculationManager:
    """
    High-level manager for Excel calculations.
    Integrates with Neo4j for graph updates.
    """

    def __init__(self, neo4j_service=None):
        self.engine = ExcelCalculationEngine()
        self.neo4j = neo4j_service

    def modify_and_calculate(self, file_path: str, changes: List[Dict],
                            model_id: Optional[str] = None) -> RecalculationResult:
        """
        Modify cells and trigger recalculation.

        Args:
            file_path: Path to Excel file
            changes: List of change dicts with sheet, col, row, value
            model_id: Optional model ID for Neo4j updates

        Returns:
            RecalculationResult
        """
        try:
            self.engine.load(file_path)

            # Apply changes
            for change in changes:
                self.engine.set_cell_value(
                    sheet=change['sheet'],
                    col=change['col'],
                    row=change['row'],
                    value=change['value']
                )

            # Calculate
            result = self.engine.calculate()

            # Update Neo4j if provided
            if self.neo4j and model_id:
                self._update_neo4j(result, model_id)

            return result

        finally:
            self.engine.close()

    def _update_neo4j(self, result: RecalculationResult, model_id: str):
        """Update Neo4j with calculation results."""
        if not self.neo4j:
            return

        for change in result.changed_cells:
            try:
                self.neo4j.update_cell_value(change.cell_id, str(change.new_value))
            except Exception as e:
                print(f"Failed to update Neo4j for {change.cell_id}: {e}")

    def analyze_impact(self, file_path: str, sheet: str, col: str, row: int,
                      new_value: Any) -> Dict:
        """
        Analyze impact of changing a cell.

        Returns:
            Dict with affected cells, concepts, and paths
        """
        try:
            self.engine.load(file_path)

            # Get initial state
            initial_value = self.engine.get_cell_value(sheet, col, row)

            # Apply change
            self.engine.set_cell_value(sheet, col, row, new_value)

            # Calculate
            result = self.engine.calculate()

            # Get affected cells
            affected_cell_ids = [c.cell_id for c in result.changed_cells]

            # Categorize by severity
            direct_changes = []
            indirect_changes = []

            for change in result.changed_cells:
                if change.sheet == sheet:
                    direct_changes.append(change)
                else:
                    indirect_changes.append(change)

            return {
                'target_cell': f"{sheet}!{col}{row}",
                'old_value': initial_value,
                'new_value': new_value,
                'total_affected': len(result.changed_cells),
                'direct_changes': len(direct_changes),
                'indirect_changes': len(indirect_changes),
                'affected_cell_ids': affected_cell_ids,
                'calculation_time_ms': result.calculation_time_ms,
                'changed_cells': [
                    {
                        'cell_id': c.cell_id,
                        'sheet': c.sheet,
                        'old_value': str(c.old_value)[:50] if c.old_value else None,
                        'new_value': str(c.new_value)[:50] if c.new_value else None
                    }
                    for c in result.changed_cells[:100]  # Limit results
                ]
            }

        finally:
            self.engine.close()


# Convenience functions
def calculate_excel(file_path: str, changes: List[Dict],
                   neo4j_service=None) -> RecalculationResult:
    """Calculate Excel with changes."""
    manager = CalculationManager(neo4j_service)
    return manager.modify_and_calculate(file_path, changes)


def analyze_change_impact(file_path: str, sheet: str, col: str, row: int,
                         new_value: Any) -> Dict:
    """Analyze impact of a cell change."""
    manager = CalculationManager()
    return manager.analyze_impact(file_path, sheet, col, row, new_value)


# Test
if __name__ == "__main__":
    # Mock test (requires actual Excel file to run)
    print("Excel Calculation Engine initialized")
    print("Requires Windows + Excel for full testing")
