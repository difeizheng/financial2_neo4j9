"""
Formula Parser for Excel formulas.
Handles all reference types: $I$250, $I250, I$250, cross-sheet refs, ranges.
"""
import re
from typing import List, Tuple, Optional
from models import CellRef, ParsedFormula


class FormulaParser:
    """
    Parse Excel formulas and extract cell references.
    Supports all Excel reference types including cross-sheet and ranges.
    """

    # Match cell reference (col + row) with optional $ markers
    # Groups: 1=$col, 2=col_letters, 3=$row, 4=row_number
    CELL_REF_PATTERN = re.compile(r'(\$?)([A-Z]{1,3})(\$?)(\d{1,7})', re.IGNORECASE)

    # Match sheet reference: 'Sheet Name'! or Sheet! (supports Unicode)
    SHEET_REF_PATTERN = re.compile(r"(?:'([^']+)'|([^!'\s]+))!", re.UNICODE)

    # Excel functions list
    COMMON_FUNCTIONS = {
        'SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN', 'IF', 'VLOOKUP', 'HLOOKUP',
        'INDEX', 'MATCH', 'OFFSET', 'INDIRECT', 'SUMIF', 'COUNTIF', 'SUMIFS',
        'COUNTIFS', 'AVERAGEIF', 'AVERAGEIFS', 'ROUND', 'ROUNDUP', 'ROUNDDOWN',
        'INT', 'MOD', 'POWER', 'SQRT', 'ABS', 'EXP', 'LN', 'LOG', 'LOG10',
        'SIN', 'COS', 'TAN', 'PI', 'RAND', 'RANDBETWEEN', 'DATE', 'TIME',
        'NOW', 'TODAY', 'YEAR', 'MONTH', 'DAY', 'HOUR', 'MINUTE', 'SECOND',
        'WEEKDAY', 'WEEKNUM', 'DATEDIF', 'DATEVALUE', 'TIMEVALUE', 'EDATE',
        'EOMONTH', 'NETWORKDAYS', 'WORKDAY', 'YEARFRAC', 'FIND', 'SEARCH',
        'REPLACE', 'SUBSTITUTE', 'LEFT', 'RIGHT', 'MID', 'LEN', 'TRIM',
        'LOWER', 'UPPER', 'PROPER', 'TEXT', 'VALUE', 'CONCATENATE', 'CONCAT',
        'TEXTJOIN', 'AND', 'OR', 'NOT', 'XOR', 'TRUE', 'FALSE', 'ISBLANK',
        'ISNUMBER', 'ISTEXT', 'ISLOGICAL', 'ISERROR', 'ISNA', 'IFERROR',
        'IFNA', 'CHOOSE', 'SWITCH', 'IFS', 'NPV', 'IRR', 'MIRR', 'XNPV',
        'XIRR', 'PMT', 'PPMT', 'IPMT', 'FV', 'PV', 'RATE', 'NPER', 'DB',
        'DDB', 'SLN', 'SYD', 'VDB'
    }

    def __init__(self):
        self.functions_found: List[str] = []

    def parse(self, formula: str, current_sheet: str) -> ParsedFormula:
        """Parse an Excel formula and extract all cell references."""
        if not formula or not formula.startswith('='):
            return ParsedFormula(
                original=formula or "",
                is_valid=False,
                error_message="Not a valid formula (must start with =)"
            )

        # Remove leading =
        formula_body = formula[1:]
        self.functions_found = []

        # Extract references
        cell_refs = self._extract_references(formula_body, current_sheet)
        functions = self._extract_functions(formula_body)

        return ParsedFormula(
            original=formula,
            cell_refs=cell_refs,
            functions=functions,
            is_valid=True
        )

    def _extract_references(self, formula: str, current_sheet: str) -> List[CellRef]:
        """Extract all cell references from formula."""
        refs: List[CellRef] = []

        # Find all potential cell references
        for match in self.CELL_REF_PATTERN.finditer(formula):
            col = match.group(2).upper()
            row = int(match.group(4))
            abs_col = bool(match.group(1))
            abs_row = bool(match.group(3))

            # Look backwards for sheet reference
            sheet_name = current_sheet

            # Check for sheet reference before this cell reference
            before_text = formula[:match.start()]

            # Check if there's a ! immediately before this cell reference
            # The pattern is: [sheet]![cell] or [expression]![cell] (for INDIRECT)
            if before_text.endswith('!'):
                # Find the start of the sheet reference
                # Look backwards for the start of the sheet name
                # Sheet name can be: 'Sheet Name' or SheetName
                sheet_text = before_text[:-1]  # Remove trailing !

                if sheet_text.endswith("'"):
                    # Quoted sheet name: find matching opening quote
                    # Look for the pattern '...'! without operators inside
                    last_quote = sheet_text.rfind("'", 0, len(sheet_text)-1)
                    if last_quote != -1:
                        candidate = sheet_text[last_quote+1:-1]
                        # Valid quoted sheet if no operators inside
                        if not any(op in candidate for op in '+*/=<>()[]{},;!'):
                            sheet_name = candidate
                else:
                    # Unquoted sheet name: find last operator
                    last_op = -1
                    for op in '+-*/=<>()[]{},;! ':
                        pos = sheet_text.rfind(op)
                        if pos > last_op:
                            last_op = pos

                    if last_op != -1:
                        candidate = sheet_text[last_op+1:]
                    else:
                        # No operators found, use entire text as sheet name
                        candidate = sheet_text

                    # Use as sheet name if not empty
                    if candidate:
                        sheet_name = candidate

            refs.append(CellRef(
                sheet=sheet_name,
                col=col,
                row=row,
                absolute_col=abs_col,
                absolute_row=abs_row
            ))

        return refs

    def _extract_functions(self, formula: str) -> List[str]:
        """Extract Excel function names used in formula."""
        functions = []
        func_pattern = re.compile(r'([A-Z][A-Z0-9_]*)\s*\(', re.IGNORECASE)

        for match in func_pattern.finditer(formula):
            func_name = match.group(1).upper()
            if func_name in self.COMMON_FUNCTIONS:
                functions.append(func_name)

        return list(set(functions))

    def parse_single_ref(self, ref_str: str, current_sheet: str) -> Optional[CellRef]:
        """Parse a single cell reference string."""
        sheet_name = current_sheet
        cell_part = ref_str

        # Check for sheet reference
        if '!' in ref_str:
            parts = ref_str.split('!', 1)
            sheet_name = parts[0].strip("'")
            cell_part = parts[1]

        match = self.CELL_REF_PATTERN.match(cell_part)
        if not match:
            return None

        return CellRef(
            sheet=sheet_name,
            col=match.group(2).upper(),
            row=int(match.group(4)),
            absolute_col=bool(match.group(1)),
            absolute_row=bool(match.group(3))
        )

    @staticmethod
    def _col_to_num(col: str) -> int:
        """Convert column letters to number (A=1)."""
        num = 0
        for char in col.upper():
            num = num * 26 + (ord(char) - ord('A') + 1)
        return num

    @staticmethod
    def _num_to_col(num: int) -> str:
        """Convert number to column letters."""
        col = ""
        while num > 0:
            num, remainder = divmod(num - 1, 26)
            col = chr(ord('A') + remainder) + col
        return col


# Convenience function
def parse_formula(formula: str, current_sheet: str) -> ParsedFormula:
    """Parse an Excel formula and return structured result."""
    parser = FormulaParser()
    return parser.parse(formula, current_sheet)


def parse_cell_reference(ref_str: str, current_sheet: str) -> Optional[CellRef]:
    """Parse a single cell reference string."""
    parser = FormulaParser()
    return parser.parse_single_ref(ref_str, current_sheet)


# Test cases
if __name__ == "__main__":
    parser = FormulaParser()

    test_cases = [
        ("=$I$250", "Sheet1"),
        ("=$I250", "Sheet1"),
        ("=I$250", "Sheet1"),
        ("=I250", "Sheet1"),
        ("=参数输入表!$I$250", "Sheet1"),
        ("='Sheet Name'!A1", "Sheet1"),
        ("=SUM($I$250:$I$260)", "Sheet1"),
        ("=A1:B10", "Sheet1"),
        ("=D8+D9+D35", "表1"),
        ("=SUM(参数输入表!B4:B10) * 2", "Sheet1"),
    ]

    for formula, sheet in test_cases:
        result = parser.parse(formula, sheet)
        print(f"\nFormula: {formula}")
        print(f"Valid: {result.is_valid}")
        if result.is_valid:
            print(f"Refs: {[r.address for r in result.cell_refs]}")
