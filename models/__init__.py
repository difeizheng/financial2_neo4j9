"""
Data models for Financial Knowledge Graph System.
Defines Pydantic models for Cell, Concept, Formula, and relationships.
"""
from typing import Optional, List, Dict, Any
from pydantic import BaseModel, Field
from enum import Enum
from datetime import datetime


class CellType(str, Enum):
    """Classification types for cells"""
    LABEL = "label"              # 名称/标签 (如"动态总投资")
    VALUE = "value"              # 数值 (如"973381.77")
    UNIT = "unit"                # 单位 (如"万元")
    TIME_VALUE = "time_value"    # 时间序列值
    HEAD = "head"                # 表头
    SECTION_HEADER = "section_header"  # 区块标题 (如"工程计划")
    ITEM_LABEL = "item_label"    # 项目标签
    TOTAL_ROW = "total_row"      # 合计行
    UNKNOWN = "unknown"


class RecognitionMethod(str, Enum):
    """How the cell/concept was recognized"""
    HEURISTIC = "heuristic"
    LLM = "llm"
    MANUAL = "manual"
    IMPORTED = "imported"


class Cell(BaseModel):
    """
    Represents a single Excel cell as a graph node.
    Captures both content and semantic classification.
    """
    # Identification
    id: str = Field(..., description="Unique ID: {sheet}_{row}_{col}")
    model_id: Optional[str] = Field(None, description="Parent model UUID")

    # Location
    sheet: str = Field(..., description="Sheet name")
    row: int = Field(..., ge=1, description="Row number (1-based)")
    col: str = Field(..., description="Column letter (A, B, ...)")

    # Content
    value: Optional[str] = Field(None, description="Current value as string")
    formula_raw: Optional[str] = Field(None, description="Original Excel formula")
    data_type: str = Field("string", description="Data type: string/number/date/boolean")

    # Classification
    type: CellType = Field(CellType.UNKNOWN, description="Cell semantic type")
    is_head: bool = Field(False, description="Is this a header cell")

    # Semantic categorization
    row_category: Optional[str] = Field(None, description="Row grouping category")
    col_category: Optional[str] = Field(None, description="Column grouping category")
    time_period: Optional[str] = Field(None, description="Year/period for time_value type")

    # Quality metrics
    confidence: float = Field(1.0, ge=0.0, le=1.0, description="Recognition confidence")
    recognition_method: RecognitionMethod = Field(RecognitionMethod.IMPORTED)

    # Metadata
    is_merged: bool = Field(False)
    merge_range: Optional[str] = Field(None, description="Merged range like A1:B2")
    original_address: Optional[str] = Field(None, description="Excel address like Sheet!A1")

    class Config:
        json_schema_extra = {
            "example": {
                "id": "参数输入表_4_D",
                "sheet": "参数输入表",
                "row": 4,
                "col": "D",
                "value": "建设期",
                "formula_raw": None,
                "data_type": "string",
                "type": "value",
                "is_head": False,
                "row_category": "工程计划",
                "col_category": "参数",
                "confidence": 1.0,
                "recognition_method": "imported"
            }
        }

    @property
    def address(self) -> str:
        """Return Excel-style address"""
        return f"{self.sheet}!{self.col}{self.row}"

    def to_neo4j_dict(self) -> Dict[str, Any]:
        """Convert to Neo4j-compatible dictionary"""
        data = self.model_dump()
        # Convert enums to strings
        data['type'] = self.type.value
        data['recognition_method'] = self.recognition_method.value
        return data


class Concept(BaseModel):
    """
    Represents a business/financial concept aggregated from cells.
    Provides semantic layer over raw cell data.
    """
    id: str = Field(..., description="Unique concept ID")
    model_id: Optional[str] = Field(None)

    name: str = Field(..., description="Business concept name")
    category: Optional[str] = Field(None, description="Category like 资金筹措")
    description: Optional[str] = Field(None)

    unit: Optional[str] = Field(None, description="Unit of measurement")
    total_value: Optional[float] = Field(None, description="Aggregated total")
    time_series: bool = Field(False, description="Has time series data")

    confidence: float = Field(1.0, ge=0.0, le=1.0)
    aggregation_method: RecognitionMethod = Field(RecognitionMethod.HEURISTIC)

    # Source tracking
    source_cells: List[str] = Field(default_factory=list, description="Cell IDs that form this concept")

    class Config:
        json_schema_extra = {
            "example": {
                "id": "concept_动态总投资_自主投资",
                "name": "动态总投资（自主投资）",
                "category": "资金筹措",
                "unit": "万元",
                "total_value": 973381.77,
                "time_series": True,
                "confidence": 0.95,
                "source_cells": ["表1_7_B", "表1_7_C", "表1_7_D", "表1_7_E"]
            }
        }


class CellRef(BaseModel):
    """
    Represents a reference to a cell within a formula.
    Captures all Excel reference types.
    """
    sheet: str = Field(..., description="Target sheet name")
    col: str = Field(..., description="Column letter")
    row: int = Field(..., ge=1, description="Row number")

    # Reference type flags
    absolute_col: bool = Field(False, description="$A style")
    absolute_row: bool = Field(False, description="$1 style")

    # Range support
    is_range_start: bool = Field(False)
    is_range_end: bool = Field(False)

    @property
    def address(self) -> str:
        """Return reference in Excel notation"""
        col_ref = f"${self.col}" if self.absolute_col else self.col
        row_ref = f"${self.row}" if self.absolute_row else str(self.row)
        return f"{self.sheet}!{col_ref}{row_ref}"

    @property
    def cell_id(self) -> str:
        """Return cell ID format used in graph"""
        return f"{self.sheet}_{self.row}_{self.col}"


class ParsedFormula(BaseModel):
    """
    Result of parsing an Excel formula.
    """
    original: str = Field(..., description="Original formula string")
    cell_refs: List[CellRef] = Field(default_factory=list, description="All cell references")
    functions: List[str] = Field(default_factory=list, description="Excel functions used")
    is_valid: bool = Field(True)
    error_message: Optional[str] = Field(None)

    # For complex formulas
    ast_json: Optional[Dict] = Field(None, description="Abstract syntax tree if parsed")


class SemanticPart(BaseModel):
    """
    Maps a Cell to a Concept with semantic role.
    """
    cell_id: str
    concept_id: str
    role: str = Field(..., description="name/value/unit/time_value/total")
    time_period: Optional[str] = None


class FinancialModel(BaseModel):
    """
    Represents an uploaded financial model (Excel file).
    """
    id: str = Field(..., description="Model UUID")
    name: str = Field(...)
    file_name: str = Field(...)
    file_path: Optional[str] = None

    upload_time: datetime = Field(default_factory=datetime.now)
    status: str = Field("parsing", description="parsing/parsed/error")

    # Statistics
    cell_count: int = Field(0)
    concept_count: int = Field(0)
    sheet_count: int = Field(0)

    # Quality
    low_confidence_count: int = Field(0)
    needs_review: bool = Field(False)

    class Config:
        json_schema_extra = {
            "example": {
                "id": "model_abc123",
                "name": "抽水蓄能财务模型v15",
                "file_name": "数字化系统财务模型边界【抽水蓄能】v15.xlsx",
                "status": "parsed",
                "cell_count": 15234,
                "concept_count": 456,
                "sheet_count": 12
            }
        }


class ImpactAnalysis(BaseModel):
    """
    Result of analyzing impact when a cell changes.
    """
    changed_cell_id: str
    new_value: str

    directly_affected_cells: List[str] = Field(default_factory=list)
    indirectly_affected_cells: List[str] = Field(default_factory=list)
    affected_concepts: List[str] = Field(default_factory=list)

    max_impact_distance: int = Field(0, description="Longest dependency chain")
    estimated_calculation_time_ms: int = Field(0)


class ConsistencyReport(BaseModel):
    """
    Report comparing Excel and graph state.
    """
    model_id: str
    check_time: datetime = Field(default_factory=datetime.now)

    total_cells: int
    checked_cells: int
    mismatch_count: int

    mismatches: List[Dict[str, str]] = Field(default_factory=list)
    formula_mismatches: List[Dict[str, Any]] = Field(default_factory=list)

    is_consistent: bool = Field(False)
    accuracy_percentage: float = Field(0.0)
