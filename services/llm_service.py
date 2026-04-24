"""
LLM Service for Financial Knowledge Graph.
Handles low-confidence validations, semantic extraction, and RAG Q&A.
Supports Anthropic Claude and 百炼 (阿里云) models.
"""
from typing import List, Dict, Optional, Any
import json
from dataclasses import dataclass

from models import Cell
from config import config


@dataclass
class LLMValidationResult:
    """Result of LLM validation."""
    is_valid: bool
    confidence: float
    corrected_name: Optional[str] = None
    corrected_category: Optional[str] = None
    reasoning: str = ""


@dataclass
class ConceptExtractionResult:
    """Result of extracting concepts from LLM."""
    concepts: List[Dict[str, Any]]
    relationships: List[Dict[str, str]]


class BailianLLMService:
    """Service for 百炼 (阿里云) LLM operations."""

    def __init__(self, api_key: Optional[str] = None):
        self.api_key = api_key or config.BAILIAN_API_KEY
        self.base_url = config.BAILIAN_BASE_URL
        self.model = config.BAILIAN_MODEL
        self.client = None

        if self.api_key:
            try:
                from openai import OpenAI
                self.client = OpenAI(
                    api_key=self.api_key,
                    base_url=self.base_url
                )
            except ImportError:
                print("openai package not installed. Run: pip install openai")

    def is_available(self) -> bool:
        """Check if LLM service is configured."""
        return self.client is not None

    def _call_llm(self, prompt: str, max_tokens: int = 1000, temperature: float = 0.1) -> str:
        """Call 百炼 LLM API."""
        if not self.client:
            return ""

        try:
            response = self.client.chat.completions.create(
                model=self.model,
                messages=[{"role": "user", "content": prompt}],
                max_tokens=max_tokens,
                temperature=temperature
            )
            return response.choices[0].message.content
        except Exception as e:
            print(f"百炼 API error: {e}")
            return ""

    def validate_concept(self, concept, source_cells) -> LLMValidationResult:
        """Validate a low-confidence concept using LLM."""
        if not self.client:
            return LLMValidationResult(
                is_valid=True,
                confidence=concept.confidence,
                reasoning="LLM not configured, accepting heuristic result"
            )

        cell_context = self._format_cells_for_llm(source_cells)

        prompt = f"""你是财务建模专家。请审核以下提取的概念是否正确。

提取的概念:
- 名称: {concept.name}
- 类别: {concept.category}
- 单位: {concept.unit}
- 时间序列: {concept.time_series}

来源单元格:
{cell_context}

任务:
1. 这是否是有效的财务概念? (true/false)
2. 置信度是多少? (0.0-1.0)
3. 如果名称不正确，请提供正确的名称
4. 如果类别不正确，请提供正确的类别
5. 简要说明你的评估理由

请用 JSON 格式回复:
{{
    "is_valid": true/false,
    "confidence": 0.0-1.0,
    "corrected_name": "名称或 null",
    "corrected_category": "类别或 null",
    "reasoning": "简要说明"
}}"""

        try:
            content = self._call_llm(prompt, max_tokens=500, temperature=0.1)
            result = json.loads(self._extract_json(content))

            return LLMValidationResult(
                is_valid=result.get('is_valid', True),
                confidence=result.get('confidence', concept.confidence),
                corrected_name=result.get('corrected_name'),
                corrected_category=result.get('corrected_category'),
                reasoning=result.get('reasoning', '')
            )
        except Exception as e:
            print(f"LLM validation error: {e}")
            return LLMValidationResult(
                is_valid=True,
                confidence=concept.confidence,
                reasoning=f"Validation failed: {e}"
            )

    def extract_concepts_from_sheet(self, sheet_name: str,
                                   sample_cells: List[Cell],
                                   row_samples: List[Dict]) -> ConceptExtractionResult:
        """Extract concepts from a sheet using LLM when heuristics fail."""
        if not self.client:
            return ConceptExtractionResult(concepts=[], relationships=[])

        context = self._format_sheet_context(sheet_name, sample_cells, row_samples)

        prompt = f"""你是财务建模专家。请分析此 Excel 工作表并识别财务概念。

{context}

任务:
1. 识别此工作表中的所有财务概念
2. 对每个概念，提供: 名称、类别、单位(如适用)
3. 识别概念间的关系 (如 "由...计算得出", "依赖于")

请用 JSON 格式回复:
{{
    "concepts": [
        {{
            "name": "概念名称",
            "category": "类别名称",
            "unit": "单位或 null",
            "row_hint": "此概念出现在哪一行的描述"
        }}
    ],
    "relationships": [
        {{
            "from": "概念名称",
            "to": "概念名称",
            "type": "depends_on/calculates/part_of"
        }}
    ]
}}"""

        try:
            content = self._call_llm(prompt, max_tokens=2000, temperature=0.1)
            result = json.loads(self._extract_json(content))

            return ConceptExtractionResult(
                concepts=result.get('concepts', []),
                relationships=result.get('relationships', [])
            )
        except Exception as e:
            print(f"Concept extraction error: {e}")
            return ConceptExtractionResult(concepts=[], relationships=[])

    def answer_question(self, question: str,
                       relevant_cells: List[Cell],
                       relevant_concepts: List[Any],
                       model_context: Dict) -> str:
        """Answer a user question using RAG approach."""
        if not self.client:
            return "LLM service not configured. Please set BAILIAN_API_KEY."

        context = self._build_rag_context(relevant_cells, relevant_concepts, model_context)

        prompt = f"""你是财务建模助手。请根据提供的财务模型数据回答用户问题。

模型上下文:
{context}

用户问题: {question}

说明:
1. 仅基于提供的数据回答
2. 如需具体数值，请附带单位
3. 如需计算，请展示推理过程
4. 如信息不可用，请明确说明
5. 回答简洁但完整

答案:"""

        try:
            return self._call_llm(prompt, max_tokens=1000, temperature=0.2)
        except Exception as e:
            return f"Error generating answer: {e}"

    def parse_question_intent(self, question: str) -> Dict[str, Any]:
        """Parse user question to understand intent."""
        if not self.client:
            return {"type": "unknown", "entities": {}}

        prompt = f"""解析此财务模型问题并提取意图。

问题: "{question}"

请用 JSON 格式回复:
{{
    "type": "value_query/impact_analysis/explanation/comparison/unknown",
    "entities": {{
        "concept": "概念名称或 null",
        "time_period": "年份或期间或 null",
        "comparison_target": "其他概念或 null"
    }},
    "confidence": 0.0-1.0
}}"""

        try:
            content = self._call_llm(prompt, max_tokens=500, temperature=0.1)
            return json.loads(self._extract_json(content))
        except Exception as e:
            print(f"Intent parsing error: {e}")
            return {"type": "unknown", "entities": {}, "confidence": 0.0}

    def _format_cells_for_llm(self, cells: List[Cell]) -> str:
        """Format cells for LLM context."""
        lines = []
        for cell in sorted(cells, key=lambda c: (c.col, c.row)):
            lines.append(f"  [{cell.col}{cell.row}] {cell.value} (type: {cell.type.value})")
        return "\n".join(lines)

    def _format_sheet_context(self, sheet_name: str,
                             cells: List[Cell],
                             row_samples: List[Dict]) -> str:
        """Format sheet context for LLM."""
        lines = [f"Sheet: {sheet_name}", ""]

        lines.append("Sample Cells:")
        for cell in cells[:20]:
            lines.append(f"  {cell.col}{cell.row}: {cell.value}")

        lines.append("\nRow Samples:")
        for row in row_samples[:5]:
            lines.append(f"  Row {row['row']}: {row['preview']}")

        return "\n".join(lines)

    def _build_rag_context(self, cells: List[Cell],
                          concepts: List[Any],
                          model_context: Dict) -> str:
        """Build RAG context from retrieved data."""
        lines = []

        if model_context:
            lines.append(f"Model: {model_context.get('name', 'Unknown')}")
            lines.append(f"File: {model_context.get('file_name', 'Unknown')}")
            lines.append("")

        if concepts:
            lines.append("Relevant Concepts:")
            for c in concepts:
                lines.append(f"  - {c.name}: {c.total_value} {c.unit or ''}")

        if cells:
            lines.append("\nRelevant Cells:")
            for cell in cells[:10]:
                lines.append(f"  - {cell.sheet}!{cell.col}{cell.row}: {cell.value}")

        return "\n".join(lines)

    def _extract_json(self, text: str) -> str:
        """Extract JSON from LLM response text."""
        if "```json" in text:
            start = text.find("```json") + 7
            end = text.find("```", start)
            return text[start:end].strip()

        if "```" in text:
            start = text.find("```") + 3
            end = text.find("```", start)
            return text[start:end].strip()

        return text.strip()


class AnthropicLLMService:
    """Service for Anthropic Claude LLM operations."""

    def __init__(self, api_key: Optional[str] = None):
        self.api_key = api_key or config.ANTHROPIC_API_KEY
        self.model = config.ANTHROPIC_MODEL
        self.client = None

        if self.api_key:
            try:
                import anthropic
                self.client = anthropic.Anthropic(api_key=self.api_key)
            except ImportError:
                print("anthropic package not installed. Run: pip install anthropic")

    def is_available(self) -> bool:
        """Check if LLM service is configured."""
        return self.client is not None

    def _call_llm(self, prompt: str, max_tokens: int = 1000, temperature: float = 0.1) -> str:
        """Call Anthropic LLM API."""
        if not self.client:
            return ""

        try:
            response = self.client.messages.create(
                model=self.model,
                max_tokens=max_tokens,
                temperature=temperature,
                messages=[{"role": "user", "content": prompt}]
            )
            return response.content[0].text
        except Exception as e:
            print(f"Anthropic API error: {e}")
            return ""

    def validate_concept(self, concept, source_cells) -> LLMValidationResult:
        """Validate a low-confidence concept using LLM."""
        if not self.client:
            return LLMValidationResult(
                is_valid=True,
                confidence=concept.confidence,
                reasoning="LLM not configured, accepting heuristic result"
            )

        cell_context = self._format_cells_for_llm(source_cells)

        prompt = f"""You are a financial modeling expert. Review this extracted concept and validate if it's correct.

Extracted Concept:
- Name: {concept.name}
- Category: {concept.category}
- Unit: {concept.unit}
- Time Series: {concept.time_series}

Source Cells:
{cell_context}

Task:
1. Is this a valid financial concept? (true/false)
2. What is the confidence level? (0.0-1.0)
3. If the name is incorrect, provide the correct name
4. If the category is incorrect, provide the correct category
5. Brief reasoning for your assessment

Respond in JSON format:
{{
    "is_valid": true/false,
    "confidence": 0.0-1.0,
    "corrected_name": "name or null",
    "corrected_category": "category or null",
    "reasoning": "brief explanation"
}}"""

        try:
            content = self._call_llm(prompt, max_tokens=500, temperature=0.1)
            result = json.loads(self._extract_json(content))

            return LLMValidationResult(
                is_valid=result.get('is_valid', True),
                confidence=result.get('confidence', concept.confidence),
                corrected_name=result.get('corrected_name'),
                corrected_category=result.get('corrected_category'),
                reasoning=result.get('reasoning', '')
            )
        except Exception as e:
            print(f"LLM validation error: {e}")
            return LLMValidationResult(
                is_valid=True,
                confidence=concept.confidence,
                reasoning=f"Validation failed: {e}"
            )

    def extract_concepts_from_sheet(self, sheet_name: str,
                                   sample_cells: List[Cell],
                                   row_samples: List[Dict]) -> ConceptExtractionResult:
        """Extract concepts from a sheet using LLM when heuristics fail."""
        if not self.client:
            return ConceptExtractionResult(concepts=[], relationships=[])

        context = self._format_sheet_context(sheet_name, sample_cells, row_samples)

        prompt = f"""You are a financial modeling expert. Analyze this Excel sheet and identify financial concepts.

{context}

Task:
1. Identify all financial concepts in this sheet
2. For each concept, provide: name, category, unit (if applicable)
3. Identify relationships between concepts (e.g., "calculated from", "depends on")

Respond in JSON format:
{{
    "concepts": [
        {{
            "name": "concept name",
            "category": "category name",
            "unit": "unit or null",
            "row_hint": "description of which row this appears in"
        }}
    ],
    "relationships": [
        {{
            "from": "concept name",
            "to": "concept name",
            "type": "depends_on/calculates/part_of"
        }}
    ]
}}"""

        try:
            content = self._call_llm(prompt, max_tokens=2000, temperature=0.1)
            result = json.loads(self._extract_json(content))

            return ConceptExtractionResult(
                concepts=result.get('concepts', []),
                relationships=result.get('relationships', [])
            )
        except Exception as e:
            print(f"Concept extraction error: {e}")
            return ConceptExtractionResult(concepts=[], relationships=[])

    def answer_question(self, question: str,
                       relevant_cells: List[Cell],
                       relevant_concepts: List[Any],
                       model_context: Dict) -> str:
        """Answer a user question using RAG approach."""
        if not self.client:
            return "LLM service not configured. Please set ANTHROPIC_API_KEY."

        context = self._build_rag_context(relevant_cells, relevant_concepts, model_context)

        prompt = f"""You are a financial modeling assistant. Answer the user's question based on the provided financial model data.

Model Context:
{context}

User Question: {question}

Instructions:
1. Answer based ONLY on the provided data
2. If specific values are requested, provide them with units
3. If the answer requires calculation, show your reasoning
4. If the information is not available, say so clearly
5. Keep answers concise but complete

Answer:"""

        try:
            return self._call_llm(prompt, max_tokens=1000, temperature=0.2)
        except Exception as e:
            return f"Error generating answer: {e}"

    def parse_question_intent(self, question: str) -> Dict[str, Any]:
        """Parse user question to understand intent."""
        if not self.client:
            return {"type": "unknown", "entities": {}}

        prompt = f"""Parse this financial model question and extract intent.

Question: "{question}"

Respond in JSON format:
{{
    "type": "value_query/impact_analysis/explanation/comparison/unknown",
    "entities": {{
        "concept": "concept name or null",
        "time_period": "year or period or null",
        "comparison_target": "other concept or null"
    }},
    "confidence": 0.0-1.0
}}"""

        try:
            content = self._call_llm(prompt, max_tokens=500, temperature=0.1)
            return json.loads(self._extract_json(content))
        except Exception as e:
            print(f"Intent parsing error: {e}")
            return {"type": "unknown", "entities": {}, "confidence": 0.0}

    def _format_cells_for_llm(self, cells: List[Cell]) -> str:
        """Format cells for LLM context."""
        lines = []
        for cell in sorted(cells, key=lambda c: (c.col, c.row)):
            lines.append(f"  [{cell.col}{cell.row}] {cell.value} (type: {cell.type.value})")
        return "\n".join(lines)

    def _format_sheet_context(self, sheet_name: str,
                             cells: List[Cell],
                             row_samples: List[Dict]) -> str:
        """Format sheet context for LLM."""
        lines = [f"Sheet: {sheet_name}", ""]

        lines.append("Sample Cells:")
        for cell in cells[:20]:
            lines.append(f"  {cell.col}{cell.row}: {cell.value}")

        lines.append("\nRow Samples:")
        for row in row_samples[:5]:
            lines.append(f"  Row {row['row']}: {row['preview']}")

        return "\n".join(lines)

    def _build_rag_context(self, cells: List[Cell],
                          concepts: List[Any],
                          model_context: Dict) -> str:
        """Build RAG context from retrieved data."""
        lines = []

        if model_context:
            lines.append(f"Model: {model_context.get('name', 'Unknown')}")
            lines.append(f"File: {model_context.get('file_name', 'Unknown')}")
            lines.append("")

        if concepts:
            lines.append("Relevant Concepts:")
            for c in concepts:
                lines.append(f"  - {c.name}: {c.total_value} {c.unit or ''}")

        if cells:
            lines.append("\nRelevant Cells:")
            for cell in cells[:10]:
                lines.append(f"  - {cell.sheet}!{cell.col}{cell.row}: {cell.value}")

        return "\n".join(lines)

    def _extract_json(self, text: str) -> str:
        """Extract JSON from LLM response text."""
        if "```json" in text:
            start = text.find("```json") + 7
            end = text.find("```", start)
            return text[start:end].strip()

        if "```" in text:
            start = text.find("```") + 3
            end = text.find("```", start)
            return text[start:end].strip()

        return text.strip()


class MockLLMService:
    """Mock LLM service for testing without API key."""

    def is_available(self) -> bool:
        return True

    def validate_concept(self, concept, source_cells) -> LLMValidationResult:
        return LLMValidationResult(
            is_valid=True,
            confidence=concept.confidence,
            reasoning="Mock validation: accepted as-is"
        )

    def extract_concepts_from_sheet(self, sheet_name: str,
                                   sample_cells: List[Cell],
                                   row_samples: List[Dict]) -> ConceptExtractionResult:
        return ConceptExtractionResult(concepts=[], relationships=[])

    def answer_question(self, question: str,
                       relevant_cells: List[Cell],
                       relevant_concepts: List[Any],
                       model_context: Dict) -> str:
        return f"[Mock LLM] Question: {question}\nAvailable data: {len(relevant_cells)} cells, {len(relevant_concepts)} concepts"

    def parse_question_intent(self, question: str) -> Dict[str, Any]:
        return {"type": "unknown", "entities": {}, "confidence": 0.0}


def get_llm_service():
    """Factory function to get appropriate LLM service based on config."""
    provider = config.LLM_PROVIDER

    if provider == "bailian":
        service = BailianLLMService()
        if service.is_available():
            return service
        print("百炼 LLM not available, trying Anthropic...")

    elif provider == "anthropic":
        service = AnthropicLLMService()
        if service.is_available():
            return service
        print("Anthropic LLM not available, trying 百炼...")

    # Try 百炼 as fallback
    service = BailianLLMService()
    if service.is_available():
        return service

    # Try Anthropic as fallback
    service = AnthropicLLMService()
    if service.is_available():
        return service

    return MockLLMService()
