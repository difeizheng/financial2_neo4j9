"""
RAG (Retrieval-Augmented Generation) Service for Financial Model Q&A.
Provides intelligent answers based on the knowledge graph.
"""
from typing import List, Dict, Optional, Any, Tuple
import re
from dataclasses import dataclass

from models import Cell, Concept, FinancialModel
from services.neo4j_service import Neo4jService
from services.llm_service import get_llm_service


@dataclass
class QueryIntent:
    """Parsed user intent from question."""
    type: str  # value_query, impact_analysis, explanation, comparison, list_query, unknown
    entities: Dict[str, Any]
    confidence: float


@dataclass
class RetrievedContext:
    """Context retrieved from knowledge graph."""
    relevant_cells: List[Cell]
    relevant_concepts: List[Concept]
    calculation_paths: List[List[str]]
    related_sheets: List[str]
    metadata: Dict[str, Any]


class RAGService:
    """
    RAG service for answering questions about financial models.
    Combines graph retrieval with LLM generation.
    """

    def __init__(self, neo4j_service: Neo4jService):
        self.neo4j = neo4j_service
        self.llm = get_llm_service()

        # Common question patterns
        self.VALUE_QUERY_PATTERNS = [
            re.compile(r'(\d{4})年?的?(.+?)(?:是?多少|数值|值)'),
            re.compile(r'(.+?)(?:在|于)(\d{4})年?的?值'),
            re.compile(r'(?:查询|获取)(.+?)(?:在|于)(\d{4})年?的?数据'),
            re.compile(r'what\s+is\s+the\s+(.+?)(?:\s+in\s+(\d{4}))?'),
            re.compile(r'how\s+much\s+is\s+(.+?)(?:\s+in\s+(\d{4}))?'),
        ]

        self.IMPACT_PATTERNS = [
            re.compile(r'(.+?)(?:变化|修改|调整)(?:会)?对(.+?)(?:有)?(?:什么)?影响'),
            re.compile(r'(.+?)如何影响(.+)'),
            re.compile(r'how\s+does\s+(.+?)\s+affect\s+(.+)'),
            re.compile(r'impact\s+of\s+(.+)\s+on\s+(.+)'),
        ]

        self.EXPLANATION_PATTERNS = [
            re.compile(r'(?:解释|说明|如何计算)(.+?)(?:的)?(?:计算|公式|逻辑)'),
            re.compile(r'(.+?)(?:是|怎么)(?:计算|得出)的?'),
            re.compile(r'explain\s+(?:the\s+)?calculation\s+(?:of\s+)?(.+)'),
            re.compile(r'how\s+is\s+(.+)\s+calculated'),
        ]

        self.COMPARISON_PATTERNS = [
            re.compile(r'(.+?)和(.+?)(?:的)?(?:对比|比较|差异)'),
            re.compile(r'compare\s+(.+)\s+(?:and|with)\s+(.+)'),
            re.compile(r'difference\s+between\s+(.+)\s+and\s+(.+)'),
        ]

        self.LIST_PATTERNS = [
            re.compile(r'(?:列出|显示|有哪些)(.+?)'),
            re.compile(r'what\s+are\s+(?:the\s+)?(.+)'),
            re.compile(r'list\s+(?:all\s+)?(.+)'),
        ]

        self.TIME_PATTERNS = [
            re.compile(r'(\d{4})年'),
            re.compile(r'year\s+(\d{4})'),
            re.compile(r'in\s+(\d{4})'),
        ]

    def answer(self, question: str, model_id: str) -> str:
        """
        Answer a user question about the financial model.

        Args:
            question: User's natural language question
            model_id: ID of the financial model

        Returns:
            Generated answer string
        """
        # Step 1: Parse intent
        intent = self._parse_intent(question)

        # Step 2: Retrieve relevant context
        context = self._retrieve_context(intent, model_id)

        # Step 3: Generate answer using LLM
        if self.llm.is_available():
            return self._generate_llm_answer(question, intent, context, model_id)
        else:
            return self._generate_rule_based_answer(question, intent, context)

    def _parse_intent(self, question: str) -> QueryIntent:
        """
        Parse user question to understand intent.
        """
        q = question.lower().strip()

        # Check for value queries
        for pattern in self.VALUE_QUERY_PATTERNS:
            match = pattern.search(q)
            if match:
                return QueryIntent(
                    type="value_query",
                    entities={
                        "concept": match.group(2) if len(match.groups()) > 1 else match.group(1),
                        "time_period": self._extract_year(q)
                    },
                    confidence=0.8
                )

        # Check for impact analysis
        for pattern in self.IMPACT_PATTERNS:
            match = pattern.search(q)
            if match:
                return QueryIntent(
                    type="impact_analysis",
                    entities={
                        "source_concept": match.group(1),
                        "target_concept": match.group(2)
                    },
                    confidence=0.75
                )

        # Check for explanation queries
        for pattern in self.EXPLANATION_PATTERNS:
            match = pattern.search(q)
            if match:
                return QueryIntent(
                    type="explanation",
                    entities={
                        "concept": match.group(1)
                    },
                    confidence=0.75
                )

        # Check for comparison queries
        for pattern in self.COMPARISON_PATTERNS:
            match = pattern.search(q)
            if match:
                return QueryIntent(
                    type="comparison",
                    entities={
                        "concept_a": match.group(1),
                        "concept_b": match.group(2)
                    },
                    confidence=0.7
                )

        # Check for list queries
        for pattern in self.LIST_PATTERNS:
            match = pattern.search(q)
            if match:
                return QueryIntent(
                    type="list_query",
                    entities={
                        "target": match.group(1)
                    },
                    confidence=0.6
                )

        # Default: unknown
        return QueryIntent(
            type="unknown",
            entities={},
            confidence=0.3
        )

    def _extract_year(self, text: str) -> Optional[str]:
        """Extract year from text."""
        for pattern in self.TIME_PATTERNS:
            match = pattern.search(text)
            if match:
                return match.group(1)
        return None

    def _retrieve_context(self, intent: QueryIntent, model_id: str) -> RetrievedContext:
        """
        Retrieve relevant context from the knowledge graph.
        """
        cells = []
        concepts = []
        paths = []
        sheets = []

        if intent.type == "value_query":
            concept_name = intent.entities.get("concept", "")
            year = intent.entities.get("time_period")

            # Search for concept
            concepts = self._search_concepts(concept_name, model_id)

            # Get cells for this concept
            if concepts:
                concept = concepts[0]
                cells = self._get_concept_cells(concept.id, year)

        elif intent.type == "impact_analysis":
            source_name = intent.entities.get("source_concept", "")
            target_name = intent.entities.get("target_concept", "")

            # Find both concepts
            source_concepts = self._search_concepts(source_name, model_id)
            target_concepts = self._search_concepts(target_name, model_id)

            concepts = source_concepts + target_concepts

            # Find calculation path
            if source_concepts and target_concepts:
                paths = self._find_calculation_paths(
                    source_concepts[0].id,
                    target_concepts[0].id,
                    model_id
                )

        elif intent.type == "explanation":
            concept_name = intent.entities.get("concept", "")
            concepts = self._search_concepts(concept_name, model_id)

            # Get upstream dependencies
            if concepts:
                concept = concepts[0]
                deps = self._get_upstream_dependencies(concept.id, model_id)
                concepts.extend(deps)

        elif intent.type == "list_query":
            target = intent.entities.get("target", "")
            # List all concepts or sheets
            if "概念" in target or "concept" in target.lower():
                concepts = self._list_all_concepts(model_id)
            elif "sheet" in target.lower() or "表" in target:
                sheets = self._list_all_sheets(model_id)

        return RetrievedContext(
            relevant_cells=cells,
            relevant_concepts=concepts,
            calculation_paths=paths,
            related_sheets=sheets,
            metadata={}
        )

    def _search_concepts(self, name: str, model_id: str) -> List[Concept]:
        """Search for concepts by name."""
        # Query Neo4j
        query = """
        MATCH (c:Concept)
        WHERE c.model_id = $model_id
        AND (c.name CONTAINS $name OR c.name =~ $pattern)
        RETURN c LIMIT 5
        """

        try:
            results = self.neo4j.query_graph(query, {
                "model_id": model_id,
                "name": name,
                "pattern": f"(?i).*{name}.*"
            })
            return [Concept(**r['c']) for r in results]
        except Exception as e:
            print(f"Search error: {e}")
            return []

    def _get_concept_cells(self, concept_id: str,
                          year: Optional[str] = None) -> List[Cell]:
        """Get cells associated with a concept."""
        query = """
        MATCH (concept:Concept {id: $concept_id})-[:SEMANTIC_PART]->(cell:Cell)
        """
        if year:
            query += " WHERE cell.time_period = $year"
        query += " RETURN cell"

        try:
            results = self.neo4j.query_graph(query, {
                "concept_id": concept_id,
                "year": year
            })
            return [Cell(**r['cell']) for r in results]
        except Exception as e:
            return []

    def _find_calculation_paths(self, source_id: str, target_id: str,
                                model_id: str) -> List[List[str]]:
        """Find calculation paths between two concepts."""
        query = """
        MATCH path = shortestPath(
            (source:Concept {id: $source_id})-[*..10]-(target:Concept {id: $target_id})
        )
        RETURN [n in nodes(path) | n.name] as path_names
        """

        try:
            results = self.neo4j.query_graph(query, {
                "source_id": source_id,
                "target_id": target_id
            })
            return [r['path_names'] for r in results]
        except Exception as e:
            return []

    def _get_upstream_dependencies(self, concept_id: str,
                                   model_id: str) -> List[Concept]:
        """Get concepts that this concept depends on."""
        query = """
        MATCH (c:Concept {id: $concept_id})<-[:DEPENDS_ON_CONCEPT]-(dep:Concept)
        WHERE c.model_id = $model_id
        RETURN dep LIMIT 10
        """

        try:
            results = self.neo4j.query_graph(query, {
                "concept_id": concept_id,
                "model_id": model_id
            })
            return [Concept(**r['dep']) for r in results]
        except Exception as e:
            return []

    def _list_all_concepts(self, model_id: str) -> List[Concept]:
        """List all concepts in a model."""
        query = """
        MATCH (c:Concept {model_id: $model_id})
        RETURN c ORDER BY c.category, c.name
        """

        try:
            results = self.neo4j.query_graph(query, {"model_id": model_id})
            return [Concept(**r['c']) for r in results]
        except Exception as e:
            return []

    def _list_all_sheets(self, model_id: str) -> List[str]:
        """List all sheets in a model."""
        query = """
        MATCH (s:Sheet {model_id: $model_id})
        RETURN s.name as name ORDER BY s.index
        """

        try:
            results = self.neo4j.query_graph(query, {"model_id": model_id})
            return [r['name'] for r in results]
        except Exception as e:
            return []

    def _generate_llm_answer(self, question: str, intent: QueryIntent,
                           context: RetrievedContext, model_id: str) -> str:
        """Generate answer using LLM."""
        model_context = {
            "model_id": model_id,
            "question_type": intent.type,
            "retrieved_concepts": len(context.relevant_concepts),
            "retrieved_cells": len(context.relevant_cells)
        }

        return self.llm.answer_question(
            question=question,
            relevant_cells=context.relevant_cells,
            relevant_concepts=context.relevant_concepts,
            model_context=model_context
        )

    def _generate_rule_based_answer(self, question: str, intent: QueryIntent,
                                    context: RetrievedContext) -> str:
        """Generate answer using rule-based approach (no LLM)."""

        if intent.type == "value_query":
            return self._format_value_answer(context)

        elif intent.type == "list_query":
            return self._format_list_answer(context)

        elif intent.type == "impact_analysis":
            return self._format_impact_answer(context)

        elif intent.type == "explanation":
            return self._format_explanation_answer(context)

        else:
            return f"""我收到了您的问题: "{question}"

检索到 {len(context.relevant_concepts)} 个相关概念，{len(context.relevant_cells)} 个相关单元格。

由于未配置LLM服务，无法生成详细回答。请配置ANTHROPIC_API_KEY以获取智能回答。

检索到的概念:
{chr(10).join(f"- {c.name}: {c.total_value} {c.unit or ''}" for c in context.relevant_concepts[:5])}
"""

    def _format_value_answer(self, context: RetrievedContext) -> str:
        """Format value query answer."""
        if not context.relevant_concepts:
            return "未找到相关数据。"

        concept = context.relevant_concepts[0]
        cells = context.relevant_cells

        # Try to find time series
        time_values = [(c.time_period, c.value) for c in cells if c.time_period]

        if time_values:
            time_values.sort()
            values_str = "\n".join(f"- {year}: {value}" for year, value in time_values)
            return f"**{concept.name}** 的时间序列数据:\n\n{values_str}"
        else:
            return f"**{concept.name}**: {concept.total_value} {concept.unit or ''}"

    def _format_list_answer(self, context: RetrievedContext) -> str:
        """Format list query answer."""
        if context.relevant_concepts:
            items = [f"{i+1}. {c.name} ({c.category})"
                    for i, c in enumerate(context.relevant_concepts)]
            return f"共找到 {len(context.relevant_concepts)} 个概念:\n\n" + "\n".join(items)

        elif context.related_sheets:
            items = [f"{i+1}. {s}" for i, s in enumerate(context.related_sheets)]
            return f"共 {len(context.related_sheets)} 个工作表:\n\n" + "\n".join(items)

        return "未找到相关数据。"

    def _format_impact_answer(self, context: RetrievedContext) -> str:
        """Format impact analysis answer."""
        if context.calculation_paths:
            paths_str = "\n\n".join(
                " → ".join(path) for path in context.calculation_paths[:3]
            )
            return f"影响路径:\n\n{paths_str}"

        return "影响关系: " + (
            f"{context.relevant_concepts[0].name if len(context.relevant_concepts) > 0 else '未知'} "
            f"会影响 "
            f"{context.relevant_concepts[1].name if len(context.relevant_concepts) > 1 else '未知'}"
            if len(context.relevant_concepts) >= 2 else "无法确定影响关系"
        )

    def _format_explanation_answer(self, context: RetrievedContext) -> str:
        """Format explanation answer."""
        if not context.relevant_concepts:
            return "未找到相关概念。"

        concept = context.relevant_concepts[0]
        deps = context.relevant_concepts[1:]  # First is the target, rest are dependencies

        if deps:
            deps_str = "\n".join(f"- {d.name}: {d.total_value} {d.unit or ''}"
                                for d in deps[:5])
            return f"**{concept.name}** 的计算依赖于:\n\n{deps_str}"
        else:
            return f"**{concept.name}**: {concept.total_value} {concept.unit or ''}\n\n这是一个基础参数，无上游依赖。"


# Factory function
def get_rag_service(neo4j_service: Neo4jService) -> RAGService:
    """Get RAG service instance."""
    return RAGService(neo4j_service)
