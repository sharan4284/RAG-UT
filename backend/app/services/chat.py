"""
Interactive Multimodal RAG Assistant Service.
Processes user inquiries with semantic retrieval, specialized intent handling
(diagrams, symbols, measurements, connections, tables, comparisons),
and precise source/page citation.
"""

import json
import logging
from typing import List, Dict, Any, Optional
from sqlalchemy.ext.asyncio import AsyncSession
from sqlalchemy import select

from app.models.database_models import Document, ExtractedData, ChatHistory
from app.services.embeddings import EmbeddingService
from app.core.config import get_settings

logger = logging.getLogger(__name__)


class ChatService:
    """
    RAG Chat service providing contextual document answers and specialized query execution.
    """

    def __init__(self, embedding_service: EmbeddingService):
        self.embedding_service = embedding_service
        self.settings = get_settings()

    async def answer_question(
        self,
        question: str,
        document_ids: Optional[List[int]] = None,
        db_session: Optional[AsyncSession] = None
    ) -> Dict[str, Any]:
        """
        Executes hybrid RAG pipeline:
        1. Checks for specialized technical extraction queries (measurements, symbols, connections, tables).
        2. Performs semantic vector search across document embeddings.
        3. Generates synthesized answer with source references.
        4. Logs interaction to ChatHistory.
        """
        clean_q = question.strip()
        q_lower = clean_q.lower()

        # 1. Specialized Intent Dispatcher
        if db_session:
            special_res = await self._handle_specialized_queries(clean_q, q_lower, document_ids, db_session)
            if special_res:
                if db_session:
                    await self._record_chat(
                        db_session, document_ids[0] if document_ids and len(document_ids) == 1 else None,
                        clean_q, special_res["answer"], special_res.get("sources", [])
                    )
                return special_res

        # 2. Semantic Vector Retrieval
        retrieved_chunks = await self.embedding_service.search(
            query=clean_q,
            document_ids=document_ids,
            top_k=6
        )

        # 3. Document Name Resolution
        doc_names: Dict[int, str] = {}
        if db_session and retrieved_chunks:
            all_doc_ids = list({c["metadata"].get("document_id") for c in retrieved_chunks if c.get("metadata")})
            if all_doc_ids:
                stmt = select(Document.id, Document.filename).where(Document.id.in_(all_doc_ids))
                res = await db_session.execute(stmt)
                for r in res.all():
                    doc_names[r[0]] = r[1]

        # 4. Synthesize Answer
        answer, sources = self._generate_answer(clean_q, retrieved_chunks, doc_names)

        # 5. Record History
        if db_session:
            primary_doc_id = document_ids[0] if document_ids and len(document_ids) == 1 else None
            await self._record_chat(db_session, primary_doc_id, clean_q, answer, sources)

        return {
            "answer": answer,
            "sources": sources,
            "confidence": round(retrieved_chunks[0]["relevance_score"], 2) if retrieved_chunks else 0.5
        }

    async def _handle_specialized_queries(
        self,
        raw_q: str,
        q_lower: str,
        document_ids: Optional[List[int]],
        db_session: AsyncSession
    ) -> Optional[Dict[str, Any]]:
        """Handles domain-specific requests like measurements, symbols, connections, or BOM tables."""
        # Query 1: Extract all measurements
        if any(w in q_lower for w in ["all measurements", "extract measurements", "list measurements", "dimensions"]):
            stmt = select(ExtractedData).where(
                ExtractedData.category.in_(["Measurements", "Dimensions"])
            )
            if document_ids:
                stmt = stmt.where(ExtractedData.document_id.in_(document_ids))
            stmt = stmt.order_by(ExtractedData.page_number)
            res = await db_session.execute(stmt)
            records = res.scalars().all()

            if not records:
                return {
                    "answer": "No numerical measurements or dimensions were identified in the specified document(s).",
                    "sources": [],
                    "confidence": 0.90
                }

            lines = ["### Extracted Measurements & Dimensions\n", "| Parameter | Value | Unit | Page | Source |", "| --- | --- | --- | --- | --- |"]
            sources = []
            for r in records[:25]:
                lines.append(f"| {r.field_name} | {r.value} | {r.unit or '-'} | Page {r.page_number} | {r.source_type} |")
                src = f"Page {r.page_number} ({r.source_type})"
                if src not in sources:
                    sources.append(src)

            lines.append(f"\n*Total items located: {len(records)}*")
            return {
                "answer": "\n".join(lines),
                "sources": sources,
                "confidence": 0.95
            }

        # Query 2: Identify symbols / circuit components
        if any(w in q_lower for w in ["all symbols", "identify symbols", "list symbols", "schematic symbols"]):
            stmt = select(ExtractedData).where(ExtractedData.category.in_(["Symbols", "Components"]))
            if document_ids:
                stmt = stmt.where(ExtractedData.document_id.in_(document_ids))
            res = await db_session.execute(stmt)
            records = res.scalars().all()

            if not records:
                return {
                    "answer": "No technical or electrical symbols were found in the selected document(s).",
                    "sources": [],
                    "confidence": 0.85
                }

            lines = ["### Identified Symbols and Component Designators\n", "| Symbol / Type | Designator / Value | Page | Confidence |", "| --- | --- | --- | --- |"]
            sources = []
            for r in records[:30]:
                lines.append(f"| {r.field_name} | {r.value} | Page {r.page_number} | {round(r.confidence * 100)}% |")
                src = f"Page {r.page_number} ({r.source_type})"
                if src not in sources:
                    sources.append(src)

            return {
                "answer": "\n".join(lines),
                "sources": sources,
                "confidence": 0.92
            }

        # Query 3: Connections and relationships
        if any(w in q_lower for w in ["connections", "connected", "relationship between", "pathways"]):
            stmt = select(ExtractedData).where(ExtractedData.category == "Connections")
            if document_ids:
                stmt = stmt.where(ExtractedData.document_id.in_(document_ids))
            res = await db_session.execute(stmt)
            records = res.scalars().all()

            if not records:
                return {
                    "answer": "No explicit component connections or signal pathways were identified.",
                    "sources": [],
                    "confidence": 0.85
                }

            lines = ["### Detected Component Connections & Signal Flows\n"]
            sources = []
            for idx, r in enumerate(records[:20], 1):
                lines.append(f"{idx}. **{r.field_name}**: {r.value} *(Page {r.page_number})*")
                src = f"Page {r.page_number}"
                if src not in sources:
                    sources.append(src)

            return {
                "answer": "\n".join(lines),
                "sources": sources,
                "confidence": 0.90
            }

        # Query 4: Extract tables / BOM
        if any(w in q_lower for w in ["extract tables", "all tables", "bill of materials", "bom"]):
            stmt = select(ExtractedData).where(ExtractedData.category.in_(["Bill of Materials", "Table Data"]))
            if document_ids:
                stmt = stmt.where(ExtractedData.document_id.in_(document_ids))
            res = await db_session.execute(stmt)
            records = res.scalars().all()

            if not records:
                return {
                    "answer": "No tabular or Bill-of-Materials records were detected.",
                    "sources": [],
                    "confidence": 0.85
                }

            lines = ["### Extracted Table / Bill of Materials Records\n", "| Item / Field | Value | Page |", "| --- | --- | --- |"]
            sources = []
            for r in records[:30]:
                lines.append(f"| {r.field_name} | {r.value} | Page {r.page_number} |")
                src = f"Page {r.page_number}"
                if src not in sources:
                    sources.append(src)

            return {
                "answer": "\n".join(lines),
                "sources": sources,
                "confidence": 0.93
            }

        # Query 5: Explain diagram
        if any(w in q_lower for w in ["explain diagram", "describe diagram", "what does this diagram show"]):
            stmt = select(ExtractedData).where(ExtractedData.source_type == "diagram")
            if document_ids:
                stmt = stmt.where(ExtractedData.document_id.in_(document_ids))
            res = await db_session.execute(stmt)
            records = res.scalars().all()

            if not records:
                return None  # Fall through to semantic search

            comps = [r for r in records if r.category == "Components"]
            conns = [r for r in records if r.category == "Connections"]
            syms = [r for r in records if r.category == "Symbols"]

            lines = [
                "### Diagram Architectural Breakdown\n",
                f"The diagram contains **{len(comps)} components**, **{len(conns)} signal connections**, and **{len(syms)} identified technical symbols**.\n"
            ]
            if comps:
                lines.append("**Key Components Detected:**")
                for c in comps[:6]:
                    lines.append(f"- `{c.field_name}`: {c.value}")
            if conns:
                lines.append("\n**Structural Connectivity:**")
                for cn in conns[:4]:
                    lines.append(f"- {cn.field_name} ({cn.value})")

            sources = [f"Page {r.page_number} (Diagram Analysis)" for r in records[:3]]
            return {
                "answer": "\n".join(lines),
                "sources": list(set(sources)),
                "confidence": 0.88
            }

        return None

    def _generate_answer(
        self,
        question: str,
        retrieved_chunks: List[Dict[str, Any]],
        doc_names: Dict[int, str]
    ) -> (str, List[str]):
        """Synthesizes factual response grounded in retrieved chunks."""
        if not retrieved_chunks:
            return (
                "I could not locate specific information matching your question in the uploaded documents. "
                "Please verify that the document has completed processing or rephrase your query.",
                []
            )

        sources = []
        context_snippets = []

        for c in retrieved_chunks:
            doc_id = c["metadata"].get("document_id")
            doc_name = doc_names.get(doc_id, f"Document #{doc_id}")
            page = c["metadata"].get("page", 1)
            src_str = f"{doc_name} (Page {page})"
            if src_str not in sources:
                sources.append(src_str)
            context_snippets.append(c["text"])

        # Construct synthesised response
        best_chunk = retrieved_chunks[0]["text"]
        sentences = [s.strip() for s in best_chunk.split("\n") if len(s.strip()) > 15]

        response_paragraphs = [
            f"Based on the analysis of **{', '.join(sources[:2])}**:\n",
            "\n".join(f"- {s}" for s in sentences[:4])
        ]

        if len(retrieved_chunks) > 1:
            second_chunk = retrieved_chunks[1]["text"]
            extra_lines = [s.strip() for s in second_chunk.split("\n") if len(s.strip()) > 15 and s.strip() not in sentences]
            if extra_lines:
                response_paragraphs.append("\n**Additional Relevant Details:**\n" + "\n".join(f"- {s}" for s in extra_lines[:3]))

        return "\n".join(response_paragraphs), sources

    async def _record_chat(
        self,
        db_session: AsyncSession,
        document_id: Optional[int],
        question: str,
        answer: str,
        sources: List[str]
    ):
        """Persists chat dialogue into ChatHistory table."""
        try:
            entry = ChatHistory(
                document_id=document_id,
                question=question,
                answer=answer,
                sources=json.dumps(sources)
            )
            db_session.add(entry)
            await db_session.flush()
        except Exception as e:
            logger.error(f"Failed to record chat history: {e}")
