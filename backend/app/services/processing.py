"""
End-to-End Multimodal Document Intelligence Orchestrator.
Coordinates:
Multi-Format Parsing -> Domain Classification -> Text/OCR Extraction ->
Table Extraction -> Diagram Analysis (Vision AI) -> Multimodal Fusion ->
Semantic Vector Indexing -> Structured Domain Extraction ->
Automated Excel Generation & Local Workbook Synchronization.
Broadcasts real-time events over WebSockets.
"""

import os
import io
import time
import logging
from datetime import datetime
from pathlib import Path
from typing import List, Dict, Any, Optional

from sqlalchemy.ext.asyncio import AsyncSession
from sqlalchemy import select

from app.models.database_models import Document, ProcessingLog, ExtractedData
from app.services.document_parser import MultiFormatDocumentParser
from app.services.document_classifier import DocumentClassifier, SpecializedDomainExtractor
from app.services.diagram_analyzer import DiagramAnalyzer
from app.services.vision_service import VisionService
from app.services.embeddings import EmbeddingService
from app.services.extraction import InformationExtractor
from app.services.excel_generator import ExcelGenerator
from app.services.local_file_connector import LocalExcelConnector
from app.websocket.manager import ws_manager
from app.core.config import get_settings

logger = logging.getLogger(__name__)


class DocumentProcessor:
    """
    Production-grade multimodal document intelligence engine.
    """

    def __init__(
        self,
        diagram_analyzer: DiagramAnalyzer,
        embedding_service: EmbeddingService,
        extractor: InformationExtractor,
        excel_generator: ExcelGenerator
    ):
        self.parser = MultiFormatDocumentParser()
        self.classifier = DocumentClassifier()
        self.specialized_extractor = SpecializedDomainExtractor()
        self.diagram_analyzer = diagram_analyzer
        self.vision_service = VisionService()
        self.embedding_service = embedding_service
        self.extractor = extractor
        self.excel_generator = excel_generator
        self.local_excel = LocalExcelConnector()
        self.settings = get_settings()

    async def process_document(
        self,
        document_id: int,
        db_session: AsyncSession,
        target_local_excel_path: Optional[str] = None
    ) -> Dict[str, Any]:
        """
        Executes the full multimodal document intelligence pipeline.
        """
        start_time = time.time()
        stmt = select(Document).where(Document.id == document_id)
        res = await db_session.execute(stmt)
        document = res.scalar_one_or_none()
        if not document:
            raise ValueError(f"Document #{document_id} not found in database.")

        document.status = "processing"
        await db_session.commit()

        file_path = Path(document.file_path).resolve()
        output_dir = Path(self.settings.output_dir) / f"doc_{document_id}"
        images_dir = output_dir / "images"
        images_dir.mkdir(parents=True, exist_ok=True)

        try:
            # ── STAGE 1: DOCUMENT UPLOADED & CLASSIFICATION ────────────────
            await self._update_stage(
                db_session, document_id, "document_identification", "started",
                f"Validating and parsing {document.filename}"
            )
            parsed_data = self.parser.parse_document(file_path, images_dir)
            page_count = parsed_data.get("page_count", 1)
            text_pages = parsed_data.get("text_pages", [])
            tables = parsed_data.get("tables", [])
            extracted_images = parsed_data.get("extracted_images", [])

            document.page_count = page_count

            # Domain Classification (Banking, Railway Signalling, Engineering Spec, etc.)
            full_sample_text = " ".join(p.get("text", "") for p in text_pages[:3])
            classification = self.classifier.classify(full_sample_text, document.filename)
            domain = classification["domain"]

            await self._update_stage(
                db_session, document_id, "document_identification", "completed",
                f"Classified as: {classification['domain_label']} ({int(classification['confidence']*100)}% confidence)",
                data={"domain": domain, "page_count": page_count}
            )

            # ── STAGE 2: TEXT & OCR EXTRACTION ─────────────────────────────
            await self._update_stage(
                db_session, document_id, "text_extraction", "started",
                f"Extracting textual content and headings across {page_count} page(s)"
            )
            total_words = sum(len(p.get("text", "").split()) for p in text_pages)
            scanned_pages_count = sum(1 for p in text_pages if p.get("is_scanned"))
            await self._update_stage(
                db_session, document_id, "text_extraction", "completed",
                f"Extracted {total_words} words. ({scanned_pages_count} scanned page(s) OCR processed)",
                data={"total_words": total_words, "scanned_pages": scanned_pages_count}
            )

            # ── STAGE 3: TABLE EXTRACTION ──────────────────────────────────
            await self._update_stage(
                db_session, document_id, "table_extraction", "started",
                f"Analyzing structured row/column matrices"
            )
            total_cells = sum(len(t.get("rows", [])) * len(t.get("headers", [])) for t in tables)
            await self._update_stage(
                db_session, document_id, "table_extraction", "completed",
                f"Extracted {len(tables)} tables ({total_cells} cells mapped)",
                data={"tables_count": len(tables), "total_cells": total_cells}
            )

            # ── STAGE 4: DIAGRAM & IMAGE ANALYSIS (VISION AI) ──────────────
            await self._update_stage(
                db_session, document_id, "diagram_analysis", "started",
                f"Decomposing {len(extracted_images)} diagrams & schematics with Vision AI"
            )
            diagram_analyses: List[Dict[str, Any]] = []
            for img_info in extracted_images:
                # 1. Computer vision structural analysis (shapes, lines, connections)
                cv_analysis = self.diagram_analyzer.analyze_image(img_info["image_path"])

                # 2. Multimodal AI summary (Gemini/OpenAI Vision if configured)
                multimodal_res = await self.vision_service.analyze_diagram_multimodal(
                    Path(img_info["image_path"]), domain_hint=classification["domain_label"]
                )
                if multimodal_res.get("raw_vision_output"):
                    cv_analysis["description"] = multimodal_res["raw_vision_output"]

                cv_analysis["page_number"] = img_info["page_number"]
                cv_analysis["image_path"] = img_info["image_path"]
                diagram_analyses.append(cv_analysis)

            await self._update_stage(
                db_session, document_id, "diagram_analysis", "completed",
                f"Analyzed {len(diagram_analyses)} visual artifact(s)",
                data={"diagrams_analyzed": len(diagram_analyses)}
            )

            # ── STAGE 5: RAG CHUNKING & EMBEDDINGS ─────────────────────────
            await self._update_stage(
                db_session, document_id, "rag_chunking_embeddings", "started",
                "Generating semantic chunks and vector embeddings"
            )
            chunks: List[Dict[str, Any]] = []

            # Text chunks
            for tp in text_pages:
                for chunk_str in self._chunk_text(tp["text"]):
                    chunks.append({
                        "text": chunk_str,
                        "page": tp["page"],
                        "source_type": "ocr" if tp["is_scanned"] else "text",
                        "category": domain
                    })

            # Diagram chunks
            for da in diagram_analyses:
                if da.get("description"):
                    chunks.append({
                        "text": f"Diagram [P.{da.get('page_number', 1)}]: {da['description']}",
                        "page": da.get("page_number", 1),
                        "source_type": "diagram",
                        "category": da.get("diagram_type", "diagram")
                    })

            # Table row chunks
            for tbl in tables:
                headers = tbl.get("headers", [])
                for r in tbl.get("rows", []):
                    row_str = " | ".join(f"{h}: {val}" for h, val in zip(headers, r) if val)
                    if row_str:
                        chunks.append({
                            "text": f"Table Row (Page {tbl.get('page', 1)}): {row_str}",
                            "page": tbl.get("page", 1),
                            "source_type": "table",
                            "category": "table_data"
                        })

            await self.embedding_service.store_chunks(document_id, chunks)
            await self._update_stage(
                db_session, document_id, "rag_chunking_embeddings", "completed",
                f"Indexed {len(chunks)} chunks into semantic vector store",
                data={"chunks_count": len(chunks)}
            )

            # ── STAGE 6: STRUCTURED DATA EXTRACTION & VALIDATION ───────────
            await self._update_stage(
                db_session, document_id, "structured_extraction", "started",
                f"Extracting domain entities tailored for {classification['domain_label']}"
            )

            extracted_records: List[Dict[str, Any]] = []

            # A. General Technical Extraction
            general_records = await self.extractor.extract_structured_data(
                document_id=document_id,
                text_pages=text_pages,
                tables=tables,
                diagram_analyses=diagram_analyses,
                db_session=None  # will persist in batch below
            )
            extracted_records.extend(general_records)

            # B. Domain-Specific Extraction (Banking or Railway Signalling)
            if domain == "banking_statement":
                bank_records = self.specialized_extractor.extract_banking_records(
                    text=full_sample_text,
                    tables=tables,
                    page_no=1
                )
                extracted_records.extend(bank_records)
            elif domain == "railway_signalling":
                rail_records = self.specialized_extractor.extract_railway_records(
                    text=full_sample_text,
                    tables=tables,
                    diagram_analyses=diagram_analyses,
                    page_no=1
                )
                extracted_records.extend(rail_records)

            # Deduplicate and persist in database
            deduped_records = self.extractor._deduplicate_records(extracted_records)
            for r in deduped_records:
                db_rec = ExtractedData(
                    document_id=document_id,
                    category=r.get("category"),
                    field_name=r.get("field_name", "Unknown"),
                    value=str(r.get("value", "")),
                    unit=r.get("unit"),
                    confidence=float(r.get("confidence", 0.8)),
                    page_number=r.get("page_number", 1),
                    source_type=r.get("source_type", "text")
                )
                db_session.add(db_rec)
            await db_session.flush()

            await self._update_stage(
                db_session, document_id, "structured_extraction", "completed",
                f"Validated and stored {len(deduped_records)} structured data records",
                data={"records_count": len(deduped_records), "domain": domain}
            )

            # ── STAGE 7: AUTOMATED EXCEL GENERATION ────────────────────────
            await self._update_stage(
                db_session, document_id, "excel_generation", "started",
                "Compiling multi-tab Excel workbook with quality audit sheets"
            )
            excel_path = await self.excel_generator.generate_excel(
                document_id=document_id,
                db_session=db_session
            )
            await self._update_stage(
                db_session, document_id, "excel_generation", "completed",
                f"Excel workbook generated: {Path(excel_path).name}",
                data={"excel_path": excel_path}
            )

            # ── STAGE 8: REAL-TIME LOCAL EXCEL AUTOMATION (IF CONFIGURED) ──
            if target_local_excel_path and Path(target_local_excel_path).exists():
                await self._update_stage(
                    db_session, document_id, "local_excel_update", "started",
                    f"Syncing extracted data into local workbook: {Path(target_local_excel_path).name}"
                )
                sync_res = self.local_excel.update_workbook_records(
                    file_path_str=target_local_excel_path,
                    sheet_name=classification["domain_label"],
                    records_to_insert=deduped_records
                )
                await self._update_stage(
                    db_session, document_id, "local_excel_update", "completed",
                    f"Updated local Excel: {sync_res['rows_added']} row(s) appended, {sync_res['duplicates_skipped']} duplicate(s) prevented",
                    data=sync_res
                )

            # Finalize Document
            elapsed = round(time.time() - start_time, 2)
            document.status = "completed"
            document.processed_time = datetime.now()
            document.text_content_summary = full_sample_text[:300]
            await db_session.commit()

            # Broadcast final completion event
            await ws_manager.broadcast_stage_event(
                document_id=document_id,
                stage="pipeline_completed",
                status="completed",
                message=f"Pipeline completed in {elapsed}s",
                data={
                    "total_records": len(deduped_records),
                    "total_tables": len(tables),
                    "total_diagrams": len(diagram_analyses),
                    "excel_path": excel_path,
                    "elapsed_seconds": elapsed
                }
            )

            return {
                "document_id": document_id,
                "domain": domain,
                "status": "completed",
                "page_count": page_count,
                "extracted_records_count": len(deduped_records),
                "diagrams_count": len(diagram_analyses),
                "tables_count": len(tables),
                "excel_path": excel_path,
                "elapsed_seconds": elapsed
            }

        except Exception as e:
            logger.error(f"Processing failed for document {document_id}: {e}", exc_info=True)
            document.status = "failed"
            await self._update_stage(
                db_session, document_id, "error", "failed", str(e)
            )
            await db_session.commit()
            raise

    def _chunk_text(self, text: str, chunk_size: int = 500, overlap: int = 60) -> List[str]:
        clean = " ".join(text.split())
        if not clean:
            return []
        if len(clean) <= chunk_size:
            return [clean]
        chunks = []
        start = 0
        while start < len(clean):
            end = start + chunk_size
            chunks.append(clean[start:end])
            start += (chunk_size - overlap)
        return chunks

    async def _update_stage(
        self,
        db_session: AsyncSession,
        document_id: int,
        stage: str,
        status: str,
        message: str = "",
        data: Dict[str, Any] = None
    ):
        """Records stage in DB audit log and broadcasts live WebSocket event."""
        log_entry = ProcessingLog(
            document_id=document_id,
            stage=stage,
            status=status,
            message=message
        )
        db_session.add(log_entry)
        await db_session.flush()

        await ws_manager.broadcast_stage_event(
            document_id=document_id,
            stage=stage,
            status=status,
            message=message,
            data=data or {}
        )
