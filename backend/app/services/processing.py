"""
Real-Time RAG Document Intelligence & Direct Microsoft Excel Automation Orchestrator.

Canonical Real-Time Pipeline Stages:
 1. uploaded               - Upload acknowledged by processing worker
 2. validating             - Integrity, file format & SHA-256 duplicate identification
 3. reading                - PDF structure inspection / image preprocessing
 4. ocr                    - Selectable text + RapidOCR / Tesseract on scanned pages
 5. table_extraction       - 2D bordered/borderless table detection & incremental Excel streaming
 6. vision_analysis        - OpenCV + Vision AI schematic, symbol & signal analysis
 7. chunking               - Normalization, heading detection & structure-aware chunking
 8. embeddings             - Dense 384-d SentenceTransformer vector generation
 9. vector_storage         - Persistent ChromaDB vector store + SQLite DocumentChunk save
10. retrieval              - Hybrid Dense Cosine + BM25 + Metadata-Filtered RRF Retrieval
11. structured_extraction  - RAG contextual grounding + domain extractors -> structured JSON
12. validation             - Evidence corroboration & schema validation (flags needs_review)
13. excel_mapping          - Synonym & pairwise intelligent Excel column mapping
14. excel_writing          - Live Microsoft Excel COM (xlwings) / Atomic File (openpyxl)
15. workbook_saving        - Workbook save preserving formulas & .xlsm macros
16. cell_verification      - Cell-level readback verification & audit logging
17. completed              - Complete pipeline confirmed
"""

import asyncio
import ctypes
import gc
import json
import re
import sys
import time
import uuid
import zipfile
import logging
from datetime import datetime
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple

from sqlalchemy.ext.asyncio import AsyncSession
from sqlalchemy import select, delete

from app.models.database_models import (
    Document,
    ProcessingJob,
    ProcessingLog,
    ExtractedData,
    ExtractedTable,
    ExtractedDiagram,
    RailwaySignalRecord,
    UserSettings,
    ExcelWorkbookConnection,
    ExcelSyncAudit,
    PendingExcelUpdate,
    UserSettings,
)
from app.core.config import get_settings, get_session_auto_workbook_path
from app.services.document_parser import MultiFormatDocumentParser, PDFPasswordRequiredError
from app.services.document_classifier import DocumentClassifier, SpecializedDomainExtractor
from app.services.diagram_analyzer import DiagramAnalyzer
from app.services.vision_service import VisionService
from app.services.extraction import InformationExtractor
from app.services.excel_automation import ExcelAutomationEngine
from app.services.bidirectional_sync import excel_dispatch, capture_workbook_snapshot
from app.services.rag_engine import (
    DocumentNormalizer,
    RagDocumentEngine,
    StructureAwareChunker,
    compute_sha256,
)
from app.websocket.manager import ws_manager
from app.core.config import get_settings

logger = logging.getLogger(__name__)


class JobCancelledException(Exception):
    """Raised when an active processing job is cancelled."""


class DocumentProcessor:
    """Executes end-to-end multimodal parsing, persistent RAG indexing/retrieval, and live Microsoft Excel updates."""

    def __init__(
        self,
        diagram_analyzer: DiagramAnalyzer,
        extractor: InformationExtractor,
        vision_service: Optional[VisionService] = None,
    ):
        self.settings = get_settings()
        self.parser = MultiFormatDocumentParser(preferred_ocr_engine=self.settings.ocr_engine)
        self.classifier = DocumentClassifier()
        self.specialized_extractor = SpecializedDomainExtractor()
        self.diagram_analyzer = diagram_analyzer
        self.vision_service = vision_service or VisionService()
        self.extractor = extractor

    async def process_document(
        self,
        document_id: int,
        db_session: AsyncSession,
        job_id: Optional[str] = None,
        workbook_path: Optional[str] = None,
        worksheet_name: Optional[str] = None,
        operating_mode: Optional[str] = None,
        pdf_password: Optional[str] = None,
        target_fields: Optional[List[str]] = None,
        re_raise_transient: bool = False,
    ) -> Dict[str, Any]:
        start_time = time.time()
        document = (await db_session.execute(select(Document).where(Document.id == document_id))).scalar_one_or_none()
        if not document:
            raise ValueError(f"Document #{document_id} not found.")

        sid_scope = document.session_id or "default"
        user_cfg = (
            await db_session.execute(select(UserSettings).where(UserSettings.session_id == sid_scope))
        ).scalar_one_or_none()
        eff_mode = (operating_mode or (user_cfg.operating_mode if user_cfg else None) or self.settings.default_operating_mode).lower()
        if eff_mode not in ("auto", "review"):
            eff_mode = "auto"

        job: Optional[ProcessingJob] = None
        if job_id:
            job = (await db_session.execute(select(ProcessingJob).where(ProcessingJob.id == job_id))).scalar_one_or_none()
        if not job:
            job_id = f"job_{uuid.uuid4().hex[:12]}"
            job = ProcessingJob(
                id=job_id,
                document_id=document_id,
                status="processing",
                current_stage="uploaded",
                progress_percent=2,
                target_workbook_path=workbook_path,
                target_worksheet_name=worksheet_name,
                operating_mode=eff_mode,
                sync_status="pending",
                started_at=datetime.now(),
            )
            db_session.add(job)
        else:
            job.status = "processing"
            job.current_stage = "uploaded"
            job.operating_mode = eff_mode
            job.started_at = datetime.now()

        document.status = "processing"
        document.sync_status = "processing"
        document.sync_error = None
        await db_session.commit()

        await db_session.execute(delete(ExtractedData).where(ExtractedData.document_id == document_id))
        await db_session.execute(delete(ExtractedTable).where(ExtractedTable.document_id == document_id))
        await db_session.execute(delete(ExtractedDiagram).where(ExtractedDiagram.document_id == document_id))
        await db_session.execute(delete(RailwaySignalRecord).where(RailwaySignalRecord.document_id == document_id))
        await db_session.commit()

        file_path = Path(document.file_path).resolve()
        output_dir = get_settings().output_path / f"doc_{document_id}"
        images_dir = output_dir / "images"
        images_dir.mkdir(parents=True, exist_ok=True)

        # Resolve target Excel workbook upfront so validated batches can stream live into Excel!
        active_conn: Optional[ExcelWorkbookConnection] = None
        if workbook_path:
            active_conn = (
                await db_session.execute(
                    select(ExcelWorkbookConnection).where(
                        ExcelWorkbookConnection.session_id == sid_scope,
                        ExcelWorkbookConnection.file_path == workbook_path,
                    )
                )
            ).scalar_one_or_none()
        if not active_conn:
            active_conn = (
                await db_session.execute(
                    select(ExcelWorkbookConnection).where(
                        ExcelWorkbookConnection.session_id == sid_scope,
                        ExcelWorkbookConnection.is_active.is_(True),
                    ).limit(1)
                )
            ).scalar_one_or_none()

        all_approved_paths = [
            c.file_path
            for c in (
                await db_session.execute(
                    select(ExcelWorkbookConnection).where(ExcelWorkbookConnection.session_id == sid_scope)
                )
            ).scalars().all()
        ]
        excel_explicit_disconnected = bool(user_cfg and user_cfg.excel_disconnected and not workbook_path)
        dest_path = None if excel_explicit_disconnected else (
            workbook_path or (active_conn.file_path if active_conn else (user_cfg.default_workbook_path if user_cfg else None))
        )
        sep_mode = bool(user_cfg.separate_worksheet_per_doc if user_cfg else (active_conn.separate_worksheet_per_doc if active_conn else True))
        dup_mode = (user_cfg.duplicate_handling if user_cfg else (active_conn.duplicate_handling if active_conn else "update_existing")) or "update_existing"
        create_cols = bool(user_cfg.create_missing_columns if user_cfg else (active_conn.create_missing_columns if active_conn else True))
        streamed_rows_added = 0
        streamed_rows_updated = 0
        streamed_excel_result: Optional[Dict[str, Any]] = None

        try:
            # 1 & 2. UPLOADED -> VALIDATING + SHA-256 IDENTIFICATION
            await self._step(db_session, job, document_id, "uploaded", "completed", 3, f"Queued '{document.filename}' ({document.file_size} bytes)")
            await self._step(db_session, job, document_id, "validating", "running", 5, f"Validating {document.filename} & computing SHA-256")
            if not file_path.exists():
                raise FileNotFoundError(f"Uploaded file missing on disk: {file_path}")

            file_hash = document.content_hash or await asyncio.to_thread(compute_sha256, file_path)
            document.content_hash = file_hash
            if not document.duplicate_of_document_id:
                prior_dup = (
                    await db_session.execute(
                        select(Document).where(
                            Document.session_id == sid_scope,
                            Document.content_hash == file_hash,
                            Document.id != document_id,
                        ).order_by(Document.id.asc()).limit(1)
                    )
                ).scalar_one_or_none()
                if prior_dup:
                    document.duplicate_of_document_id = prior_dup.id
            dup_note = (
                f" (duplicate content match of Doc #{document.duplicate_of_document_id}; incremental re-index)"
                if document.duplicate_of_document_id else ""
            )
            await self._step(
                db_session, job, document_id, "validating", "completed", 8,
                f"Validated {file_path.name} (SHA-256 {file_hash[:12]}){dup_note}",
            )

            # 3 & 4. READING -> OCR
            await self._check_cancelled(db_session, job)
            document.sync_status = "extracting"
            job.sync_status = "extracting"
            await db_session.commit()

            text_pages: List[Dict[str, Any]] = []
            tables: List[Dict[str, Any]] = []
            extracted_images: List[Dict[str, Any]] = []
            failed_pages: List[Dict[str, Any]] = []

            if file_path.suffix.lower() == ".pdf":
                meta = await asyncio.to_thread(self.parser.inspect_pdf_metadata, file_path, pdf_password)
                page_count = meta["page_count"]
                document.page_count = page_count

                await self._step(db_session, job, document_id, "reading", "completed", 12, f"Opened PDF ({page_count} page(s))")
                await self._step(db_session, job, document_id, "ocr", "running", 14, f"Parsing & running OCR across {page_count} PDF page(s)")
                progress_stride = max(1, page_count // 12)
                fitz_handle = None
                plumber_handle = None
                try:
                    from app.services.document_parser import HAS_PYMUPDF, HAS_PDFPLUMBER, fitz as _fitz, pdfplumber as _pdfplumber
                    if HAS_PYMUPDF and _fitz is not None:
                        fitz_handle = _fitz.open(str(file_path))
                        if fitz_handle.is_encrypted and not fitz_handle.authenticate(pdf_password or ""):
                            raise PDFPasswordRequiredError("PDF is password-protected.")
                    if HAS_PDFPLUMBER and _pdfplumber is not None:
                        try:
                            # Skip full pdfplumber handle on huge CAD sheets (>=2400pt) in low-mem mode to prevent 512MB OOM spikes
                            is_huge_cad = False
                            if fitz_handle is not None and len(fitz_handle) > 0:
                                r0 = fitz_handle[0].rect
                                is_huge_cad = max(float(r0.width or 0), float(r0.height or 0)) >= 2400.0
                            if is_huge_cad and (os.environ.get("EXCELFLOW_LOW_MEM") == "1" or (sys.platform.startswith("linux") and os.environ.get("RENDER"))):
                                plumber_handle = None
                            else:
                                plumber_handle = _pdfplumber.open(str(file_path), password=pdf_password or "")
                        except Exception:
                            plumber_handle = None

                    for p_idx in range(page_count):
                        if p_idx == 0 or p_idx == page_count - 1 or (p_idx % progress_stride == 0):
                            await self._check_cancelled(db_session, job)
                        try:
                            p_res = await asyncio.to_thread(
                                self.parser.parse_pdf_page,
                                file_path,
                                images_dir,
                                p_idx,
                                pdf_password,
                                fitz_handle,
                                plumber_handle,
                            )
                        except PDFPasswordRequiredError:
                            raise
                        except Exception as page_exc:
                            failed_pages.append({"page": p_idx + 1, "error": str(page_exc)})
                            text_pages.append({
                                "page": p_idx + 1,
                                "text": "",
                                "is_scanned": True,
                                "ocr_engine": "failed",
                                "word_count": 0,
                                "preview_path": "",
                                "error": str(page_exc),
                            })
                            continue

                        tp = p_res["text_page"]
                        if not (tp.get("text") or "").strip():
                            failed_pages.append({"page": p_idx + 1, "error": "Blank page or zero extractable text"})
                        text_pages.append(tp)
                        tables.extend(p_res["tables"])
                        extracted_images.extend(p_res["extracted_images"])
                        if (p_idx + 1) % 5 == 0:
                            gc.collect()
                            if sys.platform.startswith("linux"):
                                try:
                                    ctypes.CDLL("libc.so.6").malloc_trim(0)
                                except Exception:
                                    pass

                        pct = 15 + int(((p_idx + 1) / max(page_count, 1)) * 16)
                        mode_tag = f"OCR ({tp['ocr_engine']})" if tp["is_scanned"] else "Selectable PDF text"
                        if page_count <= 8 or (p_idx % progress_stride == 0) or p_idx == page_count - 1:
                            await self._step(
                                db_session, job, document_id, "ocr", "running", pct,
                                f"Page {p_idx + 1}/{page_count}: {mode_tag} ({len(p_res['tables'])} table(s))",
                            )

                        # Skip un-stitched mid-page streaming for multi-report academic/assessment docs (wait until stitch + classification)
                        first_txt_low = f"{document.filename} {tp.get('text', '')[:600]}".lower()
                        looks_sectioned_report = any(
                            k in first_txt_low for k in ("attendance", "attendence", "assessment report", "register no", "cia ", "mark details")
                        )
                        if (
                            eff_mode == "auto"
                            and dest_path
                            and not sep_mode
                            and not looks_sectioned_report
                            and page_count >= 2
                            and p_res["tables"]
                        ):
                            early_tab = (worksheet_name or (active_conn.default_worksheet if active_conn else None) or (user_cfg.default_worksheet_name if user_cfg else None) or "Sheet1")
                            early_recs = []
                            for t_obj in p_res["tables"]:
                                early_recs.extend(self.extractor._extract_from_table(t_obj["headers"], t_obj["rows"], tp.get("page", p_idx + 1)))
                            valid_early = [r for r in self.extractor.validate_records(early_recs) if r.get("validation_status") != "needs_review"]
                            if valid_early:
                                early_payload = self._to_excel_payload(valid_early, document.filename)
                                try:
                                    e_res = await excel_dispatch(
                                        sid_scope,
                                        "update_workbook",
                                        {
                                            "file_path": dest_path,
                                            "worksheet_name": early_tab,
                                            "records": early_payload,
                                            "column_mapping": None,
                                            "duplicate_handling": dup_mode,
                                            "create_missing_columns": create_cols,
                                            "force_incompatible_columns": False,
                                            "approved_paths": all_approved_paths,
                                        },
                                        ExcelAutomationEngine.update_workbook_records,
                                        file_path_str=dest_path,
                                        worksheet_name=early_tab,
                                        records_to_insert=early_payload,
                                        column_mapping=None,
                                        duplicate_handling=dup_mode,
                                        create_missing_columns=create_cols,
                                        force_incompatible_columns=False,
                                        approved_paths=all_approved_paths,
                                    )
                                    if e_res.get("verified") and e_res.get("status") != "awaiting_approval":
                                        streamed_rows_added += int(e_res.get("rows_added", 0))
                                        streamed_rows_updated += int(e_res.get("rows_updated", 0))
                                        streamed_excel_result = e_res
                                        await self._step(
                                            db_session, job, document_id, "excel_writing", "running", pct,
                                            f"Streamed Page {p_idx + 1} validated table to Excel (+{e_res['rows_added']} rows saved)",
                                            e_res,
                                        )
                                except Exception as stream_err:
                                    logger.debug(f"Early table stream deferred to final write: {stream_err}")
                        # Briefly yield control to uvicorn HTTP/WebSocket handlers on 0.15 vCPU containers
                        await asyncio.sleep(0.05)
                finally:
                    if fitz_handle is not None:
                        fitz_handle.close()
                    if plumber_handle is not None:
                        try:
                            plumber_handle.close()
                        except Exception:
                            pass

                tables = self.parser.stitch_multipage_tables(tables)
            else:
                await self._step(db_session, job, document_id, "reading", "completed", 12, f"Loaded {document.filename}")
                await self._step(db_session, job, document_id, "ocr", "running", 18, f"Preprocessing & running OCR on {document.filename}")
                parsed = await asyncio.to_thread(self.parser.parse_document, file_path, images_dir, pdf_password)
                page_count = parsed.get("page_count", 1)
                document.page_count = page_count
                text_pages = parsed.get("text_pages", [])
                tables = parsed.get("tables", [])
                extracted_images = parsed.get("extracted_images", [])
                failed_pages = parsed.get("failed_pages", [])

            gc.collect()
            if sys.platform.startswith("linux"):
                try:
                    ctypes.CDLL("libc.so.6").malloc_trim(0)
                except Exception:
                    pass

            document.failed_pages_json = json.dumps(failed_pages) if failed_pages else None
            if failed_pages:
                await self._step(
                    db_session, job, document_id, "ocr", "needs_review", 32,
                    f"Completed OCR with {len(failed_pages)} page warning(s): pages {[fp['page'] for fp in failed_pages[:6]]}",
                    {"failed_pages": failed_pages},
                )

            for tp in text_pages:
                tp["text"] = DocumentNormalizer.normalize_text(tp.get("text", ""))

            page_texts_payload = [
                {
                    "page": tp.get("page", 1),
                    "text": tp.get("text", ""),
                    "is_scanned": bool(tp.get("is_scanned", False)),
                    "ocr_engine": tp.get("ocr_engine", "native"),
                    "word_count": tp.get("word_count", 0),
                    "preview_url": f"/api/documents/{document_id}/pages/{tp.get('page', 1)}/preview",
                }
                for tp in text_pages
            ]
            full_text = "\n\n".join(f"--- Page {p['page']} ---\n{p['text']}" for p in page_texts_payload)
            document.full_text = full_text
            document.page_texts_json = json.dumps(page_texts_payload, ensure_ascii=False)
            await self._step(db_session, job, document_id, "ocr", "completed", 34, f"OCR & text extraction finished across {page_count} page(s)")

            # 5. INTELLIGENT DOCUMENT CLASSIFICATION BEFORE ANY SPECIALIZED VISION/RAILWAY PIPELINE
            await self._check_cancelled(db_session, job)
            all_scanned_pages = bool(text_pages) and all(bool(tp.get("is_scanned")) for tp in text_pages)
            has_form_fields = any(bool(tp.get("form_fields")) for tp in text_pages)
            pdf_page_metrics: List[Dict[str, Any]] = []
            if file_path.suffix.lower() == ".pdf" and file_path.exists():
                from app.services.engineering_pdf_inspector import EngineeringPdfInspector
                pdf_page_metrics = await asyncio.to_thread(
                    EngineeringPdfInspector.inspect_pdf_pages, file_path
                )

            classification = await asyncio.to_thread(
                self.classifier.classify,
                full_text,
                document.filename,
                tables=tables,
                is_scanned_doc=all_scanned_pages,
                has_form_fields=has_form_fields,
                file_type=document.file_type,
                page_metrics=pdf_page_metrics,
            )
            domain = classification["domain"]
            document.domain = domain
            document.domain_confidence = classification["confidence"]

            # 5b. LARGE-FORMAT ENGINEERING / RAILWAY SIGNALLING TILED SPATIAL & GRAPH PIPELINE
            eng_report = None
            railway_graph = None
            is_large_eng_sheet = any(bool(m.get("is_large_engineering_sheet")) for m in pdf_page_metrics)
            if (
                file_path.suffix.lower() == ".pdf"
                and file_path.exists()
                and (is_large_eng_sheet or domain in ("railway_signalling", "engineering_drawing"))
            ):
                from app.services.engineering_pdf_inspector import EngineeringPdfInspector
                from app.services.engineering_drawing_agent import EngineeringDrawingAgent
                from app.services.railway_graph_builder import RailwayGraphBuilder

                await self._step(
                    db_session, job, document_id, "vector_extraction", "running", 35,
                    f"Extracting CAD vectors, high-res tiles & OCR for {document.filename}",
                )
                eng_inspector = EngineeringPdfInspector(ocr_service=self.parser.ocr)
                eng_payload = await asyncio.to_thread(
                    eng_inspector.extract_engineering_document,
                    file_path,
                    pdf_page_metrics,
                )
                vec_list = eng_payload.get("vector_segments") or []
                vec_corridors = sum(len(v.get("track_corridors") or []) for v in vec_list)
                await self._step(
                    db_session, job, document_id, "vector_extraction", "completed", 38,
                    f"Extracted {vec_corridors} CAD track corridor(s) and {len(eng_payload.get('ocr_boxes') or [])} spatial text box(es)",
                )

                await self._step(
                    db_session, job, document_id, "component_detection", "running", 40,
                    "Detecting signals, points, routes, level crossings, curves & aspect charts",
                )
                eng_agent = EngineeringDrawingAgent()
                eng_report = await asyncio.to_thread(
                    eng_agent.extract,
                    document.filename,
                    eng_payload,
                    text_pages,
                    classification,
                )

                # Enrich text_pages & full_text with deduplicated tiled CAD text so RAG captures every annotation
                tile_by_page: Dict[int, List[str]] = {}
                for ob in eng_payload.get("ocr_boxes") or []:
                    pno_ob = int(ob.get("page", 1))
                    txt_ob = str(ob.get("text") or "").strip()
                    if txt_ob:
                        tile_by_page.setdefault(pno_ob, []).append(txt_ob)
                for tp in text_pages:
                    pno_tp = int(tp.get("page", 1))
                    extra_tokens = tile_by_page.get(pno_tp) or []
                    if extra_tokens:
                        existing_norm = str(tp.get("text") or "")
                        seen_lines = set(existing_norm.splitlines())
                        add_lines = [t for t in dict.fromkeys(extra_tokens) if t not in seen_lines]
                        if add_lines:
                            combined_tp = (existing_norm + "\n" + "\n".join(add_lines)).strip()
                            tp["text"] = combined_tp
                            tp["word_count"] = len(combined_tp.split())
                            tp["ocr_engine"] = "tiled_cad_hybrid"
                page_texts_payload = [
                    {
                        "page": tp.get("page", 1),
                        "text": tp.get("text", ""),
                        "is_scanned": tp.get("is_scanned", False),
                        "ocr_engine": tp.get("ocr_engine", "digital"),
                        "word_count": tp.get("word_count", 0),
                    }
                    for tp in text_pages
                ]
                full_text = "\n\n".join(f"--- Page {p['page']} ---\n{p['text']}" for p in page_texts_payload)
                document.full_text = full_text
                document.page_texts_json = json.dumps(page_texts_payload, ensure_ascii=False)

                # Re-run intelligent classification with enriched tiled text & vector metrics
                classification = await asyncio.to_thread(
                    self.classifier.classify,
                    full_text,
                    document.filename,
                    tables=tables,
                    is_scanned_doc=all_scanned_pages,
                    has_form_fields=has_form_fields,
                    file_type=document.file_type,
                    page_metrics=pdf_page_metrics,
                )
                domain = classification["domain"]
                document.domain = domain
                document.domain_confidence = classification["confidence"]
                eng_report.document_type = domain

                # Replace giant outer page-border frame tables with genuine structured engineering tables
                clean_eng_tables: List[Dict[str, Any]] = []
                up_chart_rows = [c for c in eng_report.aspect_charts if c.direction == "UP"]
                dn_chart_rows = [c for c in eng_report.aspect_charts if c.direction == "DN"]
                for ch_dir, ch_rows in (("UP", up_chart_rows), ("DN", dn_chart_rows)):
                    if not ch_rows:
                        continue
                    cols = ["Line No."] + list(ch_rows[0].signal_columns.keys())
                    mat = [[r.line_no] + [r.signal_columns.get(k, "") for k in ch_rows[0].signal_columns.keys()] for r in ch_rows]
                    clean_eng_tables.append({
                        "page": 1,
                        "title": f"Signal Aspect Control Chart ({ch_dir})",
                        "headers": cols,
                        "rows": mat,
                        "extraction_method": "tiled_vector_table",
                        "confidence": 0.96,
                    })
                if eng_report.routes:
                    clean_eng_tables.append({
                        "page": 1,
                        "title": "Route & Signal Overlaps Table",
                        "headers": ["Route ID", "Source Signal", "Direction", "Overlap / Destination", "Points"],
                        "rows": [
                            [r.route_id, r.source_signal, r.section_mapping, r.destination_or_overlap, r.points_and_conditions]
                            for r in eng_report.routes[:60]
                        ],
                        "extraction_method": "tiled_vector_table",
                        "confidence": 0.95,
                    })
                if eng_report.level_crossings:
                    clean_eng_tables.append({
                        "page": 1,
                        "title": "Level Crossing Schedule",
                        "headers": ["LC No.", "Class", "Manning", "Chainage", "KM Ref", "OHE Mast", "TVU"],
                        "rows": [
                            [lc.lc_number, lc.classification, lc.manning_status, lc.chainage, lc.km_reference, lc.ohe_mast_ref, lc.tvu_details]
                            for lc in eng_report.level_crossings
                        ],
                        "extraction_method": "spatial_clustering",
                        "confidence": 0.96,
                    })
                if eng_report.approvals:
                    clean_eng_tables.append({
                        "page": 1,
                        "title": "Approval & Digital Signature Block",
                        "headers": ["Designation", "Signatory Name", "Digital Signature Text", "Signature Date"],
                        "rows": [
                            [ap.designation, ap.name, ap.digital_signature_text, ap.signature_date]
                            for ap in eng_report.approvals
                        ],
                        "extraction_method": "digital_span_alignment",
                        "confidence": 0.99,
                    })
                if clean_eng_tables:
                    tables = clean_eng_tables

                # Persist structured EngineeringDrawingReport & Railway Graph JSON sidecars
                try:
                    self.settings.output_path.mkdir(parents=True, exist_ok=True)
                    eng_json_path = self.settings.output_path / f"eng_report_doc_{document_id}.json"
                    eng_json_path.write_text(
                        json.dumps(eng_report.model_dump(), ensure_ascii=False, indent=2),
                        encoding="utf-8",
                    )
                except Exception as save_exc:
                    logger.warning(f"Failed saving engineering insights JSON for doc {document_id}: {save_exc}")

                await self._step(
                    db_session, job, document_id, "graph_construction", "running", 43,
                    "Constructing coordinate-preserving railway track & signal topology graph",
                )
                graph_builder = RailwayGraphBuilder()
                railway_graph = await asyncio.to_thread(
                    graph_builder.build_graph,
                    document_id,
                    document.filename,
                    eng_report,
                    eng_payload,
                )
                try:
                    from app.models.database_models import RailwayGraphArtifact
                    from app.services.railway_intelligence import RailwaySignallingIntelligenceEngine
                    enriched_graph = RailwaySignallingIntelligenceEngine.enrich_graph_with_intelligence(
                        railway_graph.model_dump(),
                        eng_report_dict=eng_report.model_dump(),
                        inspector_payload=eng_payload,
                        classification=classification,
                    )
                    graph_json_str = json.dumps(enriched_graph, ensure_ascii=False)
                    graph_json_path = self.settings.output_path / f"eng_graph_doc_{document_id}.json"
                    graph_json_path.write_text(graph_json_str, encoding="utf-8")
                    # Persist durably in PostgreSQL/SQLite so graphs survive ephemeral /tmp restarts
                    existing_art = (
                        await db_session.execute(
                            select(RailwayGraphArtifact).where(RailwayGraphArtifact.document_id == document_id)
                        )
                    ).scalar_one_or_none()
                    if existing_art:
                        existing_art.session_id = sid_scope
                        existing_art.graph_json = graph_json_str
                    else:
                        db_session.add(RailwayGraphArtifact(
                            document_id=document_id,
                            session_id=sid_scope,
                            graph_json=graph_json_str,
                        ))
                    await db_session.commit()
                except Exception as g_exc:
                    logger.warning(f"Failed saving railway graph JSON for doc {document_id}: {g_exc}")
                await self._step(
                    db_session, job, document_id, "graph_construction", "completed", 45,
                    f"Constructed railway topology graph ({len(railway_graph.nodes)} nodes, {len(railway_graph.edges)} edges, {railway_graph.uncertain_count} uncertain)",
                )

            # 6. VISION & DIAGRAM ANALYSIS (Strictly routed by Document Classification; NEVER runs Railway CV on Academic/Tabular/Financial logos)
            vision_health = self.vision_service.get_health()
            await self._step(
                db_session, job, document_id, "vision_analysis", "running", 38,
                f"Classified as {classification['domain_label']} ({round(classification['confidence']*100)}%) — analyzing visual regions ({vision_health['provider']})",
            )

            diagram_analyses: List[Dict[str, Any]] = []
            vision_signals: List[Dict[str, Any]] = []
            detected_railway_signals: List[Dict[str, Any]] = []
            seen_pages_vision = set()
            is_standalone_image = (
                (document.file_type or "").lower() in ("image", "png", "jpg", "jpeg", "bmp", "webp", "tiff", "tif", ".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tiff", ".tif")
                or file_path.suffix.lower() in (".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tiff", ".tif")
            )

            from app.services.railway_signal_analyzer import RailwaySignalAnalyzer, SAFETY_NOTICE

            # On multi-page academic/spreadsheet/financial/legal/medical/form PDFs with extracted tables, skip running OpenCV diagram detection over repeated logos
            skip_embedded_logo_cv = (not is_standalone_image) and (
                eng_report is not None
                or (
                    domain in (
                        "academic_attendance", "spreadsheet_tabular", "financial_invoice",
                        "financial_statement", "banking_statement", "expense_report",
                        "inventory_stock", "medical_lab", "legal_contract", "hr_payroll", "form_application",
                    )
                    and (bool(tables) or domain in ("legal_contract", "form_application"))
                )
            )

            if not skip_embedded_logo_cv:
                for idx, img_info in enumerate(extracted_images, start=1):
                    await self._check_cancelled(db_session, job)
                    pno = int(img_info.get("page_number", 1))
                    seen_pages_vision.add(pno)
                    img_p = Path(img_info["image_path"])
                    orig_img_p = Path(img_info.get("original_image_path") or img_info["image_path"])
                    cv_res = await asyncio.to_thread(
                        self.diagram_analyzer.analyze_image,
                        str(img_p),
                        img_info.get("ocr_boxes"),
                        bool(img_info.get("ocr_already_run")),
                    )
                    page_txt_hint = next((tp["text"] for tp in text_pages if tp.get("page") == pno), "")

                    vision_res = await self.vision_service.analyze_page_or_diagram(
                        orig_img_p, ocr_context=page_txt_hint, page_number=pno
                    )
                    provider = vision_res.get("provider", "local_cv_ocr")

                    if vision_res.get("raw_vision_output"):
                        structured = vision_res.get("structured") or {}
                        cv_res["description"] = vision_res.get("description") or cv_res["description"]
                        cv_res["confidence"] = max(cv_res.get("confidence", 0.7), float(vision_res.get("confidence", 0.9)))
                        if structured.get("diagram_type"):
                            cv_res["diagram_type"] = structured["diagram_type"]
                        cv_res["needs_review"] = cv_res["confidence"] < 0.72 or bool(structured.get("uncertain_fields"))
                        self._merge_vision_structured_findings(structured, pno, tables, vision_signals)

                    fname = img_info.get("filename") or orig_img_p.name
                    image_url = f"/outputs/doc_{document_id}/images/{fname}"

                    # Dedicated Railway Signal CV analysis ONLY when genuinely signal-relevant (never on academic/business PDFs)
                    if await asyncio.to_thread(
                        RailwaySignalAnalyzer.should_analyze,
                        document.filename,
                        domain,
                        page_txt_hint or full_text,
                        orig_img_p,
                        bool(tables),
                        is_standalone_image,
                    ):
                        sig_records = await RailwaySignalAnalyzer.analyze_image(
                            image_path=orig_img_p,
                            document_id=document_id,
                            image_filename=document.filename,
                            image_reference=image_url,
                            vision_service=self.vision_service,
                            ocr_hint=page_txt_hint,
                            skip_redundant_ocr=bool(img_info.get("ocr_already_run") and page_txt_hint.strip()),
                        )
                        for sr in sig_records:
                            detected_railway_signals.append(sr)
                            meta_blob = sr.get("metadata") or {}
                            db_session.add(RailwaySignalRecord(
                                document_id=document_id,
                                session_id=sid_scope,
                                image_filename=sr["image_filename"],
                                signal_id=sr.get("signal_id"),
                                signal_type=sr.get("signal_type"),
                                signal_head_number=sr.get("signal_head_number"),
                                visible_light_color_json=json.dumps([sr.get("visible_light_color")], ensure_ascii=False),
                                illumination_status=sr.get("illumination_status") or "UNKNOWN",
                                light_positions_json=json.dumps([sr.get("light_position")], ensure_ascii=False),
                                visible_aspect_count=sr.get("number_of_visible_aspects"),
                                extracted_text_json=json.dumps([sr.get("extracted_text") or ""], ensure_ascii=False),
                                confidence_score=sr.get("confidence_score"),
                                verification_status="REVIEW_REQUIRED",
                                image_reference=sr.get("image_reference") or image_url,
                                bbox_json=json.dumps(meta_blob.get("lenses", []), ensure_ascii=False),
                                analysis_notes=meta_blob.get("notes") or SAFETY_NOTICE,
                                extraction_timestamp=sr["extraction_timestamp"],
                            ))
                            row_map = RailwaySignalAnalyzer.to_excel_structured_row(sr)
                            vision_signals.append({
                                "category": "Railway Signal Inspection",
                                "field_name": sr.get("signal_id") or f"Signal Head #{sr.get('signal_head_number', 1)}",
                                "value": f"{sr.get('visible_light_color')} ({sr.get('illumination_status')})",
                                "unit": f"{sr.get('number_of_visible_aspects', 0)} aspects",
                                "confidence": float(sr.get("confidence_score") or 0.5),
                                "page_number": pno,
                                "source_type": "railway_signal_cv",
                                "validation_status": "needs_review",
                                "validation_note": SAFETY_NOTICE,
                                "structured_row": row_map,
                            })
                        cv_res["diagram_type"] = "railway_signal_image"
                        cv_res["needs_review"] = True
                        sig_desc = "; ".join(
                            f"Head#{r['signal_head_number']}: {r['visible_light_color']} [{r['illumination_status']}]"
                            for r in sig_records
                        )
                        if sig_desc:
                            cv_res["description"] = f"Railway Signal Inspection (REVIEW_REQUIRED): {sig_desc}"
                    db_session.add(ExtractedDiagram(
                        document_id=document_id,
                        page_number=pno,
                        diagram_index=idx,
                        filename=fname,
                        image_path=str(img_p),
                        image_url=image_url,
                        diagram_type=cv_res.get("diagram_type", "technical_diagram"),
                        provider=provider,
                        description=cv_res.get("description", ""),
                        components_json=json.dumps(cv_res.get("components", []), ensure_ascii=False),
                        connections_json=json.dumps(cv_res.get("connections", []), ensure_ascii=False),
                        symbols_json=json.dumps(cv_res.get("symbols", []), ensure_ascii=False),
                        labels_json=json.dumps(cv_res.get("labels", []), ensure_ascii=False),
                        measurements_json=json.dumps(cv_res.get("measurements", []), ensure_ascii=False),
                        confidence=float(cv_res.get("confidence", 0.7)),
                        needs_review=bool(cv_res.get("needs_review", False)),
                    ))
                    diagram_analyses.append({
                        "page_number": pno,
                        "filename": fname,
                        "image_path": str(img_p),
                        "image_url": image_url,
                        "provider": provider,
                        **cv_res,
                    })

                if self.vision_service.is_configured():
                    for tp in text_pages:
                        pno = int(tp.get("page", 1))
                        if pno in seen_pages_vision:
                            continue
                        if tp.get("ocr_engine") in ("text", "pandas_excel"):
                            continue
                        if not tp.get("is_scanned") and any(t.get("page") == pno for t in tables):
                            continue
                        prev_p = Path(tp.get("preview_path", ""))
                        if prev_p.exists():
                            v_res = await self.vision_service.analyze_page_or_diagram(
                                prev_p, ocr_context=tp.get("text", ""), page_number=pno
                            )
                            if v_res.get("structured"):
                                self._merge_vision_structured_findings(v_res["structured"], pno, tables, vision_signals)

            if detected_railway_signals and domain in ("general_technical", "scanned_document", "general"):
                classification["domain"] = "railway_signalling"
                classification["domain_label"] = "Railway Signalling & Technical Control"
                classification["confidence"] = max(float(classification.get("confidence", 0.5)), 0.90)
                domain = classification["domain"]
                document.domain = domain
                document.domain_confidence = classification["confidence"]

            persisted_tables = []
            for idx_t, tbl in enumerate(tables, start=1):
                headers = tbl.get("headers", [])
                rows = tbl.get("rows", [])
                if not headers or not rows:
                    continue
                db_session.add(ExtractedTable(
                    document_id=document_id,
                    page_number=int(tbl.get("page", 1)),
                    table_index=idx_t,
                    title=tbl.get("title") or tbl.get("sheet_name") or f"Table {idx_t} (Page {tbl.get('page', 1)})",
                    category="Detected Table",
                    headers_json=json.dumps(headers, ensure_ascii=False),
                    rows_json=json.dumps(rows, ensure_ascii=False),
                    row_count=len(rows),
                    col_count=len(headers),
                    confidence=float(tbl.get("confidence", 0.90)),
                    extraction_method=str(tbl.get("extraction_method", "pdfplumber")),
                ))
                persisted_tables.append(tbl)
            await db_session.flush()

            await self._step(
                db_session, job, document_id, "table_extraction", "completed", 46,
                f"Detected {len(persisted_tables)} table(s) across {page_count} page(s)",
            )
            await self._step(
                db_session, job, document_id, "vision_analysis", "completed", 50,
                f"Analyzed {len(diagram_analyses)} diagram/visual region(s) ({vision_health['provider']})",
            )

            # 7. CHUNKING
            await self._check_cancelled(db_session, job)
            await self._step(db_session, job, document_id, "chunking", "running", 54, "Normalizing & building structure-aware RAG chunks")
            chunks = await asyncio.to_thread(
                StructureAwareChunker.build_chunks,
                document_id=document_id,
                session_id=sid_scope,
                filename=document.filename,
                content_hash=file_hash,
                domain=domain,
                text_pages=text_pages,
                tables=persisted_tables,
                diagram_analyses=diagram_analyses,
                engineering_report=eng_report,
                railway_graph=railway_graph,
            )
            await self._step(
                db_session, job, document_id, "chunking", "completed", 58,
                f"Built {len(chunks)} structure-aware chunk(s) preserving headings, row/col headers & page refs",
            )

            # 8 & 9. EMBEDDINGS & VECTOR STORAGE
            await self._check_cancelled(db_session, job)
            await self._step(db_session, job, document_id, "embeddings", "running", 62, f"Generating dense embeddings for {len(chunks)} chunk(s)")
            indexed_chunks, vec_stats = await asyncio.to_thread(
                RagDocumentEngine.index_chunks_to_vector_db,
                document_id=document_id,
                session_id=sid_scope,
                chunks=chunks,
            )
            await self._step(
                db_session, job, document_id, "embeddings", "completed", 67,
                f"Generated {vec_stats['vector_count']} {vec_stats['embedding_dim']}-d embedding(s) via {vec_stats['embedding_model']}",
            )

            await self._step(db_session, job, document_id, "vector_storage", "running", 70, "Storing vectors in persistent ChromaDB & SQLite chunk store")
            await RagDocumentEngine.persist_chunks_to_sqlite(db_session, document_id, sid_scope, indexed_chunks)
            document.rag_indexed = True
            document.rag_chunk_count = len(indexed_chunks)
            await self._step(
                db_session, job, document_id, "vector_storage", "completed", 74,
                f"Stored {len(indexed_chunks)} vectors in ChromaDB ({vec_stats.get('collection_total_vectors', len(indexed_chunks))} collection total)",
            )

            # 10 & 11. RETRIEVAL & STRUCTURED EXTRACTION
            await self._check_cancelled(db_session, job)
            await self._step(
                db_session, job, document_id, "retrieval", "running", 78,
                "Running hybrid ChromaDB Cosine + BM25 + Metadata-Filtered retrieval",
            )

            raw_records: List[Dict[str, Any]] = []
            raw_records.extend(vision_signals)

            specialized_recs: List[Dict[str, Any]] = []
            if domain == "academic_attendance":
                from app.services.academic_extractor import AcademicReportExtractor
                acad_res = await asyncio.to_thread(AcademicReportExtractor.extract_reports, text_pages, persisted_tables)
                specialized_recs = acad_res.get("records", [])
            elif domain == "banking_statement":
                specialized_recs = await asyncio.to_thread(self.specialized_extractor.extract_banking_records, text_pages, persisted_tables)
            elif domain in ("railway_signalling", "engineering_drawing", "engineering_spec") and railway_graph is not None and eng_report is not None:
                from app.services.railway_graph_builder import RailwayGraphBuilder
                specialized_recs = await asyncio.to_thread(
                    RailwayGraphBuilder.to_railway_excel_records, railway_graph, eng_report, document.filename
                )
            elif domain in ("railway_signalling", "engineering_drawing", "engineering_spec") and eng_report is not None:
                from app.services.engineering_drawing_agent import EngineeringDrawingAgent
                specialized_recs = await asyncio.to_thread(
                    EngineeringDrawingAgent.to_excel_sheet_records, eng_report, document.filename
                )
            elif domain == "railway_signalling":
                specialized_recs = await asyncio.to_thread(self.specialized_extractor.extract_railway_records, text_pages, persisted_tables, diagram_analyses)
            elif domain == "financial_invoice":
                specialized_recs = await asyncio.to_thread(self.specialized_extractor.extract_invoice_records, text_pages, persisted_tables)
            elif domain == "financial_statement":
                specialized_recs = await asyncio.to_thread(self.specialized_extractor.extract_financial_statement_records, text_pages, persisted_tables)
            elif domain == "inventory_stock":
                specialized_recs = await asyncio.to_thread(self.specialized_extractor.extract_inventory_records, text_pages, persisted_tables)
            elif domain == "expense_report":
                specialized_recs = await asyncio.to_thread(self.specialized_extractor.extract_expense_records, text_pages, persisted_tables)
            elif domain == "medical_lab":
                specialized_recs = await asyncio.to_thread(self.specialized_extractor.extract_medical_lab_records, text_pages, persisted_tables)
            elif domain == "legal_contract":
                specialized_recs = await asyncio.to_thread(self.specialized_extractor.extract_legal_contract_records, text_pages, persisted_tables)
            elif domain == "hr_payroll":
                specialized_recs = await asyncio.to_thread(self.specialized_extractor.extract_hr_payroll_records, text_pages, persisted_tables)
            elif domain == "form_application":
                specialized_recs = await asyncio.to_thread(self.specialized_extractor.extract_form_application_records, text_pages, persisted_tables)
            elif domain == "report_narrative":
                specialized_recs = await asyncio.to_thread(self.specialized_extractor.extract_narrative_report_records, text_pages, persisted_tables)

            has_specialized_rows = any(r.get("structured_row") is not None for r in specialized_recs)
            skip_gen_tables = has_specialized_rows or bool(vision_signals)
            skip_gen_text = bool(vision_signals) or (
                eng_report is not None and has_specialized_rows
            ) or (
                domain in (
                    "academic_attendance", "banking_statement", "financial_invoice", "cost_estimation",
                    "financial_statement", "inventory_stock", "expense_report",
                    "medical_lab", "legal_contract", "hr_payroll", "form_application",
                )
                and has_specialized_rows
            )
            eff_diagrams = [] if vision_signals else diagram_analyses

            general_records = await self.extractor.extract_structured_data(
                document_id=document_id,
                text_pages=text_pages,
                tables=persisted_tables,
                diagram_analyses=eff_diagrams,
                db_session=None,
                skip_table_extraction=skip_gen_tables,
                skip_text_extraction=skip_gen_text,
                domain=domain,
            )
            if vision_signals:
                # For railway signal images, avoid mixing noisy generic regex/diagram lines into signal records
                raw_records.extend([r for r in specialized_recs if r.get("source_type") == "table"])
            else:
                if persisted_tables and any(r.get("source_type") == "table" for r in general_records):
                    # When real tables exist, drop raw text Measurement/Part fragment noise unless user requested custom fields
                    clean_general = [r for r in general_records if r.get("source_type") == "table" or r.get("category") == "Specifications"]
                    raw_records.extend(clean_general or general_records)
                else:
                    raw_records.extend(general_records)
                raw_records.extend(specialized_recs)
            deduped = await asyncio.to_thread(self.extractor._deduplicate_records, raw_records)

            rag_analysis = await RagDocumentEngine.analyze_with_rag(
                db_session=db_session,
                document_id=document_id,
                session_id=sid_scope,
                filename=document.filename,
                domain=domain,
                indexed_chunks=indexed_chunks,
                existing_records=deduped,
                target_fields=target_fields,
            )
            await self._step(
                db_session, job, document_id, "retrieval", "completed", 82,
                f"Retrieved {rag_analysis['retrieved_chunks_count']} ranked evidence chunk(s) — {rag_analysis['context_summary']}",
            )

            # 12. STRUCTURED EXTRACTION & VALIDATION
            await self._check_cancelled(db_session, job)
            grounded_records = rag_analysis["records"]
            validated = self.extractor.validate_records(grounded_records)
            if not worksheet_name:
                self._assign_heterogeneous_table_worksheets(validated, document_id, domain)

            for r in validated:
                db_session.add(ExtractedData(
                    document_id=document_id,
                    category=r.get("category"),
                    field_name=r.get("field_name", "Field"),
                    value=str(r.get("value", "")),
                    unit=r.get("unit"),
                    confidence=float(r.get("confidence", 0.8)),
                    page_number=int(r.get("page_number", 1)),
                    source_type=r.get("source_type", "text"),
                    structured_json=json.dumps(r["structured_row"], ensure_ascii=False) if r.get("structured_row") else None,
                    validation_status=r.get("validation_status", "valid"),
                    validation_note=r.get("validation_note"),
                    is_approved=(r.get("validation_status", "valid") == "valid"),
                ))
            await db_session.flush()

            document.classification_summary = (
                f"{classification['domain_label']} ({round(classification['confidence'] * 100)}%) | "
                f"{len(persisted_tables)} table(s), {len(diagram_analyses)} diagram(s), "
                f"{len(indexed_chunks)} RAG vector(s)"
            )
            await self._step(
                db_session, job, document_id, "structured_extraction", "completed", 85,
                f"Generated {len(validated)} evidence-grounded structured record(s)",
            )
            needs_review_cnt = sum(1 for r in validated if r.get("validation_status") == "needs_review")
            await self._step(
                db_session, job, document_id, "validation", "completed", 88,
                f"Validated {len(validated)} record(s) against RAG evidence ({needs_review_cnt} flagged for review)",
            )

            # 13, 14, 15 & 16. EXCEL MAPPING, WRITING, SAVING & CELL VERIFICATION
            # Include railway signal CV and flagged academic rows (e.g. scientific-notation IDs) with explicit NEEDS_REVIEW status
            approved_recs = [
                r for r in validated
                if r.get("validation_status") != "needs_review"
                or r.get("source_type") == "railway_signal_cv"
                or domain == "academic_attendance"
                or eng_report is not None
                or (
                    isinstance(r.get("structured_row"), dict)
                    and float(r.get("confidence", 0.0)) >= 0.85
                    and bool(r.get("validation_note"))
                )
            ]
            payload = self._to_excel_payload(approved_recs, document.filename)
            struct_rows = [p for p in payload if "structured_row" in p]
            non_table_rows = [p for p in payload if "structured_row" not in p]
            if struct_rows:
                # Preserve every detected table row in its exact table sheet AND also append
                # distinct RAG/contextual findings into a clean companion RAG sheet so nothing is dropped.
                table_val_norms = {
                    str(v).strip().lower()
                    for p in struct_rows
                    for k, v in (p.get("structured_row") or {}).items()
                    if not str(k).startswith("_") and v is not None and str(v).strip()
                }
                rag_tab = (
                    f"RAG_Doc{document_id}"
                    if (not worksheet_name and len(struct_rows) > 0 and eng_report is None)
                    else ""
                )[:31]
                extra_rag_rows: List[Dict[str, Any]] = []
                for p in non_table_rows:
                    val_txt = str(p.get("value") or "").strip()
                    if not val_txt or val_txt.lower() in table_val_norms:
                        continue
                    enriched_p = dict(p)
                    sr_payload: Dict[str, Any] = {
                        "Category": p.get("category") or "RAG Finding",
                        "Field Name": p.get("field_name") or "Field",
                        "Extracted Value": val_txt,
                        "Unit": p.get("unit") or "",
                        "Page": p.get("page_number", 1),
                        "Confidence": p.get("confidence", 0.85),
                    }
                    if rag_tab:
                        sr_payload["_worksheet"] = rag_tab
                    enriched_p["structured_row"] = sr_payload
                    extra_rag_rows.append(enriched_p)
                to_insert = struct_rows + extra_rag_rows
            else:
                to_insert = payload

            # Zero-config automation when user has NOT explicitly disconnected and NO workbook is set yet,
            # OR when an auto-provisioned /tmp workbook vanished after a Render container restart.
            from app.services.agent_relay import agent_relay
            is_missing_auto_wb = bool(
                dest_path
                and Path(dest_path).name == "ExcelFlow_Auto_Output.xlsx"
                and not Path(dest_path).exists()
                and not agent_relay.has_online_agent(sid_scope)
            )
            auto_provisioned = False
            if eff_mode == "auto" and (not dest_path or is_missing_auto_wb) and not excel_explicit_disconnected:
                target_auto_sheet = (
                    (active_conn.default_worksheet if active_conn else None)
                    or (user_cfg.default_worksheet_name if user_cfg else None)
                    or "Extracted_Data"
                )
                auto_wb = get_session_auto_workbook_path(sid_scope)
                try:
                    live_env = await excel_dispatch(
                        sid_scope,
                        "detect_excel",
                        {"refresh": True},
                        ExcelAutomationEngine.detect_excel_installation,
                        True,
                    )
                    open_wbs = live_env.get("open_workbooks") or []
                    if open_wbs and open_wbs[0].get("file_path"):
                        auto_wb = Path(open_wbs[0]["file_path"])
                        target_auto_sheet = open_wbs[0].get("active_sheet") or target_auto_sheet
                except Exception:
                    pass
                info = None
                try:
                    info = await excel_dispatch(
                        sid_scope,
                        "inspect",
                        {"file_path": str(auto_wb), "approved_paths": [str(auto_wb)]},
                        ExcelAutomationEngine.inspect_workbook,
                        str(auto_wb),
                        [str(auto_wb)],
                    )
                except (FileNotFoundError, zipfile.BadZipFile) as missing_or_corrupt_err:
                    if isinstance(missing_or_corrupt_err, zipfile.BadZipFile):
                        logger.warning(f"Corrupted auto-workbook detected at {auto_wb} ({missing_or_corrupt_err}); recreating cleanly.")
                        try:
                            auto_wb.unlink(missing_ok=True)
                        except Exception:
                            pass
                    info = await excel_dispatch(
                        sid_scope,
                        "create_workbook",
                        {
                            "file_path": str(auto_wb),
                            "worksheet_name": target_auto_sheet,
                            "headers": None,
                            "approved_paths": [str(auto_wb)],
                        },
                        ExcelAutomationEngine.create_new_workbook,
                        str(auto_wb),
                        target_auto_sheet,
                        None,
                        [str(auto_wb)],
                    )
                except (PermissionError, OSError) as wb_lock_err:
                    logger.warning(f"Auto-workbook busy/locked during pre-inspect ({wb_lock_err}); deferring to queue on write.")
                    info = {
                        "file_path": str(auto_wb),
                        "workbook_name": auto_wb.name,
                        "sheets": [{"sheet_name": target_auto_sheet}],
                    }
                dest_path = info["file_path"]
                all_approved_paths.append(dest_path)
                auto_provisioned = True
                if active_conn is None:
                    chosen_auto_tab = (
                        target_auto_sheet
                        if (target_auto_sheet and any(s.get("sheet_name") == target_auto_sheet for s in info.get("sheets", [])))
                        else (info["sheets"][0]["sheet_name"] if info.get("sheets") else "Extracted_Data")
                    )
                    active_conn = ExcelWorkbookConnection(
                        session_id=sid_scope,
                        workbook_name=info["workbook_name"],
                        file_path=dest_path,
                        default_worksheet=chosen_auto_tab,
                        operating_mode="auto",
                        separate_worksheet_per_doc=True,
                        duplicate_handling=dup_mode,
                        create_missing_columns=True,
                        sheets_json=json.dumps(info.get("sheets", []), default=str),
                        is_active=True,
                    )
                    db_session.add(active_conn)
                else:
                    active_conn.file_path = dest_path
                    active_conn.workbook_name = info["workbook_name"]
                    active_conn.sheets_json = json.dumps(info.get("sheets", []), default=str)
                if user_cfg:
                    user_cfg.default_workbook_path = dest_path
                    user_cfg.default_workbook_name = info["workbook_name"]
                    user_cfg.default_worksheet_name = active_conn.default_worksheet
                await db_session.commit()

            excel_result: Optional[Dict[str, Any]] = streamed_excel_result
            if eff_mode == "auto" and excel_explicit_disconnected:
                if to_insert:
                    db_session.add(PendingExcelUpdate(
                        session_id=sid_scope,
                        document_id=document_id,
                        target_file_path=None,
                        worksheet_name=worksheet_name or (user_cfg.default_worksheet_name if user_cfg else None),
                        payload_json=json.dumps(to_insert, ensure_ascii=False),
                        duplicate_handling=dup_mode,
                        status="pending",
                        last_error="Microsoft Excel disconnected — queued safely for automatic retry upon reconnection.",
                    ))
                    document.sync_status = "pending_retry"
                    job.sync_status = "pending_retry"
                    await self._step(
                        db_session, job, document_id, "excel_mapping", "needs_review", 95,
                        f"Excel disconnected — queued {len(to_insert)} validated row(s) in persistent retry queue.",
                    )
                else:
                    document.sync_status = "awaiting_review"
                    job.sync_status = "awaiting_review"
            elif eff_mode == "auto" and dest_path:
                dest_tab = (
                    ExcelAutomationEngine.make_document_worksheet_name(document.filename, document_id)
                    if sep_mode
                    else (worksheet_name or (active_conn.default_worksheet if active_conn else None) or (user_cfg.default_worksheet_name if user_cfg else None) or "Sheet1")
                )
                job.target_workbook_path = dest_path
                job.target_worksheet_name = dest_tab

                await self._step(db_session, job, document_id, "excel_mapping", "running", 90, f"Mapping RAG records to '{dest_tab}' columns")

                if not to_insert:
                    document.sync_status = "awaiting_review"
                    job.sync_status = "awaiting_review"
                    await self._step(
                        db_session, job, document_id, "excel_writing", "needs_review", 95,
                        "All extracted records flagged for review; approve in Extracted Data before writing to Excel.",
                    )
                else:
                    document.sync_status = "writing_to_excel"
                    job.sync_status = "writing_to_excel"
                    await self._step(
                        db_session, job, document_id, "excel_writing", "running", 93,
                        f"Writing {len(to_insert)} validated row(s) into {Path(dest_path).name} ({dest_tab})",
                    )
                    try:
                        saved_map = None
                        if not sep_mode and active_conn and active_conn.column_mappings_json:
                            try:
                                saved_map = json.loads(active_conn.column_mappings_json)
                            except Exception:
                                saved_map = None

                        # Group multi-section reports (e.g. 9 separate CIA attendance/marksheets + companion RAG sheet)
                        has_ws_hints = any(
                            isinstance(x.get("structured_row"), dict) and str(x["structured_row"].get("_worksheet") or "").strip()
                            for x in to_insert
                        )
                        sheet_buckets: Dict[str, List[Dict[str, Any]]] = {}
                        if has_ws_hints:
                            for item_p in to_insert:
                                sr_p = item_p.get("structured_row") if isinstance(item_p.get("structured_row"), dict) else {}
                                ws_hint = str(sr_p.get("_worksheet") or "").strip() if sr_p else ""
                                target_b = ws_hint[:31] if ws_hint else dest_tab[:31]
                                sheet_buckets.setdefault(target_b, []).append(item_p)

                        if len(sheet_buckets) > 1 or (len(sheet_buckets) == 1 and not worksheet_name):
                            agg_added = 0
                            agg_updated = 0
                            agg_skipped = 0
                            agg_cols_added = 0
                            agg_verified = True
                            agg_details: List[str] = []
                            last_res: Dict[str, Any] = {}
                            written_tabs: List[str] = []
                            for b_tab, b_rows in sheet_buckets.items():
                                part_res = await excel_dispatch(
                                    sid_scope,
                                    "update_workbook",
                                    {
                                        "file_path": dest_path,
                                        "worksheet_name": b_tab,
                                        "records": b_rows,
                                        "column_mapping": None,
                                        "duplicate_handling": dup_mode,
                                        "create_missing_columns": True,
                                        "force_incompatible_columns": False,
                                        "approved_paths": all_approved_paths,
                                    },
                                    ExcelAutomationEngine.update_workbook_records,
                                    file_path_str=dest_path,
                                    worksheet_name=b_tab,
                                    records_to_insert=b_rows,
                                    column_mapping=None,
                                    duplicate_handling=dup_mode,
                                    create_missing_columns=True,
                                    force_incompatible_columns=False,
                                    approved_paths=all_approved_paths,
                                )
                                written_tabs.append(b_tab)
                                agg_added += int(part_res.get("rows_added", 0))
                                agg_updated += int(part_res.get("rows_updated", 0))
                                agg_skipped += int(part_res.get("duplicates_skipped", 0))
                                agg_cols_added += int(part_res.get("columns_added", 0))
                                if not part_res.get("verified"):
                                    agg_verified = False
                                if part_res.get("verification_details"):
                                    agg_details.append(f"[{b_tab}] {part_res['verification_details']}")
                                last_res = part_res
                            dest_tab = written_tabs[0] if len(written_tabs) == 1 else ", ".join(written_tabs)[:120]
                            job.target_worksheet_name = dest_tab
                            excel_result = {
                                **last_res,
                                "worksheet_name": dest_tab,
                                "rows_added": agg_added,
                                "rows_updated": agg_updated,
                                "duplicates_skipped": agg_skipped,
                                "columns_added": agg_cols_added,
                                "verified": agg_verified,
                                "verification_details": " | ".join(agg_details)[:1000],
                                "status": "Synchronized" if agg_verified else "Failed",
                            }
                        else:
                            excel_result = await excel_dispatch(
                                sid_scope,
                                "update_workbook",
                                {
                                    "file_path": dest_path,
                                    "worksheet_name": dest_tab,
                                    "records": to_insert,
                                    "column_mapping": saved_map,
                                    "duplicate_handling": dup_mode,
                                    "create_missing_columns": create_cols,
                                    "force_incompatible_columns": False,
                                    "approved_paths": all_approved_paths,
                                },
                                ExcelAutomationEngine.update_workbook_records,
                                file_path_str=dest_path,
                                worksheet_name=dest_tab,
                                records_to_insert=to_insert,
                                column_mapping=saved_map,
                                duplicate_handling=dup_mode,
                                create_missing_columns=create_cols,
                                force_incompatible_columns=False,
                                approved_paths=all_approved_paths,
                            )
                        is_system_auto_book = auto_provisioned or (
                            Path(dest_path).name == "ExcelFlow_Auto_Output.xlsx" and not sep_mode
                        )
                        if is_system_auto_book and excel_result.get("status") == "awaiting_approval":
                            dest_tab = ExcelAutomationEngine.make_document_worksheet_name(document.filename, document_id)
                            job.target_worksheet_name = dest_tab
                            excel_result = await excel_dispatch(
                                sid_scope,
                                "update_workbook",
                                {
                                    "file_path": dest_path,
                                    "worksheet_name": dest_tab,
                                    "records": to_insert,
                                    "column_mapping": None,
                                    "duplicate_handling": dup_mode,
                                    "create_missing_columns": True,
                                    "force_incompatible_columns": False,
                                    "approved_paths": all_approved_paths,
                                },
                                ExcelAutomationEngine.update_workbook_records,
                                file_path_str=dest_path,
                                worksheet_name=dest_tab,
                                records_to_insert=to_insert,
                                column_mapping=None,
                                duplicate_handling=dup_mode,
                                create_missing_columns=True,
                                force_incompatible_columns=False,
                                approved_paths=all_approved_paths,
                            )

                        if excel_result.get("status") == "awaiting_approval":
                            document.sync_status = "awaiting_approval"
                            document.sync_error = excel_result.get("error_message")
                            job.sync_status = "awaiting_approval"
                            await self._step(
                                db_session, job, document_id, "excel_mapping", "needs_review", 96,
                                excel_result.get("error_message") or "Column mismatch requires review",
                                excel_result,
                            )
                        else:
                            is_ok = bool(excel_result.get("verified"))
                            total_added = int(excel_result.get("rows_added", 0)) + streamed_rows_added
                            total_updated = int(excel_result.get("rows_updated", 0)) + streamed_rows_updated
                            document.sync_status = "synchronized" if is_ok else "failed"
                            document.last_synced_at = datetime.now() if is_ok else None
                            job.sync_status = document.sync_status

                            if active_conn:
                                active_conn.last_saved_at = datetime.now()
                                active_conn.total_rows_inserted += total_added
                                active_conn.column_mappings_json = json.dumps(excel_result.get("mapping_used", {}))
                                try:
                                    fresh_info = await excel_dispatch(
                                        sid_scope,
                                        "inspect",
                                        {"file_path": active_conn.file_path, "approved_paths": all_approved_paths},
                                        ExcelAutomationEngine.inspect_workbook,
                                        active_conn.file_path,
                                        all_approved_paths,
                                    )
                                    if fresh_info and fresh_info.get("sheets") is not None:
                                        active_conn.sheets_json = json.dumps(fresh_info["sheets"], default=str)
                                except Exception:
                                    pass
                                await capture_workbook_snapshot(db_session, sid_scope, active_conn, all_approved_paths, commit=False)

                            db_session.add(ExcelSyncAudit(
                                session_id=sid_scope,
                                document_id=document_id,
                                workbook_name=excel_result.get("workbook_name", Path(dest_path).name),
                                file_path=excel_result.get("file_path", dest_path),
                                worksheet_name=dest_tab,
                                engine_used=excel_result.get("engine_used", "openpyxl"),
                                operating_mode=eff_mode,
                                rows_inserted=total_added,
                                rows_updated=total_updated,
                                duplicates_skipped=excel_result.get("duplicates_skipped", 0),
                                columns_added=excel_result.get("columns_added", 0),
                                total_rows_after=excel_result.get("total_rows", 0),
                                inserted_row_numbers_json=json.dumps(excel_result.get("inserted_row_numbers", [])),
                                column_mapping_json=json.dumps(excel_result.get("mapping_used", {})),
                                backup_path=excel_result.get("backup_created", ""),
                                live_excel_updated=bool(excel_result.get("live_excel_updated")),
                                verified=is_ok,
                                verification_details=excel_result.get("verification_details", ""),
                                status="Synchronized" if is_ok else "Failed",
                            ))
                            await self._step(
                                db_session, job, document_id, "workbook_saving", "completed", 96,
                                f"Saved workbook '{Path(dest_path).name}' via {excel_result.get('engine_used')}",
                            )
                            await self._step(
                                db_session, job, document_id, "cell_verification", "completed" if is_ok else "failed", 99,
                                f"Verified [{excel_result.get('engine_used')}]: +{total_added} added, {total_updated} updated in '{dest_tab}'",
                                excel_result,
                            )
                    except (PermissionError, FileNotFoundError) as queue_err:
                        # Lock / temporarily unavailable workbook -> persistent retry queue instead of losing data!
                        db_session.add(PendingExcelUpdate(
                            session_id=sid_scope,
                            document_id=document_id,
                            target_file_path=dest_path,
                            worksheet_name=dest_tab,
                            payload_json=json.dumps(to_insert, ensure_ascii=False),
                            duplicate_handling=dup_mode,
                            status="pending",
                            last_error=str(queue_err),
                        ))
                        document.sync_status = "pending_retry"
                        document.sync_error = str(queue_err)
                        job.sync_status = "pending_retry"
                        await self._step(
                            db_session, job, document_id, "excel_writing", "failed", 96,
                            f"Workbook busy/unavailable ({queue_err}) — queued in persistent retry queue.",
                        )
                    except Exception as xl_err:
                        document.sync_status = "failed"
                        document.sync_error = str(xl_err)
                        job.sync_status = "failed"
                        db_session.add(ExcelSyncAudit(
                            session_id=sid_scope,
                            document_id=document_id,
                            workbook_name=Path(dest_path).name,
                            file_path=dest_path,
                            worksheet_name=dest_tab,
                            engine_used="error",
                            operating_mode=eff_mode,
                            verified=False,
                            status="Failed",
                            error_message=str(xl_err),
                        ))
                        await self._step(
                            db_session, job, document_id, "cell_verification", "failed", 98,
                            f"Excel update failed: {xl_err}",
                        )
            else:
                if not dest_path:
                    document.sync_status = "not_connected"
                    job.sync_status = "not_connected"
                    msg = "No Excel workbook connected yet — RAG vectors & extracted records persisted."
                else:
                    document.sync_status = "awaiting_review"
                    job.sync_status = "awaiting_review"
                    msg = "[Review Mode] Staged for review in Extracted Data before updating Excel."
                await self._step(db_session, job, document_id, "excel_mapping", "completed", 96, msg)

            # Record unified per-destination sync telemetry (Phase 9)
            try:
                from app.services.sync_manager import UnifiedSyncManager, compute_payload_hash
                from app.models.database_models import MicrosoftOAuthConnection, SyncDestinationStatus

                desktop_state = "PENDING"
                if document.sync_status == "synchronized":
                    desktop_state = "SYNCED"
                elif document.sync_status == "failed":
                    desktop_state = "FAILED"
                elif document.sync_status == "pending_retry":
                    desktop_state = "RETRYING"
                elif document.sync_status == "awaiting_review":
                    desktop_state = "REVIEW_REQUIRED"

                await UnifiedSyncManager._upsert_status(
                    db_session,
                    sid_scope,
                    document_id,
                    "desktop",
                    status=desktop_state,
                    target_workbook=Path(dest_path).name if dest_path else None,
                    target_worksheet=(
                        excel_result.get("worksheet_name") if isinstance(excel_result, dict) else (worksheet_name or None)
                    ),
                    payload_hash=compute_payload_hash(to_insert) if (to_insert and desktop_state == "SYNCED") else None,
                    rows_synced=int(excel_result.get("rows_added", 0)) if isinstance(excel_result, dict) else 0,
                    rows_updated=int(excel_result.get("rows_updated", 0)) if isinstance(excel_result, dict) else 0,
                    duplicates_skipped=int(excel_result.get("duplicates_skipped", 0)) if isinstance(excel_result, dict) else 0,
                    last_error=document.sync_error,
                    last_synced_at=document.last_synced_at,
                )

                online_conn = (
                    await db_session.execute(
                        select(MicrosoftOAuthConnection)
                        .where(
                            MicrosoftOAuthConnection.session_id == sid_scope,
                            MicrosoftOAuthConnection.is_connected.is_(True),
                        )
                        .limit(1)
                    )
                ).scalar_one_or_none()

                should_sync_online = bool(
                    eff_mode == "auto"
                    and online_conn
                    and (not user_cfg or getattr(user_cfg, "auto_sync_online", True) is not False)
                )

                if should_sync_online and not worksheet_name and sep_mode:
                    # Per-document dedicated OneDrive workbook:
                    # Every uploaded file creates its OWN brand-new Excel Online workbook
                    # containing multiple formatted worksheets (BOQ + all extracted sheets for railway PDFs,
                    # or separate organized table/period sheets for all other PDFs).
                    from app.services.excel_online_service import ExcelOnlineService

                    per_doc_wb_name = ExcelAutomationEngine.make_document_workbook_name(document.filename, document_id)
                    await self._step(
                        db_session,
                        job,
                        document_id,
                        "excel_writing",
                        "running",
                        97,
                        f"Creating dedicated Microsoft Excel Online workbook '{per_doc_wb_name}' with multiple formatted sheets...",
                    )
                    try:
                        base_boq_bytes: Optional[bytes] = None
                        boq_expected_sheets: List[str] = []
                        if railway_graph is not None:
                            from app.services.railway_channel_boq import build_channel_boq_xlsx_bytes

                            rg_dict_one = railway_graph.model_dump() if hasattr(railway_graph, "model_dump") else dict(railway_graph)
                            _, base_boq_bytes, single_boq_meta = await asyncio.to_thread(
                                build_channel_boq_xlsx_bytes, [rg_dict_one]
                            )
                            boq_expected_sheets = list(single_boq_meta.get("sheet_names") or [])

                        # Build records payload from DB rows using UnifiedSyncManager rules so SK/246 & NEEDS VERIFICATION are preserved
                        doc_db_rows = (
                            await db_session.execute(
                                select(ExtractedData).where(ExtractedData.document_id == document_id)
                            )
                        ).scalars().all()
                        sync_payload = UnifiedSyncManager.build_document_payload(document, doc_db_rows)
                        if not sync_payload and to_insert:
                            sync_payload = to_insert

                        per_doc_xlsx_bytes = await asyncio.to_thread(
                            ExcelAutomationEngine.export_records_to_xlsx_bytes,
                            document.filename,
                            persisted_tables if railway_graph is None else [],
                            sync_payload,
                            base_boq_bytes,
                        )
                        online_svc = ExcelOnlineService()
                        upload_res = await online_svc.upload_formatted_xlsx_and_verify(
                            db=db_session,
                            conn=online_conn,
                            filename=per_doc_wb_name,
                            xlsx_bytes=per_doc_xlsx_bytes,
                            expected_sheets=boq_expected_sheets or None,
                            set_as_selected=True,
                        )
                        is_verified_doc = bool(upload_res.get("verified"))
                        synced_list = upload_res.get("synced_sheets") or []
                        db_session.add(ExcelSyncAudit(
                            session_id=sid_scope,
                            document_id=document_id,
                            workbook_name=upload_res["workbook_name"],
                            file_path=upload_res.get("web_url") or f"graph://onedrive/{upload_res.get('item_id')}",
                            worksheet_name=", ".join(synced_list)[:120],
                            engine_used="microsoft_graph_excel_online_xlsx",
                            operating_mode="auto",
                            rows_inserted=len(sync_payload),
                            rows_updated=0,
                            duplicates_skipped=0,
                            total_rows_after=len(sync_payload),
                            verified=is_verified_doc,
                            verification_details=upload_res.get("verification_details", ""),
                            status="Synchronized" if is_verified_doc else "Uploaded",
                            error_message=None if is_verified_doc else upload_res.get("verification_details"),
                        ))
                        document.sync_status = "synchronized" if is_verified_doc else "failed"
                        document.sync_error = None if is_verified_doc else upload_res.get("verification_details")
                        document.last_synced_at = datetime.now() if is_verified_doc else None
                        job.sync_status = document.sync_status
                        await db_session.commit()
                        await self._step(
                            db_session,
                            job,
                            document_id,
                            "cell_verification",
                            "completed" if is_verified_doc else "failed",
                            99,
                            f"Created new Excel Online workbook '{upload_res['workbook_name']}' ({len(synced_list)} sheet(s): {', '.join(synced_list[:8])}{'...' if len(synced_list) > 8 else ''}) — {upload_res.get('verification_details', '')}",
                            upload_res,
                        )
                    except Exception as per_doc_err:
                        logger.error(f"Per-document Excel Online workbook creation failed for doc #{document_id}: {per_doc_err}")
                        document.sync_status = "failed"
                        document.sync_error = str(per_doc_err)[:400]
                        job.sync_status = "failed"
                        await self._step(
                            db_session,
                            job,
                            document_id,
                            "cell_verification",
                            "failed",
                            99,
                            f"Microsoft Excel Online sync failed: {document.sync_error}",
                        )
                elif should_sync_online and online_conn.selected_item_id:
                    await self._step(
                        db_session,
                        job,
                        document_id,
                        "excel_writing",
                        "running",
                        97,
                        f"Synchronizing extracted records to Microsoft Excel Online '{online_conn.selected_workbook_name}'...",
                    )
                    online_target_sheet = (
                        worksheet_name
                        or (
                            ExcelAutomationEngine.make_document_worksheet_name(document.filename, document_id)
                            if sep_mode
                            else online_conn.selected_worksheet_name
                        )
                    )
                    online_sync_res = await UnifiedSyncManager().sync_document(
                        db_session,
                        document_id=document_id,
                        session_id=sid_scope,
                        destinations=["online"],
                        target_worksheet=online_target_sheet,
                        force=True,
                    )
                    online_dest = (online_sync_res.get("destinations") or {}).get("online") or {}
                    if online_dest.get("status") == "SYNCED" and online_dest.get("verified"):
                        document.sync_status = "synchronized"
                        document.sync_error = None
                        document.last_synced_at = datetime.now()
                        job.sync_status = "synchronized"
                        await self._step(
                            db_session,
                            job,
                            document_id,
                            "cell_verification",
                            "completed",
                            99,
                            online_dest.get("verification_details")
                            or f"Microsoft Excel Online read-back verified ({online_dest.get('rows_synced', 0)} inserted, {online_dest.get('rows_updated', 0)} updated).",
                            online_dest,
                        )
                    elif online_dest.get("status") == "FAILED":
                        document.sync_status = "failed"
                        document.sync_error = online_dest.get("error") or "Microsoft Excel Online synchronization failed."
                        job.sync_status = "failed"
                        await self._step(
                            db_session,
                            job,
                            document_id,
                            "cell_verification",
                            "failed",
                            99,
                            f"Microsoft Excel Online sync failed: {document.sync_error}",
                            online_dest,
                        )

                # Keep consolidated multi-station BOQ rollup updated in background (without replacing the new per-doc active workbook)
                if (
                    eff_mode == "auto"
                    and online_conn
                    and railway_graph is not None
                    and (not user_cfg or getattr(user_cfg, "auto_sync_online", True) is not False)
                ):
                    try:
                        from app.models.database_models import RailwayGraphArtifact
                        from app.services.excel_online_service import ExcelOnlineService
                        from app.services.railway_channel_boq import build_channel_boq_xlsx_bytes

                        rg_dict = railway_graph.model_dump() if hasattr(railway_graph, "model_dump") else dict(railway_graph)
                        all_session_graphs: List[Dict[str, Any]] = []
                        art_rows = (
                            await db_session.execute(
                                select(RailwayGraphArtifact)
                                .where(RailwayGraphArtifact.session_id == sid_scope)
                                .order_by(RailwayGraphArtifact.document_id.asc())
                            )
                        ).scalars().all()
                        for ar in art_rows:
                            if not ar.graph_json or int(ar.document_id) == int(document_id):
                                continue
                            try:
                                parsed_g = json.loads(ar.graph_json)
                                if isinstance(parsed_g, dict):
                                    all_session_graphs.append(parsed_g)
                            except Exception:
                                pass
                        all_session_graphs.append(rg_dict)

                        online_svc = ExcelOnlineService()
                        boq_name, boq_bytes, boq_meta = await asyncio.to_thread(build_channel_boq_xlsx_bytes, all_session_graphs)
                        if len(boq_meta.get("stations") or []) > 1:
                            boq_name = "All_Stations_Channel_BOQ.xlsx"
                            boq_res = await online_svc.upload_formatted_xlsx_and_verify(
                                db=db_session,
                                conn=online_conn,
                                filename=boq_name,
                                xlsx_bytes=boq_bytes,
                                expected_sheets=boq_meta.get("sheet_names") or [],
                                set_as_selected=False,
                            )
                            logger.info(
                                f"Background multi-station BOQ rollup updated: {boq_res.get('workbook_name')} ({boq_res.get('synced_sheets')})"
                            )
                    except Exception as boq_err:
                        logger.warning(f"Background multi-station BOQ rollup note for doc #{document_id}: {boq_err}")
            except Exception as sync_mgr_err:
                logger.warning(f"UnifiedSyncManager hook note for doc #{document_id}: {sync_mgr_err}")

            elapsed = round(time.time() - start_time, 2)
            document.status = "completed"
            document.processed_time = datetime.now()
            document.text_content_summary = full_text[:400]

            job.status = "completed"
            job.current_stage = "completed"
            job.progress_percent = 100
            job.completed_at = datetime.now()
            await db_session.commit()

            await self._step(
                db_session, job, document_id, "completed", "completed", 100,
                f"RAG + Excel pipeline completed in {elapsed}s (Excel: {document.sync_status})",
                {
                    "job_id": job.id,
                    "progress_percent": 100,
                    "sync_status": document.sync_status,
                    "total_records": len(validated),
                    "total_tables": len(persisted_tables),
                    "total_diagrams": len(diagram_analyses),
                    "total_chunks": len(indexed_chunks),
                    "excel_result": excel_result,
                },
            )
            return {
                "job_id": job.id,
                "document_id": document_id,
                "status": "completed",
                "sync_status": document.sync_status,
                "extracted_records_count": len(validated),
                "tables_count": len(persisted_tables),
                "diagrams_count": len(diagram_analyses),
                "rag_chunks_count": len(indexed_chunks),
                "excel_result": excel_result,
                "elapsed_seconds": elapsed,
            }

        except JobCancelledException:
            document.status = "cancelled"
            document.sync_status = "cancelled"
            job.status = "cancelled"
            job.current_stage = "cancelled"
            job.completed_at = datetime.now()
            await self._step(db_session, job, document_id, "cancelled", "cancelled", job.progress_percent, "Cancelled by user")
            await db_session.commit()
            return {"job_id": job.id, "document_id": document_id, "status": "cancelled"}

        except Exception as e:
            logger.error(f"Processing failed for doc #{document_id}: {e}", exc_info=True)
            is_permanent = any(
                tok in str(e).lower()
                for tok in ("password", "unsupported", "corrupted", "not found", "cancelled", "permission denied", "locked")
            )
            if re_raise_transient and not is_permanent:
                await db_session.rollback()
                raise
            document.status = "failed"
            document.sync_status = "failed"
            document.sync_error = str(e)
            job.status = "failed"
            job.error_message = str(e)
            job.completed_at = datetime.now()
            await self._step(db_session, job, document_id, "error", "failed", job.progress_percent, f"Processing failed: {e}")
            await db_session.commit()
            return {"job_id": job.id, "document_id": document_id, "status": "failed", "error": str(e)}
        finally:
            try:
                gc.collect()
                if sys.platform.startswith("linux"):
                    ctypes.CDLL("libc.so.6").malloc_trim(0)
            except Exception:
                pass

    @staticmethod
    def _merge_vision_structured_findings(
        structured: Dict[str, Any],
        page_no: int,
        tables: List[Dict[str, Any]],
        vision_signals: List[Dict[str, Any]],
    ):
        existing_headers_sigs = {
            tuple(str(h).strip().lower() for h in t.get("headers", []))
            for t in tables
            if t.get("page") == page_no
        }
        for vt in structured.get("tables", []) or []:
            vh = [str(x).strip() for x in (vt.get("headers") or []) if str(x).strip()]
            vr = vt.get("rows") or []
            if vh and vr:
                sig = tuple(h.lower() for h in vh)
                if sig not in existing_headers_sigs:
                    tables.append({
                        "page": page_no,
                        "title": vt.get("title") or f"Vision Table (Page {page_no})",
                        "headers": vh,
                        "rows": [[str(c).strip() for c in r] for r in vr],
                        "extraction_method": "vision_ai",
                        "confidence": float(structured.get("confidence", 0.91)),
                    })

        for sig_obj in structured.get("signals", []) or []:
            if not isinstance(sig_obj, dict):
                continue
            sid = str(sig_obj.get("signal_id") or sig_obj.get("id") or "").strip()
            if not sid:
                continue
            conf = float(sig_obj.get("confidence", 0.90))
            row_map = {
                "Signal ID": sid,
                "Signal Type": str(sig_obj.get("signal_type") or "").strip(),
                "Location": str(sig_obj.get("location") or "").strip(),
                "Indication": str(sig_obj.get("indication") or "").strip(),
            }
            val = str(sig_obj.get("value") or "").strip()
            if val:
                row_map["Value"] = val
            unit = str(sig_obj.get("unit") or "").strip()
            if unit:
                row_map["Unit"] = unit

            vision_signals.append({
                "category": "Technical Signals (Vision AI)",
                "field_name": sid,
                "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v),
                "unit": unit or None,
                "confidence": conf,
                "page_number": page_no,
                "source_type": "vision",
                "validation_status": "needs_review" if conf < 0.75 else "valid",
                "structured_row": row_map,
            })

    @staticmethod
    def _assign_heterogeneous_table_worksheets(records: List[Dict[str, Any]], doc_id: int, domain: str) -> None:
        """
        Splits genuinely incompatible multi-table schemas within one PDF (e.g. Income Statement + Balance Sheet)
        into clean per-table worksheets while keeping uniform 1-schema PDFs on a single sheet.
        """
        if domain == "academic_attendance" or not records:
            return
        if any(isinstance(r.get("structured_row"), dict) and r["structured_row"].get("_worksheet") for r in records):
            return

        groups: List[Tuple[frozenset, str, List[Dict[str, Any]]]] = []
        for r in records:
            sr = r.get("structured_row")
            if not isinstance(sr, dict) or not sr:
                continue
            keys = frozenset(
                k.strip().lower() for k in sr.keys()
                if k and not str(k).startswith("_") and str(k).strip().lower() != "validation status"
            )
            if len(keys) < 2:
                continue
            placed = False
            for g_keys, _, g_items in groups:
                jac = len(keys & g_keys) / max(len(keys | g_keys), 1)
                if jac >= 0.35:
                    g_items.append(r)
                    placed = True
                    break
            if not placed:
                raw_label = str(sr.get("Section") or r.get("category") or f"Table{len(groups)+1}")
                groups.append((keys, raw_label, [r]))

        substantial = [g for g in groups if len(g[2]) >= 2]
        if len(substantial) < 2:
            return

        used_tabs = set()
        for idx, (_, label, g_items) in enumerate(substantial, start=1):
            safe = re.sub(r"[^A-Za-z0-9_]+", "_", label).strip("_")[:18] or f"Table{idx}"
            tab = f"D{doc_id}_{idx}_{safe}"[:31]
            while tab in used_tabs:
                tab = f"D{doc_id}_{idx}_{safe[:12]}"[:31]
            used_tabs.add(tab)
            for item in g_items:
                item["structured_row"]["_worksheet"] = tab

    @staticmethod
    def _to_excel_payload(records: List[Dict[str, Any]], doc_name: str) -> List[Dict[str, Any]]:
        out = []
        for r in records:
            item = {
                "category": r.get("category"),
                "field_name": r.get("field_name"),
                "value": r.get("value"),
                "unit": r.get("unit"),
                "confidence": r.get("confidence"),
                "page_number": r.get("page_number", 1),
                "document_name": doc_name,
                "validation_status": r.get("validation_status", "valid"),
            }
            if r.get("structured_row"):
                item["structured_row"] = r["structured_row"]
            out.append(item)
        return out

    async def _check_cancelled(self, db_session: AsyncSession, job: ProcessingJob):
        cancel_flag = (
            await db_session.execute(
                select(ProcessingJob.cancel_requested).where(ProcessingJob.id == job.id)
            )
        ).scalar_one_or_none()
        # End the read transaction cleanly without expiring ORM attributes (expire_on_commit=False)
        if not (db_session.dirty or db_session.new or db_session.deleted):
            await db_session.commit()
        if cancel_flag:
            raise JobCancelledException()

    async def _step(
        self,
        db_session: AsyncSession,
        job: ProcessingJob,
        document_id: int,
        stage: str,
        status: str,
        progress: int,
        message: str,
        data: Optional[Dict[str, Any]] = None,
    ):
        job.current_stage = stage
        job.progress_percent = progress
        if status == "failed":
            job.status = "failed"
        elif stage == "completed":
            job.status = "completed"
        else:
            job.status = "processing"

        db_session.add(ProcessingLog(
            document_id=document_id,
            job_id=job.id,
            stage=stage,
            status=status,
            message=message,
            metadata_json=json.dumps(data, default=str) if data else None,
        ))
        await db_session.commit()

        payload = dict(data or {})
        payload["job_id"] = job.id
        payload["progress_percent"] = progress
        payload["timestamp"] = datetime.now().isoformat()
        await ws_manager.broadcast_stage_event(document_id, stage, status, message, payload)
