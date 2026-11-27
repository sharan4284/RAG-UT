"""
REST and WebSocket API Routes for Real-Time Document Intelligence & Excel Automation.
Provides endpoints for multi-format ingestion, live WebSocket pipeline updates,
domain-driven extraction, and direct local Excel workbook automation.
"""

import os
import shutil
import logging
from typing import List, Optional, Dict, Any
from pathlib import Path

from fastapi import (
    APIRouter, Depends, HTTPException, UploadFile, File,
    BackgroundTasks, Query, WebSocket, WebSocketDisconnect
)
from fastapi.responses import FileResponse
from sqlalchemy.ext.asyncio import AsyncSession
from sqlalchemy import select, func, delete

from app.core.database import get_db, async_session_factory
from app.core.config import get_settings
from app.models.database_models import Document, ExtractedData, ProcessingLog, ChatHistory
from app.models.schemas import (
    DocumentUpload, DocumentDetail, DocumentListItem,
    ProcessingStatus, ProcessingStage, ProcessingHistory,
    ExtractedRecord, ExtractedRecordUpdate,
    ExcelGenerationRequest, ExcelGenerationResponse,
    ChatMessage, ChatResponse, DashboardStats, MessageResponse,
    LocalExcelInspectRequest, LocalExcelCreateRequest, LocalExcelUpdateRequest
)
from app.utils.helpers import generate_unique_filename, get_file_type, ensure_directory
from app.services.diagram_analyzer import DiagramAnalyzer
from app.services.embeddings import EmbeddingService
from app.services.extraction import InformationExtractor
from app.services.excel_generator import ExcelGenerator
from app.services.processing import DocumentProcessor
from app.services.chat import ChatService
from app.services.local_file_connector import LocalExcelConnector
from app.websocket.manager import ws_manager

logger = logging.getLogger(__name__)
router = APIRouter(prefix="/api", tags=["API"])
settings = get_settings()

# Initialize core services
diagram_analyzer = DiagramAnalyzer()
embedding_service = EmbeddingService(
    vector_db_dir=settings.vector_db_dir,
    model_name=settings.embedding_model
)
extractor = InformationExtractor()
excel_generator = ExcelGenerator(output_dir=settings.output_dir)
processor = DocumentProcessor(
    diagram_analyzer=diagram_analyzer,
    embedding_service=embedding_service,
    extractor=extractor,
    excel_generator=excel_generator
)
chat_service = ChatService(embedding_service=embedding_service)
local_excel = LocalExcelConnector()


async def _background_process_document(doc_id: int, target_local_excel_path: Optional[str] = None):
    """Background task executor for asynchronous document processing and live sync."""
    async with async_session_factory() as session:
        try:
            await processor.process_document(doc_id, session, target_local_excel_path=target_local_excel_path)
        except Exception as e:
            logger.error(f"Background processing failed for document {doc_id}: {e}", exc_info=True)


# ═══════════════════════════════════════════════════════════════════════════
# 1. Real-Time WebSockets
# ═══════════════════════════════════════════════════════════════════════════

@router.websocket("/ws/processing/{document_id}")
async def websocket_processing_endpoint(websocket: WebSocket, document_id: int):
    """
    Subscribes client to real-time pipeline events, stage transitions, and telemetry.
    """
    await ws_manager.connect(websocket, document_id)
    try:
        # Send current logs immediately upon connection
        async with async_session_factory() as session:
            doc_stmt = select(Document).where(Document.id == document_id)
            doc_res = await session.execute(doc_stmt)
            doc = doc_res.scalar_one_or_none()

            log_stmt = select(ProcessingLog).where(
                ProcessingLog.document_id == document_id
            ).order_by(ProcessingLog.timestamp.asc())
            log_res = await session.execute(log_stmt)
            logs = log_res.scalars().all()

            initial_payload = {
                "document_id": document_id,
                "overall_status": doc.status if doc else "unknown",
                "stages": [
                    {
                        "stage": l.stage,
                        "status": l.status,
                        "message": l.message,
                        "timestamp": l.timestamp.isoformat()
                    }
                    for l in logs
                ]
            }
            await websocket.send_json({"type": "initial_state", "data": initial_payload})

        # Keep socket open and listen for client pings
        while True:
            client_msg = await websocket.receive_text()
            if client_msg == "ping":
                await websocket.send_text("pong")
    except WebSocketDisconnect:
        ws_manager.disconnect(websocket, document_id)
    except Exception as e:
        logger.debug(f"WS error for doc #{document_id}: {e}")
        ws_manager.disconnect(websocket, document_id)


# ═══════════════════════════════════════════════════════════════════════════
# 2. Document Ingestion & Management
# ═══════════════════════════════════════════════════════════════════════════

@router.post("/upload", response_model=List[DocumentUpload])
async def upload_documents(
    background_tasks: BackgroundTasks,
    files: List[UploadFile] = File(...),
    auto_process: bool = Query(True, description="Automatically trigger processing pipeline"),
    local_excel_path: Optional[str] = Query(None, description="Optional local Excel workbook to auto-update"),
    db: AsyncSession = Depends(get_db)
):
    """
    Accepts multiple documents: PDF, Scanned PDF, DOCX, PPTX, XLSX, CSV, and Images.
    """
    upload_path = ensure_directory(settings.upload_dir)
    uploaded_docs = []

    for f in files:
        file_ext = Path(f.filename).suffix.lower()
        file_type = get_file_type(f.filename)

        unique_name = generate_unique_filename(f.filename)
        dest_path = upload_path / unique_name

        content = await f.read()
        file_size = len(content)
        if file_size > settings.max_upload_size:
            raise HTTPException(status_code=400, detail=f"File {f.filename} exceeds limit of {settings.max_upload_size} bytes.")

        with open(dest_path, "wb") as out_file:
            out_file.write(content)

        doc = Document(
            filename=f.filename,
            file_path=str(dest_path),
            file_type=file_type,
            file_size=file_size,
            status="uploaded"
        )
        db.add(doc)
        await db.flush()
        uploaded_docs.append(doc)

        if auto_process:
            background_tasks.add_task(_background_process_document, doc.id, local_excel_path)

    await db.commit()
    for d in uploaded_docs:
        await db.refresh(d)

    return uploaded_docs


@router.post("/process/{document_id}", response_model=MessageResponse)
async def process_document_endpoint(
    document_id: int,
    background_tasks: BackgroundTasks,
    local_excel_path: Optional[str] = Query(None),
    db: AsyncSession = Depends(get_db)
):
    """Triggers end-to-end processing pipeline for a specific document."""
    stmt = select(Document).where(Document.id == document_id)
    res = await db.execute(stmt)
    doc = res.scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    doc.status = "queued"
    await db.commit()

    background_tasks.add_task(_background_process_document, document_id, local_excel_path)
    return MessageResponse(message="Document processing queued successfully.", detail=f"ID: {document_id}")


@router.get("/documents", response_model=List[DocumentListItem])
async def list_documents(db: AsyncSession = Depends(get_db)):
    """Lists all uploaded documents."""
    stmt = select(Document).order_by(Document.upload_time.desc())
    res = await db.execute(stmt)
    docs = res.scalars().all()
    return docs


@router.get("/documents/{document_id}", response_model=DocumentDetail)
async def get_document_details(document_id: int, db: AsyncSession = Depends(get_db)):
    """Retrieves full details for a document including extracted records count."""
    stmt = select(Document).where(Document.id == document_id)
    res = await db.execute(stmt)
    doc = res.scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    count_stmt = select(func.count(ExtractedData.id)).where(ExtractedData.document_id == document_id)
    count_res = await db.execute(count_stmt)
    rec_count = count_res.scalar_one()

    return DocumentDetail(
        id=doc.id,
        filename=doc.filename,
        file_path=doc.file_path,
        file_type=doc.file_type,
        file_size=doc.file_size,
        status=doc.status,
        upload_time=doc.upload_time,
        processed_time=doc.processed_time,
        page_count=doc.page_count,
        text_content_summary=doc.text_content_summary,
        extracted_records_count=rec_count
    )


@router.get("/documents/{document_id}/domain")
async def get_document_domain(document_id: int, db: AsyncSession = Depends(get_db)):
    """Identifies document domain (Banking, Railway Signalling, Engineering) and target mapping columns."""
    stmt = select(Document).where(Document.id == document_id)
    res = await db.execute(stmt)
    doc = res.scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    summary_text = doc.text_content_summary or doc.filename
    classification = processor.classifier.classify(summary_text, doc.filename)
    return classification


@router.delete("/documents/{document_id}", response_model=MessageResponse)
async def delete_document(document_id: int, db: AsyncSession = Depends(get_db)):
    """Deletes a document, files, outputs, and vector embeddings."""
    stmt = select(Document).where(Document.id == document_id)
    res = await db.execute(stmt)
    doc = res.scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    if os.path.exists(doc.file_path):
        try:
            os.remove(doc.file_path)
        except Exception as e:
            logger.warning(f"Failed to remove file {doc.file_path}: {e}")

    out_dir = Path(settings.output_dir) / f"doc_{document_id}"
    if out_dir.exists():
        try:
            shutil.rmtree(out_dir)
        except Exception as e:
            logger.warning(f"Failed to remove directory {out_dir}: {e}")

    await embedding_service.delete_document_chunks(document_id)
    await db.delete(doc)
    await db.commit()

    return MessageResponse(message="Document and associated data deleted successfully.")


# ═══════════════════════════════════════════════════════════════════════════
# 3. Status & Pipeline Stages
# ═══════════════════════════════════════════════════════════════════════════

@router.get("/documents/{document_id}/status", response_model=ProcessingStatus)
async def get_processing_status(document_id: int, db: AsyncSession = Depends(get_db)):
    """Returns real-time processing status and stage progression logs."""
    doc_stmt = select(Document).where(Document.id == document_id)
    doc_res = await db.execute(doc_stmt)
    doc = doc_res.scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    log_stmt = select(ProcessingLog).where(
        ProcessingLog.document_id == document_id
    ).order_by(ProcessingLog.timestamp.asc())
    log_res = await db.execute(log_stmt)
    logs = log_res.scalars().all()

    stages = [
        ProcessingStage(
            stage=l.stage,
            status=l.status,
            message=l.message,
            timestamp=l.timestamp
        )
        for l in logs
    ]

    return ProcessingStatus(
        document_id=doc.id,
        overall_status=doc.status,
        stages=stages
    )


# ═══════════════════════════════════════════════════════════════════════════
# 4. Extracted Structured Data & Editing
# ═══════════════════════════════════════════════════════════════════════════

@router.get("/documents/{document_id}/extracted-data", response_model=List[ExtractedRecord])
async def get_extracted_data(
    document_id: int,
    category: Optional[str] = Query(None),
    min_confidence: Optional[float] = Query(None),
    db: AsyncSession = Depends(get_db)
):
    """Retrieves all structured data items extracted from a document."""
    stmt = select(ExtractedData).where(ExtractedData.document_id == document_id)
    if category:
        stmt = stmt.where(ExtractedData.category == category)
    if min_confidence is not None:
        stmt = stmt.where(ExtractedData.confidence >= min_confidence)

    stmt = stmt.order_by(ExtractedData.category, ExtractedData.page_number, ExtractedData.id)
    res = await db.execute(stmt)
    records = res.scalars().all()
    return records


@router.put("/documents/{document_id}/extracted-data/{record_id}", response_model=ExtractedRecord)
async def update_extracted_record(
    document_id: int,
    record_id: int,
    payload: ExtractedRecordUpdate,
    db: AsyncSession = Depends(get_db)
):
    """Allows user to edit and correct extracted records inline."""
    stmt = select(ExtractedData).where(
        ExtractedData.id == record_id,
        ExtractedData.document_id == document_id
    )
    res = await db.execute(stmt)
    record = res.scalar_one_or_none()
    if not record:
        raise HTTPException(status_code=404, detail="Extracted record not found.")

    update_data = payload.model_dump(exclude_unset=True)
    for k, v in update_data.items():
        setattr(record, k, v)

    record.confidence = 1.0  # human verified
    await db.commit()
    await db.refresh(record)
    return record


# ═══════════════════════════════════════════════════════════════════════════
# 5. Local Excel Automation & Workbook Management
# ═══════════════════════════════════════════════════════════════════════════

@router.post("/excel/inspect-local")
async def inspect_local_excel(req: LocalExcelInspectRequest):
    """
    Inspects an actual local Excel workbook on the user's computer.
    Returns existing sheet names, row counts, and current column headers.
    """
    try:
        return local_excel.inspect_workbook(req.file_path)
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except Exception as e:
        logger.error(f"Inspect error: {e}", exc_info=True)
        raise HTTPException(status_code=400, detail=str(e))


@router.post("/excel/create-local")
async def create_local_excel(req: LocalExcelCreateRequest):
    """
    Creates a new, styled local Excel workbook at the specified path on disk.
    """
    try:
        return local_excel.create_new_workbook(
            target_path_str=req.file_path,
            sheet_name=req.sheet_name,
            headers=req.headers
        )
    except Exception as e:
        logger.error(f"Create workbook error: {e}", exc_info=True)
        raise HTTPException(status_code=400, detail=str(e))


@router.post("/excel/update-local")
async def update_local_excel(req: LocalExcelUpdateRequest, db: AsyncSession = Depends(get_db)):
    """
    Appends extracted document records into an actual local Excel workbook on disk.
    Preserves existing data, auto-maps columns, and avoids duplicate records.
    """
    # Fetch document records
    stmt = select(ExtractedData).where(ExtractedData.document_id == req.document_id)
    res = await db.execute(stmt)
    records = res.scalars().all()

    if not records:
        raise HTTPException(status_code=400, detail="No extracted records found for this document.")

    doc_stmt = select(Document.filename).where(Document.id == req.document_id)
    doc_res = await db.execute(doc_stmt)
    doc_name = doc_res.scalar_one_or_none() or f"Doc_{req.document_id}"

    records_payload = [
        {
            "id": r.id,
            "category": r.category,
            "field_name": r.field_name,
            "value": r.value,
            "unit": r.unit,
            "confidence": r.confidence,
            "page_number": r.page_number,
            "document_name": doc_name
        }
        for r in records
    ]

    try:
        result = local_excel.update_workbook_records(
            file_path_str=req.file_path,
            sheet_name=req.sheet_name,
            records_to_insert=records_payload,
            column_mapping=req.column_mapping
        )
        return result
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except Exception as e:
        logger.error(f"Update workbook error: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=str(e))


@router.post("/documents/{document_id}/generate-excel", response_model=ExcelGenerationResponse)
async def generate_excel_endpoint(
    document_id: int,
    req: Optional[ExcelGenerationRequest] = None,
    db: AsyncSession = Depends(get_db)
):
    """Triggers multi-worksheet Excel report generation for download."""
    cat_filter = req.categories if req else None
    try:
        file_path = await excel_generator.generate_excel(
            document_id=document_id,
            db_session=db,
            categories_filter=cat_filter
        )
        count_stmt = select(func.count(ExtractedData.id)).where(ExtractedData.document_id == document_id)
        count_res = await db.execute(count_stmt)
        record_count = count_res.scalar_one()

        return ExcelGenerationResponse(
            document_id=document_id,
            file_path=file_path,
            record_count=record_count,
            message="Excel workbook generated successfully."
        )
    except Exception as e:
        logger.error(f"Excel generation failed: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=str(e))


@router.get("/documents/{document_id}/download-excel")
async def download_excel(document_id: int, db: AsyncSession = Depends(get_db)):
    """Downloads the generated Excel workbook file."""
    doc_stmt = select(Document).where(Document.id == document_id)
    doc_res = await db.execute(doc_stmt)
    doc = doc_res.scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    doc_folder = Path(settings.output_dir) / f"doc_{document_id}"
    xlsx_filename = f"{Path(doc.filename).stem}_Structured_Data.xlsx"
    xlsx_path = doc_folder / xlsx_filename

    if not xlsx_path.exists():
        await excel_generator.generate_excel(document_id, db)

    if not xlsx_path.exists():
        raise HTTPException(status_code=404, detail="Excel file has not been generated for this document.")

    return FileResponse(
        path=str(xlsx_path),
        filename=xlsx_filename,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ═══════════════════════════════════════════════════════════════════════════
# 6. Interactive RAG Chatbot
# ═══════════════════════════════════════════════════════════════════════════

@router.post("/chat", response_model=ChatResponse)
async def chat_endpoint(msg: ChatMessage, db: AsyncSession = Depends(get_db)):
    """Grounded RAG assistant endpoint."""
    try:
        res = await chat_service.answer_question(
            question=msg.question,
            document_ids=msg.document_ids,
            db_session=db
        )
        return ChatResponse(
            answer=res["answer"],
            sources=res.get("sources", []),
            confidence=res.get("confidence", 0.8)
        )
    except Exception as e:
        logger.error(f"Chat error: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Assistant error: {str(e)}")


# ═══════════════════════════════════════════════════════════════════════════
# 7. Visual Artifacts & Previews
# ═══════════════════════════════════════════════════════════════════════════

@router.get("/documents/{document_id}/diagrams")
async def get_document_diagrams(document_id: int):
    """Returns detected diagrams and computer vision analyses."""
    images_dir = Path(settings.output_dir) / f"doc_{document_id}" / "images"
    if not images_dir.exists():
        return []

    diagrams = []
    for img_path in sorted(images_dir.glob("diagram_*.*")):
        analysis = diagram_analyzer.analyze_image(str(img_path))
        diagrams.append({
            "filename": img_path.name,
            "url": f"/outputs/doc_{document_id}/images/{img_path.name}",
            "analysis": analysis
        })
    return diagrams


@router.get("/documents/{document_id}/pages/{page_num}/preview")
async def get_page_preview(document_id: int, page_num: int):
    """Serves high-resolution rendered page preview image."""
    img_dir = Path(settings.output_dir) / f"doc_{document_id}" / "images"
    preview_file = img_dir / f"page_{page_num}.png"
    if not preview_file.exists():
        for ext in [".jpg", ".jpeg", ".webp"]:
            cand = img_dir / f"page_{page_num}{ext}"
            if cand.exists():
                preview_file = cand
                break

    if not preview_file.exists():
        raise HTTPException(status_code=404, detail="Page preview not found.")

    return FileResponse(str(preview_file))


# ═══════════════════════════════════════════════════════════════════════════
# 8. Dashboard & Telemetry
# ═══════════════════════════════════════════════════════════════════════════

@router.get("/dashboard/stats", response_model=DashboardStats)
async def get_dashboard_stats(db: AsyncSession = Depends(get_db)):
    """Computes aggregated platform statistics for dashboard."""
    tot_docs_stmt = select(func.count(Document.id))
    tot_docs = (await db.execute(tot_docs_stmt)).scalar_one()

    proc_docs_stmt = select(func.count(Document.id)).where(Document.status == "completed")
    proc_docs = (await db.execute(proc_docs_stmt)).scalar_one()

    tot_records_stmt = select(func.count(ExtractedData.id))
    tot_records = (await db.execute(tot_records_stmt)).scalar_one()

    tot_diag_stmt = select(func.count(ExtractedData.id)).where(ExtractedData.source_type == "diagram")
    tot_diags = (await db.execute(tot_diag_stmt)).scalar_one()

    tot_tbl_stmt = select(func.count(ExtractedData.id)).where(ExtractedData.source_type == "table")
    tot_tbls = (await db.execute(tot_tbl_stmt)).scalar_one()

    return DashboardStats(
        total_documents=tot_docs,
        processed_documents=proc_docs,
        total_records=tot_records,
        total_diagrams=tot_diags,
        total_tables=tot_tbls
    )


@router.get("/processing-history", response_model=List[ProcessingHistory])
async def get_processing_history(
    limit: int = Query(50, le=200),
    db: AsyncSession = Depends(get_db)
):
    """Retrieves chronological event history across documents."""
    stmt = select(ProcessingLog).order_by(ProcessingLog.timestamp.desc()).limit(limit)
    res = await db.execute(stmt)
    logs = res.scalars().all()
    return logs
