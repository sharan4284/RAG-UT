"""
REST & WebSocket API Routes for PDF/Image-to-Microsoft-Excel Automation.
Zero Google integrations; routes handle Dashboard, Upload & Extraction,
Editable Extracted Data + Structured JSON, Local Microsoft Excel Connection
(xlwings desktop live COM + native file dialog + openpyxl closed files),
Persistent Processing History, and Settings.
"""

import asyncio
import base64
import ctypes
import gc
import io
import json
import sys
import re
import secrets
import shutil
import uuid
import zipfile
import logging
from datetime import datetime, timedelta
from typing import List, Optional, Dict, Any
from pathlib import Path

from fastapi import (
    APIRouter, Depends, HTTPException, UploadFile, File, Form,
    BackgroundTasks, Query, Request, Response, WebSocket, WebSocketDisconnect
)
from fastapi.responses import FileResponse, StreamingResponse
from sqlalchemy.exc import IntegrityError
from sqlalchemy.ext.asyncio import AsyncSession
from sqlalchemy import select, func, text

from app.core.database import get_db, async_session_factory
from app.core.config import get_settings, get_session_auto_workbook_path, BACKEND_DIR, PROJECT_ROOT
from app.core.security import (
    ACCESS_COOKIE_NAME,
    create_signed_token,
    decode_signed_token,
    extract_bearer_or_cookie_claims,
    get_session_id,
    hash_agent_token,
    hash_password,
    rate_limiter,
    verify_password,
)
from app.models.database_models import (
    Document,
    DocumentChunk,
    RagRetrievalLog,
    ExtractedData,
    ExtractedTable,
    ExtractedDiagram,
    ProcessingJob,
    ProcessingLog,
    ExtractionAuditLog,
    ExcelWorkbookConnection,
    ExcelSyncAudit,
    ExcelSyncConflict,
    PendingExcelUpdate,
    UserSettings,
    UserAccount,
    AgentPairingToken,
    ExcelAgentDevice,
    MicrosoftOAuthConnection,
    SyncDestinationStatus,
    RailwayGraphArtifact,
)
from app.models.schemas import (
    DocumentUpload,
    DocumentDetail,
    DocumentListItem,
    ProcessingStatus,
    ProcessingStage,
    ProcessingJobItem,
    ExtractedRecord,
    ExtractedRecordUpdate,
    ExtractedTableItem,
    MessageResponse,
    RagQueryRequest,
    ExcelConnectRequest,
    ExcelAutoConnectRequest,
    ExcelCreateWorkbookRequest,
    ExcelCreateWorksheetRequest,
    ExcelSuggestMappingRequest,
    ExcelUpdateRequest,
    ExcelWorkbookConnectionItem,
    ExcelSyncAuditItem,
    UserSettingsUpdateRequest,
    UserRegisterRequest,
    UserLoginRequest,
    AgentPairCodeRequest,
    AgentPairExchangeRequest,
    ConflictResolveRequest,
)
from app.utils.helpers import generate_unique_filename, get_file_type, ensure_directory
from app.services.diagram_analyzer import DiagramAnalyzer
from app.services.ocr_service import OCRService
from app.services.vision_service import VisionService
from app.services.extraction import InformationExtractor
from app.services.excel_automation import ExcelAutomationEngine
from app.services.document_parser import MultiFormatDocumentParser, PDFPasswordRequiredError
from app.services.agent_relay import agent_relay
from app.services.bidirectional_sync import (
    excel_dispatch,
    capture_workbook_snapshot,
    sync_from_workbook_to_app,
    resolve_sync_conflict,
)
from app.services.rag_engine import RagDocumentEngine, compute_sha256
from app.services.processing import DocumentProcessor
from app.services.job_queue import worker_manager
from app.services.excel_online_service import ExcelOnlineService
from app.websocket.manager import ws_manager

logger = logging.getLogger(__name__)
router = APIRouter(prefix="/api", tags=["API"])
settings = get_settings()

ALLOWED_UPLOAD_EXTENSIONS = {
    ".pdf", ".docx", ".doc", ".xlsx", ".xls", ".xlsm", ".csv", ".txt",
    ".jpg", ".jpeg", ".png", ".tiff", ".tif", ".bmp", ".webp",
}

vision_service = VisionService(
    preferred_provider=settings.vision_provider,
)
diagram_analyzer = DiagramAnalyzer(preferred_ocr_engine=settings.ocr_engine)
extractor = InformationExtractor()
processor = DocumentProcessor(
    diagram_analyzer=diagram_analyzer,
    extractor=extractor,
    vision_service=vision_service,
)


_PROCESS_SEMAPHORE = asyncio.Semaphore(1)


def _release_process_memory() -> None:
    """Reclaims Python objects and trims Linux glibc heap arenas back to the OS cgroup."""
    gc.collect()
    if sys.platform.startswith("linux"):
        try:
            ctypes.CDLL("libc.so.6").malloc_trim(0)
        except Exception:
            pass


async def _background_process_document(
    doc_id: int,
    job_id: str,
    workbook_path: Optional[str] = None,
    worksheet_name: Optional[str] = None,
    operating_mode: Optional[str] = None,
    pdf_password: Optional[str] = None,
    target_fields: Optional[List[str]] = None,
):
    async with _PROCESS_SEMAPHORE:
        async with async_session_factory() as session:
            try:
                await processor.process_document(
                    document_id=doc_id,
                    db_session=session,
                    job_id=job_id,
                    workbook_path=workbook_path,
                    worksheet_name=worksheet_name,
                    operating_mode=operating_mode,
                    pdf_password=pdf_password,
                    target_fields=target_fields,
                )
            except Exception as e:
                logger.error(f"Background job {job_id} for doc {doc_id} failed: {e}", exc_info=True)
            finally:
                _release_process_memory()


async def _resolve_excel_env(sid: str, force_refresh: bool = False) -> Dict[str, Any]:
    remote = agent_relay.get_session_status(sid)
    if remote is not None:
        return {
            **remote,
            "xlwings_available": True,
            "openpyxl_available": True,
            "agent_online": True,
        }
    local = await asyncio.to_thread(ExcelAutomationEngine.detect_excel_installation, force_refresh)
    return {**local, "agent_online": False}


def _safe_json_list(raw: Optional[str]) -> List[Any]:
    if not raw:
        return []
    try:
        val = json.loads(raw)
        return val if isinstance(val, list) else []
    except Exception:
        return []


async def _get_or_create_settings(db: AsyncSession, sid: str) -> UserSettings:
    row = (await db.execute(select(UserSettings).where(UserSettings.session_id == sid))).scalar_one_or_none()
    if not row:
        row = UserSettings(session_id=sid, operating_mode=settings.default_operating_mode)
        db.add(row)
        try:
            await db.commit()
            await db.refresh(row)
        except IntegrityError:
            await db.rollback()
            row = (await db.execute(select(UserSettings).where(UserSettings.session_id == sid))).scalar_one()
    return row


async def _approved_paths_for_session(db: AsyncSession, sid: str) -> List[str]:
    rows = (
        await db.execute(select(ExcelWorkbookConnection.file_path).where(ExcelWorkbookConnection.session_id == sid))
    ).scalars().all()
    return list(rows)


# ═══════════════════════════════════════════════════════════════════════════
# 1. Dashboard, Health, History & Settings
# ═══════════════════════════════════════════════════════════════════════════

@router.get("/health/detailed")
async def detailed_system_health(request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    db_status = "DISCONNECTED"
    try:
        await db.execute(text("SELECT 1"))
        db_status = "CONNECTED"
    except Exception:
        db_status = "ERROR"

    excel_env = await _resolve_excel_env(sid)
    rag_health = await asyncio.to_thread(RagDocumentEngine.get_health, True)
    active_wb = (
        await db.execute(
            select(ExcelWorkbookConnection).where(
                ExcelWorkbookConnection.session_id == sid,
                ExcelWorkbookConnection.is_active.is_(True),
            ).limit(1)
        )
    ).scalar_one_or_none()
    agent_online = agent_relay.has_online_agent(sid)
    wb_ok = bool(active_wb and (agent_online or Path(active_wb.file_path).exists()))
    worker_info = await worker_manager.telemetry(fast=True)
    db_engine_label = (
        "SQLite Async" if settings.database_url.startswith("sqlite") else "PostgreSQL Async"
    )

    ms_cfg = ExcelOnlineService.get_config_status()
    online_conn = (
        await db.execute(select(MicrosoftOAuthConnection).where(MicrosoftOAuthConnection.session_id == sid))
    ).scalar_one_or_none()
    online_connected = bool(online_conn and online_conn.is_connected)

    return {
        "backend_api": {"status": "CONNECTED", "version": settings.app_version},
        "database": {"status": db_status, "engine": db_engine_label},
        "ocr_engine": OCRService.get_health(),
        "vision_model": vision_service.get_health(),
        "rag_engine": rag_health,
        "excel_agent": excel_env,
        "excel_online": {
            "configured": bool(ms_cfg.get("configured", True)),
            "connected": online_connected,
            "workbook_selected": bool(online_connected and online_conn and online_conn.selected_item_id),
            "workbook_name": (online_conn.selected_workbook_name or "") if (online_connected and online_conn) else "",
            "workbook_url": (online_conn.selected_workbook_url or "") if (online_connected and online_conn) else "",
            "selected_workbook_url": (online_conn.selected_workbook_url or "") if (online_connected and online_conn) else "",
            "worksheet_name": (online_conn.selected_worksheet_name or "Extracted_Data") if (online_connected and online_conn) else "Extracted_Data",
            "account_email": (online_conn.microsoft_user_email or "") if (online_connected and online_conn) else "",
            "last_synced_at": online_conn.last_synced_at.isoformat() if (online_connected and online_conn and online_conn.last_synced_at) else None,
        },
        "worker_telemetry": worker_info,
        "connected_workbook": {
            "connected": wb_ok,
            "workbook_name": active_wb.workbook_name if active_wb else None,
            "file_path": active_wb.file_path if active_wb else None,
            "worksheet_name": active_wb.default_worksheet if active_wb else None,
        },
    }


@router.get("/dashboard")
async def get_dashboard_summary(request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    excel_env = await _resolve_excel_env(sid)
    active_wb = (
        await db.execute(
            select(ExcelWorkbookConnection).where(
                ExcelWorkbookConnection.session_id == sid,
                ExcelWorkbookConnection.is_active.is_(True),
            ).limit(1)
        )
    ).scalar_one_or_none()
    user_cfg = await _get_or_create_settings(db, sid)

    docs = (
        await db.execute(select(Document).where(Document.session_id == sid).order_by(Document.upload_time.desc()))
    ).scalars().all()
    doc_ids = [d.id for d in docs]

    records_extracted = 0
    rag_chunks_indexed = 0
    rag_retrievals_count = 0
    if doc_ids:
        records_extracted = (
            await db.execute(select(func.count(ExtractedData.id)).where(ExtractedData.document_id.in_(doc_ids)))
        ).scalar_one()
        rag_chunks_indexed = (
            await db.execute(select(func.count(DocumentChunk.id)).where(DocumentChunk.document_id.in_(doc_ids)))
        ).scalar_one()
        rag_retrievals_count = (
            await db.execute(select(func.count(RagRetrievalLog.id)).where(RagRetrievalLog.document_id.in_(doc_ids)))
        ).scalar_one()

    audits = (
        await db.execute(
            select(ExcelSyncAudit).where(
                ExcelSyncAudit.session_id == sid,
                ExcelSyncAudit.verified.is_(True),
            )
        )
    ).scalars().all()
    online_syncs = (
        await db.execute(
            select(SyncDestinationStatus).where(
                SyncDestinationStatus.session_id == sid,
                SyncDestinationStatus.destination == "online",
                SyncDestinationStatus.status == "SYNCED",
            )
        )
    ).scalars().all()
    rows_inserted_excel = sum((a.rows_inserted or 0) + (a.rows_updated or 0) for a in audits) + sum(
        (s.rows_synced or 0) + (s.rows_updated or 0) for s in online_syncs
    )
    successful_excel_writes = len(audits) + len(online_syncs)
    worksheets_created = len(
        {
            *(a.worksheet_name for a in audits if a.worksheet_name),
            *(s.target_worksheet for s in online_syncs if s.target_worksheet),
        }
    )

    jobs_list = []
    if doc_ids:
        jobs_list = (
            await db.execute(
                select(ProcessingJob)
                .where(ProcessingJob.document_id.in_(doc_ids))
                .order_by(ProcessingJob.created_at.desc())
            )
        ).scalars().all()

    job_by_doc: Dict[int, ProcessingJob] = {}
    durations_ms: List[float] = []
    failed_jobs = 0
    for jb in jobs_list:
        if jb.document_id not in job_by_doc:
            job_by_doc[jb.document_id] = jb
        if jb.status == "failed":
            failed_jobs += 1
        if jb.started_at and jb.completed_at:
            dt_ms = max(0.0, (jb.completed_at - jb.started_at).total_seconds() * 1000.0)
            durations_ms.append(dt_ms)

    avg_processing_ms = round(sum(durations_ms) / len(durations_ms)) if durations_ms else 0
    last_processing_ms = round(durations_ms[0]) if durations_ms else 0

    audit_sheet_by_doc = {a.document_id: a.worksheet_name for a in audits if a.document_id and a.worksheet_name}
    online_sheet_by_doc = {s.document_id: s.target_worksheet for s in online_syncs if s.document_id and s.target_worksheet}

    online_conn = (
        await db.execute(
            select(MicrosoftOAuthConnection).where(
                MicrosoftOAuthConnection.session_id == sid,
                MicrosoftOAuthConnection.is_connected.is_(True),
            ).limit(1)
        )
    ).scalar_one_or_none()
    online_wb_selected = bool(online_conn and online_conn.selected_item_id)

    recent_activity = []
    if docs:
        top_docs = docs[:8]
        top_ids = [d.id for d in top_docs]
        rec_cnt_rows = (
            await db.execute(
                select(ExtractedData.document_id, func.count(ExtractedData.id))
                .where(ExtractedData.document_id.in_(top_ids))
                .group_by(ExtractedData.document_id)
            )
        ).all()
        rec_cnt_map = {int(did): int(cnt) for did, cnt in rec_cnt_rows}
        for d in top_docs:
            latest_job = job_by_doc.get(d.id)
            dur_ms = 0
            if latest_job and latest_job.started_at and latest_job.completed_at:
                dur_ms = max(0, round((latest_job.completed_at - latest_job.started_at).total_seconds() * 1000.0))
            dest_ws = (
                online_sheet_by_doc.get(d.id)
                or audit_sheet_by_doc.get(d.id)
                or (latest_job.target_worksheet_name if latest_job else None)
            )
            recent_activity.append({
                "document_id": d.id,
                "filename": d.filename,
                "file_type": d.file_type,
                "status": d.status,
                "sync_status": d.sync_status,
                "records_extracted": rec_cnt_map.get(d.id, 0),
                "processing_time_ms": dur_ms,
                "destination_worksheet": dest_ws,
                "error_message": (latest_job.error_message if latest_job and latest_job.status == "failed" else d.sync_error),
                "upload_time": d.upload_time.isoformat(),
                "last_synced_at": d.last_synced_at.isoformat() if d.last_synced_at else None,
                "sync_error": d.sync_error,
            })

    wb_exists = bool(
        (active_wb and (agent_relay.has_online_agent(sid) or Path(active_wb.file_path).exists()))
        or online_wb_selected
    )
    open_paths = {b["file_path"].lower() for b in excel_env.get("open_workbooks", []) if b.get("file_path")}
    pending_count = (
        await db.execute(
            select(func.count(PendingExcelUpdate.id)).where(
                PendingExcelUpdate.session_id == sid,
                PendingExcelUpdate.status == "pending",
            )
        )
    ).scalar_one()
    conflicts_count = (
        await db.execute(
            select(func.count(ExcelSyncConflict.id)).where(
                ExcelSyncConflict.session_id == sid,
                ExcelSyncConflict.status == "open",
            )
        )
    ).scalar_one()

    open_wbs = excel_env.get("open_workbooks", []) or []
    from app.services.excel_online_service import ExcelOnlineService
    from app.api.datasets_skills_routes import (
        CORE_SKILLS_CATALOG,
        _dataset_summary,
        _datasets_store_path,
        _filter_session_items,
        _load_json_store,
        _skills_store_path,
        _skills_summary,
    )
    ms_cfg = ExcelOnlineService.get_config_status()
    worker_info = await worker_manager.telemetry()
    ocr_health = OCRService.get_health()
    vis_health = vision_service.get_health()
    rag_health = await asyncio.to_thread(RagDocumentEngine.get_health)

    ds_items = _filter_session_items(_load_json_store(_datasets_store_path(), []), sid)
    sk_items = _filter_session_items(_load_json_store(_skills_store_path(), []), sid)
    skills_sum = _skills_summary(sk_items)
    skills_sum["approved"] = skills_sum.get("approved", 0) + len(CORE_SKILLS_CATALOG)
    skills_sum["total"] = skills_sum.get("total", 0) + len(CORE_SKILLS_CATALOG)

    online_rows_synced = sum((s.rows_synced or 0) + (s.rows_updated or 0) for s in online_syncs)
    return {
        "backend_health": {
            "status": "healthy",
            "worker_status": "running" if worker_info.get("running") else "idle",
            "active_jobs": int(worker_info.get("active_jobs") or (1 if worker_info.get("active_job_id") else 0)),
            "queued_jobs": int(worker_info.get("queued_jobs") or 0),
            "uptime_seconds": round(float(worker_info.get("uptime_seconds") or 0)),
        },
        "ai_status": {
            "vision_model": vis_health.get("provider", "local_cv_opencv"),
            "ocr_engine": ocr_health.get("active_engine", "auto"),
            "embedding_model": rag_health.get("embedding_model", "384-d"),
        },
        "datasets_summary": _dataset_summary(ds_items),
        "skills_summary": skills_sum,
        "avg_processing_ms": avg_processing_ms,
        "last_processing_ms": last_processing_ms,
        "successful_excel_writes": successful_excel_writes,
        "worksheets_created": worksheets_created,
        "failed_jobs": failed_jobs,
        "excel_installed": excel_env["excel_installed"],
        "execution_mode": excel_env.get("execution_mode", "local_interactive_session"),
        "agent_online": bool(excel_env.get("agent_online")),
        "agent_device": excel_env.get("device_name"),
        "excel_open_count": excel_env["open_workbooks_count"],
        "detected_open_workbook": (open_wbs[0] if (open_wbs and not user_cfg.excel_disconnected) else None),
        "workbook_connected": wb_exists,
        "excel_disconnected": bool(user_cfg.excel_disconnected),
        "pending_updates_count": pending_count,
        "open_conflicts_count": conflicts_count,
        "workbook_name": (
            active_wb.workbook_name
            if active_wb
            else (online_conn.selected_workbook_name if online_wb_selected else None)
        ),
        "workbook_path": active_wb.file_path if active_wb else None,
        "worksheet_name": (
            active_wb.default_worksheet
            if active_wb
            else ((online_conn.selected_worksheet_name or "Extracted_Data") if online_wb_selected else None)
        ),
        "workbook_live_open": bool(active_wb and active_wb.file_path.lower() in open_paths),
        "last_saved_at": (
            active_wb.last_saved_at.isoformat()
            if (active_wb and active_wb.last_saved_at)
            else (online_conn.last_synced_at.isoformat() if (online_conn and online_conn.last_synced_at) else None)
        ),
        "excel_online": {
            "configured": bool(ms_cfg.get("configured")),
            "connected": bool(online_conn and online_conn.is_connected),
            "user_name": online_conn.microsoft_user_name if online_conn else None,
            "user_email": online_conn.microsoft_user_email if online_conn else None,
            "account_email": (online_conn.microsoft_user_email or online_conn.microsoft_user_name) if online_conn else None,
            "drive_type": online_conn.drive_type if online_conn else None,
            "workbook_selected": online_wb_selected,
            "workbook_name": online_conn.selected_workbook_name if online_conn else None,
            "selected_workbook_name": online_conn.selected_workbook_name if online_conn else None,
            "workbook_url": online_conn.selected_workbook_url if online_conn else None,
            "selected_workbook_url": online_conn.selected_workbook_url if online_conn else None,
            "worksheet_name": online_conn.selected_worksheet_name if online_conn else None,
            "selected_worksheet_name": online_conn.selected_worksheet_name if online_conn else None,
            "last_synced_at": online_conn.last_synced_at.isoformat() if (online_conn and online_conn.last_synced_at) else None,
            "last_error": online_conn.last_error if online_conn else None,
            "rows_synced": online_rows_synced,
            "verified_syncs_count": len(online_syncs),
        },
        "operating_mode": user_cfg.operating_mode,
        "documents_processed": sum(1 for d in docs if d.status == "completed"),
        "total_documents": len(docs),
        "records_extracted": records_extracted,
        "rows_inserted_excel": rows_inserted_excel,
        "rag_chunks_indexed": rag_chunks_indexed,
        "rag_retrievals_count": rag_retrievals_count,
        "recent_activity": recent_activity,
    }


@router.get("/history")
async def get_processing_and_excel_history(
    request: Request, response: Response, limit: int = Query(50, le=200), db: AsyncSession = Depends(get_db)
):
    sid = get_session_id(request, response)
    docs = (
        await db.execute(select(Document).where(Document.session_id == sid).order_by(Document.upload_time.desc()).limit(limit))
    ).scalars().all()

    if not docs:
        return []

    doc_ids = [d.id for d in docs]
    rec_rows = (
        await db.execute(
            select(ExtractedData.document_id, func.count(ExtractedData.id))
            .where(ExtractedData.document_id.in_(doc_ids))
            .group_by(ExtractedData.document_id)
        )
    ).all()
    rec_map = {int(did): int(cnt) for did, cnt in rec_rows}

    tbl_rows = (
        await db.execute(
            select(ExtractedTable.document_id, func.count(ExtractedTable.id))
            .where(ExtractedTable.document_id.in_(doc_ids))
            .group_by(ExtractedTable.document_id)
        )
    ).all()
    tbl_map = {int(did): int(cnt) for did, cnt in tbl_rows}

    all_audits = (
        await db.execute(
            select(ExcelSyncAudit)
            .where(ExcelSyncAudit.document_id.in_(doc_ids))
            .order_by(ExcelSyncAudit.created_at.desc())
        )
    ).scalars().all()
    latest_audit_map: Dict[int, ExcelSyncAudit] = {}
    for a in all_audits:
        if a.document_id not in latest_audit_map:
            latest_audit_map[a.document_id] = a

    all_logs = (
        await db.execute(
            select(ProcessingLog)
            .where(ProcessingLog.document_id.in_(doc_ids))
            .order_by(ProcessingLog.timestamp.desc())
        )
    ).scalars().all()
    logs_map: Dict[int, List[ProcessingLog]] = {}
    for log_row in all_logs:
        bucket = logs_map.setdefault(log_row.document_id, [])
        if len(bucket) < 10:
            bucket.append(log_row)

    items = []
    for d in docs:
        latest_audit = latest_audit_map.get(d.id)
        stages = logs_map.get(d.id, [])
        inserted_cnt = ((latest_audit.rows_inserted or 0) + (latest_audit.rows_updated or 0)) if latest_audit else 0
        items.append({
            "document_id": d.id,
            "filename": d.filename,
            "file_type": d.file_type,
            "page_count": d.page_count or 1,
            "upload_time": d.upload_time.isoformat(),
            "processed_time": d.processed_time.isoformat() if d.processed_time else None,
            "extraction_status": d.status,
            "sync_status": d.sync_status,
            "records_extracted": rec_map.get(d.id, 0),
            "tables_detected": tbl_map.get(d.id, 0),
            "rows_inserted": inserted_cnt,
            "destination_workbook": latest_audit.workbook_name if latest_audit else None,
            "destination_path": latest_audit.file_path if latest_audit else None,
            "destination_worksheet": latest_audit.worksheet_name if latest_audit else None,
            "engine_used": latest_audit.engine_used if latest_audit else None,
            "error": d.sync_error or (latest_audit.error_message if latest_audit and latest_audit.status == "Failed" else None),
            "details": [
                {"stage": s.stage, "status": s.status, "message": s.message, "timestamp": s.timestamp.isoformat()}
                for s in reversed(stages)
            ],
        })
    return items


@router.get("/settings")
async def get_user_settings(request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    cfg = await _get_or_create_settings(db, sid)
    return {
        "operating_mode": cfg.operating_mode,
        "default_workbook_path": cfg.default_workbook_path,
        "default_workbook_name": cfg.default_workbook_name,
        "default_worksheet_name": cfg.default_worksheet_name,
        "separate_worksheet_per_doc": cfg.separate_worksheet_per_doc,
        "duplicate_handling": cfg.duplicate_handling,
        "create_missing_columns": cfg.create_missing_columns,
        "use_excel_com_when_closed": cfg.use_excel_com_when_closed,
        "auto_sync_desktop": bool(getattr(cfg, "auto_sync_desktop", True)),
        "auto_sync_online": bool(getattr(cfg, "auto_sync_online", False)),
    }


@router.put("/settings")
async def update_user_settings(
    payload: UserSettingsUpdateRequest, request: Request, response: Response, db: AsyncSession = Depends(get_db)
):
    sid = get_session_id(request, response)
    cfg = await _get_or_create_settings(db, sid)
    updates = payload.model_dump(exclude_unset=True)
    for k, v in updates.items():
        if k == "operating_mode" and v not in ("auto", "review"):
            raise HTTPException(status_code=400, detail="operating_mode must be 'auto' or 'review'.")
        if k == "duplicate_handling" and v not in ("skip", "update_existing", "append_all"):
            raise HTTPException(status_code=400, detail="duplicate_handling must be skip, update_existing, or append_all.")
        setattr(cfg, k, v)

    active_wb = (
        await db.execute(
            select(ExcelWorkbookConnection).where(
                ExcelWorkbookConnection.session_id == sid,
                ExcelWorkbookConnection.is_active.is_(True),
            ).limit(1)
        )
    ).scalar_one_or_none()
    if active_wb:
        if "operating_mode" in updates:
            active_wb.operating_mode = cfg.operating_mode
        if "separate_worksheet_per_doc" in updates:
            active_wb.separate_worksheet_per_doc = bool(cfg.separate_worksheet_per_doc)
        if "duplicate_handling" in updates:
            active_wb.duplicate_handling = cfg.duplicate_handling
        if "create_missing_columns" in updates:
            active_wb.create_missing_columns = bool(cfg.create_missing_columns)
        if "default_worksheet_name" in updates and cfg.default_worksheet_name:
            active_wb.default_worksheet = cfg.default_worksheet_name

    await db.commit()
    return await get_user_settings(request, response, db)


# ═══════════════════════════════════════════════════════════════════════════
# 2. Real-Time WebSockets
# ═══════════════════════════════════════════════════════════════════════════

@router.websocket("/ws/processing/{document_id}")
async def websocket_processing_endpoint(websocket: WebSocket, document_id: int):
    req_sid = (websocket.query_params.get("ws") or websocket.cookies.get("excelflow_session") or "").strip()[:64]
    async with async_session_factory() as auth_db:
        chk_doc = (await auth_db.execute(select(Document.session_id).where(Document.id == document_id))).scalar_one_or_none()
        if chk_doc and req_sid and chk_doc != req_sid:
            await websocket.close(code=4403, reason="Forbidden")
            return
    await ws_manager.connect(websocket, document_id)
    try:
        async with async_session_factory() as session:
            doc = (await session.execute(select(Document).where(Document.id == document_id))).scalar_one_or_none()
            job = (
                await session.execute(
                    select(ProcessingJob)
                    .where(ProcessingJob.document_id == document_id)
                    .order_by(ProcessingJob.created_at.desc())
                    .limit(1)
                )
            ).scalar_one_or_none()
            logs = (
                await session.execute(
                    select(ProcessingLog)
                    .where(ProcessingLog.document_id == document_id)
                    .order_by(ProcessingLog.timestamp.asc())
                )
            ).scalars().all()

            await websocket.send_json({
                "type": "initial_state",
                "data": {
                    "document_id": document_id,
                    "job_id": job.id if job else None,
                    "overall_status": job.status if job else (doc.status if doc else "unknown"),
                    "sync_status": doc.sync_status if doc else "pending",
                    "current_stage": job.current_stage if job else None,
                    "progress_percent": job.progress_percent if job else 0,
                    "stages": [
                        {
                            "stage": l.stage,
                            "status": l.status,
                            "message": l.message,
                            "job_id": l.job_id,
                            "timestamp": l.timestamp.isoformat(),
                        }
                        for l in logs
                    ],
                },
            })

        while True:
            msg = await websocket.receive_text()
            if msg == "ping":
                await websocket.send_text("pong")
    except WebSocketDisconnect:
        ws_manager.disconnect(websocket, document_id)
    except Exception:
        ws_manager.disconnect(websocket, document_id)


@router.websocket("/ws/events")
async def websocket_global_events(websocket: WebSocket):
    await ws_manager.connect_global(websocket)
    try:
        while True:
            msg = await websocket.receive_text()
            if msg == "ping":
                await websocket.send_text("pong")
    except WebSocketDisconnect:
        ws_manager.disconnect_global(websocket)
    except Exception:
        ws_manager.disconnect_global(websocket)


# ═══════════════════════════════════════════════════════════════════════════
# 3. Document Upload, Extraction, Validation & Structured JSON
# ═══════════════════════════════════════════════════════════════════════════

@router.post("/upload", response_model=List[DocumentUpload])
async def upload_documents(
    request: Request,
    response: Response,
    background_tasks: BackgroundTasks,
    files: List[UploadFile] = File(...),
    auto_process: bool = Query(True),
    operating_mode: Optional[str] = Query(None),
    workbook_path: Optional[str] = Query(None),
    worksheet_name: Optional[str] = Query(None),
    pdf_password: Optional[str] = Query(None),
    target_fields: Optional[str] = Query(None),
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    rate_limiter.check(f"upload:{sid}", settings.rate_limit_upload_per_min, 60)
    cfg = await _get_or_create_settings(db, sid)
    eff_mode = operating_mode or cfg.operating_mode
    parsed_target_fields = [f.strip() for f in (target_fields or "").split(",") if f.strip()] or None
    upload_path = ensure_directory(settings.upload_path)
    uploaded_docs: List[Document] = []
    queued_job_ids: List[str] = []

    for f in files:
        ext = Path(f.filename or "").suffix.lower()
        if ext not in ALLOWED_UPLOAD_EXTENSIONS:
            raise HTTPException(
                status_code=400,
                detail=f"Unsupported format '{ext}' for {f.filename}. Supported: PDF, DOCX, DOC, XLSX, XLS, CSV, TXT, JPG, JPEG, PNG, TIFF, BMP, WEBP.",
            )

        content = await f.read()
        file_size = len(content)
        if file_size == 0:
            raise HTTPException(status_code=400, detail=f"Uploaded file {f.filename} is empty.")
        if file_size > settings.max_upload_size:
            raise HTTPException(status_code=400, detail=f"File {f.filename} exceeds max upload size.")

        unique_name = generate_unique_filename(f.filename)
        dest_path = upload_path / unique_name
        dest_path.write_bytes(content)

        # Verify PDF encryption cleanly before queuing background processing
        if ext == ".pdf":
            try:
                await asyncio.to_thread(MultiFormatDocumentParser.verify_pdf_access, dest_path, pdf_password)
            except PDFPasswordRequiredError as pw_err:
                try:
                    dest_path.unlink(missing_ok=True)
                except OSError:
                    pass
                raise HTTPException(status_code=422, detail=f"PASSWORD_REQUIRED: {pw_err}")
            except Exception as pdf_err:
                try:
                    dest_path.unlink(missing_ok=True)
                except OSError:
                    pass
                raise HTTPException(status_code=400, detail=f"Invalid or corrupted PDF file: {pdf_err}")

        content_hash = await asyncio.to_thread(compute_sha256, dest_path)
        existing_dup = (
            await db.execute(
                select(Document).where(
                    Document.session_id == sid,
                    Document.content_hash == content_hash,
                ).order_by(Document.id.asc()).limit(1)
            )
        ).scalar_one_or_none()

        doc = Document(
            session_id=sid,
            filename=f.filename,
            file_path=str(dest_path),
            file_type=get_file_type(f.filename),
            file_size=file_size,
            content_hash=content_hash,
            duplicate_of_document_id=existing_dup.id if existing_dup else None,
            status="queued" if auto_process else "uploaded",
            sync_status="pending",
        )
        db.add(doc)
        await db.flush()
        uploaded_docs.append(doc)

        if auto_process:
            job_id = f"job_{uuid.uuid4().hex[:12]}"
            db.add(ProcessingJob(
                id=job_id,
                document_id=doc.id,
                status="queued",
                current_stage="queued",
                progress_percent=0,
                target_workbook_path=workbook_path,
                target_worksheet_name=worksheet_name,
                operating_mode=eff_mode,
                sync_status="pending",
                options_json=json.dumps({"target_fields": parsed_target_fields} if parsed_target_fields else {}),
            ))
            await db.flush()
            worker_manager.set_transient_password(job_id, pdf_password)
            queued_job_ids.append(job_id)

    await db.commit()
    for d in uploaded_docs:
        await db.refresh(d)
    for jid in queued_job_ids:
        worker_manager.notify(jid)
    return uploaded_docs


@router.post("/process/{document_id}", response_model=MessageResponse)
async def process_document_endpoint(
    document_id: int,
    request: Request,
    response: Response,
    background_tasks: BackgroundTasks,
    operating_mode: Optional[str] = Query(None),
    workbook_path: Optional[str] = Query(None),
    worksheet_name: Optional[str] = Query(None),
    pdf_password: Optional[str] = Query(None),
    target_fields: Optional[str] = Query(None),
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    cfg = await _get_or_create_settings(db, sid)
    eff_mode = operating_mode or cfg.operating_mode
    parsed_target_fields = [f.strip() for f in (target_fields or "").split(",") if f.strip()] or None
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    if Path(doc.file_path).suffix.lower() == ".pdf":
        try:
            await asyncio.to_thread(MultiFormatDocumentParser.verify_pdf_access, Path(doc.file_path), pdf_password)
        except PDFPasswordRequiredError as pw_err:
            raise HTTPException(status_code=422, detail=f"PASSWORD_REQUIRED: {pw_err}")

    job_id = f"job_{uuid.uuid4().hex[:12]}"
    db.add(ProcessingJob(
        id=job_id,
        document_id=document_id,
        status="queued",
        current_stage="queued",
        progress_percent=0,
        target_workbook_path=workbook_path,
        target_worksheet_name=worksheet_name,
        operating_mode=eff_mode,
        sync_status="pending",
        options_json=json.dumps({"target_fields": parsed_target_fields} if parsed_target_fields else {}),
    ))
    doc.status = "queued"
    await db.commit()
    worker_manager.set_transient_password(job_id, pdf_password)
    worker_manager.notify(job_id)
    return MessageResponse(message="Processing job started.", detail=job_id)


@router.get("/jobs", response_model=List[ProcessingJobItem])
async def list_jobs(request: Request, response: Response, limit: int = Query(30, le=100), db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    rows = (
        await db.execute(
            select(ProcessingJob)
            .join(Document, ProcessingJob.document_id == Document.id)
            .where(Document.session_id == sid)
            .order_by(ProcessingJob.created_at.desc())
            .limit(limit)
        )
    ).scalars().all()
    if not rows:
        return []
    doc_ids = list({j.document_id for j in rows})
    rec_rows = (
        await db.execute(
            select(ExtractedData.document_id, func.count(ExtractedData.id))
            .where(ExtractedData.document_id.in_(doc_ids))
            .group_by(ExtractedData.document_id)
        )
    ).all()
    rec_map = {int(did): int(cnt) for did, cnt in rec_rows}
    return [
        ProcessingJobItem.model_validate(j).model_copy(update={"records_extracted": rec_map.get(j.document_id, 0)})
        for j in rows
    ]


@router.post("/jobs/{job_id}/cancel", response_model=MessageResponse)
async def cancel_job(job_id: str, request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    job = (
        await db.execute(
            select(ProcessingJob)
            .join(Document, ProcessingJob.document_id == Document.id)
            .where(ProcessingJob.id == job_id, Document.session_id == sid)
        )
    ).scalar_one_or_none()
    if not job:
        raise HTTPException(status_code=404, detail="Processing job not found.")
    if job.status in ("completed", "failed", "cancelled"):
        return MessageResponse(message=f"Job already {job.status}.")
    job.cancel_requested = True
    await db.commit()
    return MessageResponse(message="Cancellation requested.", detail=job_id)


def _parse_id_csv(raw_ids: Optional[str]) -> Optional[List[int]]:
    if not raw_ids:
        return None
    out: List[int] = []
    for seg in raw_ids.split(","):
        seg = seg.strip()
        if seg.isdigit():
            out.append(int(seg))
    return out or None


@router.get("/documents", response_model=List[DocumentListItem])
async def list_documents(request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    docs = (
        await db.execute(select(Document).where(Document.session_id == sid).order_by(Document.upload_time.desc()))
    ).scalars().all()
    if not docs:
        return []
    doc_ids = [d.id for d in docs]
    rec_rows = (
        await db.execute(
            select(ExtractedData.document_id, func.count(ExtractedData.id))
            .where(ExtractedData.document_id.in_(doc_ids))
            .group_by(ExtractedData.document_id)
        )
    ).all()
    rec_map = {int(did): int(cnt) for did, cnt in rec_rows}
    return [
        DocumentListItem.model_validate(d).model_copy(update={"records_extracted": rec_map.get(d.id, 0)})
        for d in docs
    ]


@router.get("/documents/export-dataset")
async def export_multi_document_dataset(
    request: Request,
    response: Response,
    format: str = Query("xlsx"),
    document_ids: Optional[str] = Query(None),
    db: AsyncSession = Depends(get_db),
):
    """Exports complete multi-document extracted dataset across the current user workspace as .xlsx or .csv."""
    sid = get_session_id(request, response)
    doc_id_list = _parse_id_csv(document_ids)
    doc_stmt = select(Document).where(Document.session_id == sid)
    if doc_id_list:
        doc_stmt = doc_stmt.where(Document.id.in_(doc_id_list))
    docs = (await db.execute(doc_stmt.order_by(Document.id.asc()))).scalars().all()
    if not docs:
        raise HTTPException(status_code=404, detail="No documents found to export.")

    d_ids = [d.id for d in docs]
    doc_names = {d.id: d.filename for d in docs}
    records = (
        await db.execute(
            select(ExtractedData)
            .where(ExtractedData.document_id.in_(d_ids), ExtractedData.validation_status != "rejected")
            .order_by(ExtractedData.document_id, ExtractedData.page_number, ExtractedData.id)
        )
    ).scalars().all()
    tables = (
        await db.execute(
            select(ExtractedTable)
            .where(ExtractedTable.document_id.in_(d_ids))
            .order_by(ExtractedTable.document_id, ExtractedTable.page_number, ExtractedTable.table_index)
        )
    ).scalars().all()

    payload: List[Dict[str, Any]] = []
    for rec in records:
        payload.extend(_build_excel_payload([rec], doc_names.get(rec.document_id, f"Doc_{rec.document_id}")))

    if (format or "").lower() == "csv":
        csv_bytes = await asyncio.to_thread(ExcelAutomationEngine.export_records_to_csv_bytes, payload)
        return StreamingResponse(
            io.BytesIO(csv_bytes),
            media_type="text/csv; charset=utf-8",
            headers={"Content-Disposition": 'attachment; filename="ExcelFlow_Dataset.csv"'},
        )

    table_dicts = [
        {
            "page_number": t.page_number,
            "headers": json.loads(t.headers_json or "[]"),
            "rows": json.loads(t.rows_json or "[]"),
        }
        for t in tables
    ]
    xlsx_bytes = await asyncio.to_thread(
        ExcelAutomationEngine.export_records_to_xlsx_bytes, "ExcelFlow_Dataset", table_dicts, payload
    )
    return StreamingResponse(
        io.BytesIO(xlsx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="ExcelFlow_Dataset.xlsx"'},
    )


@router.get("/documents/{document_id}", response_model=DocumentDetail)
async def get_document_details(document_id: int, request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    rec_count = (await db.execute(select(func.count(ExtractedData.id)).where(ExtractedData.document_id == document_id))).scalar_one()
    tbl_count = (await db.execute(select(func.count(ExtractedTable.id)).where(ExtractedTable.document_id == document_id))).scalar_one()
    diag_count = (await db.execute(select(func.count(ExtractedDiagram.id)).where(ExtractedDiagram.document_id == document_id))).scalar_one()
    chunk_count = (await db.execute(select(func.count(DocumentChunk.id)).where(DocumentChunk.document_id == document_id))).scalar_one()
    ret_count = (await db.execute(select(func.count(RagRetrievalLog.id)).where(RagRetrievalLog.document_id == document_id))).scalar_one()

    eng_summary: Optional[Dict[str, Any]] = None
    try:
        eng_json_path = settings.output_path / f"eng_report_doc_{document_id}.json"
        if eng_json_path.exists():
            raw_eng = json.loads(eng_json_path.read_text(encoding="utf-8"))
            ov = raw_eng.get("overview") or {}
            geom = raw_eng.get("geometry_summary") or {}
            eng_summary = {
                "is_engineering_drawing": True,
                "document_type": raw_eng.get("document_type", doc.domain),
                "overview": ov,
                "counts": {
                    "signals": len(raw_eng.get("signals") or []),
                    "tracks": len(raw_eng.get("tracks") or []),
                    "level_crossings": len(raw_eng.get("level_crossings") or []),
                    "aspect_charts": len(raw_eng.get("aspect_charts") or []),
                    "routes": len(raw_eng.get("routes") or []),
                    "measurements": len(raw_eng.get("measurements") or []),
                    "approvals": len(raw_eng.get("approvals") or []),
                    "annotations": len(raw_eng.get("annotations") or []),
                    "verification_items": len(raw_eng.get("verification_items") or []),
                },
                "geometry_summary": geom,
                "overall_confidence": raw_eng.get("overall_confidence", 0.0),
                "manual_verification_required_count": raw_eng.get("manual_verification_required_count", 0),
                "worksheets": [
                    "Document Overview",
                    "Signal Information",
                    "Track Information",
                    "Level Crossing Information",
                    "Signal Aspect Control Chart",
                    "Route Information",
                    "Engineering Measurements",
                    "Approval Information",
                    "Annotations and Extracted Text",
                    "Verification Confidence Report",
                ],
            }
    except Exception:
        eng_summary = None

    return DocumentDetail(
        id=doc.id,
        filename=doc.filename,
        file_path=doc.file_path,
        file_type=doc.file_type,
        file_size=doc.file_size,
        status=doc.status,
        sync_status=doc.sync_status,
        sync_error=doc.sync_error,
        last_synced_at=doc.last_synced_at,
        upload_time=doc.upload_time,
        processed_time=doc.processed_time,
        page_count=doc.page_count,
        domain=doc.domain,
        domain_confidence=doc.domain_confidence or 0.0,
        classification_summary=doc.classification_summary,
        text_content_summary=doc.text_content_summary,
        extracted_records_count=rec_count,
        extracted_tables_count=tbl_count,
        extracted_diagrams_count=diag_count,
        content_hash=doc.content_hash,
        duplicate_of_document_id=doc.duplicate_of_document_id,
        rag_indexed=bool(doc.rag_indexed),
        rag_chunk_count=chunk_count,
        rag_retrieval_count=ret_count,
        failed_pages=_safe_json_list(doc.failed_pages_json),
        engineering_summary=eng_summary,
    )


@router.get("/documents/{document_id}/engineering-insights")
async def get_document_engineering_insights(
    document_id: int,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")
    eng_json_path = settings.output_path / f"eng_report_doc_{document_id}.json"
    if not eng_json_path.exists():
        return {"available": False, "document_id": document_id, "report": None}
    try:
        report = json.loads(eng_json_path.read_text(encoding="utf-8"))
        return {"available": True, "document_id": document_id, "report": report}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Failed to read engineering insights: {exc}")


async def _save_railway_graph_artifact(db: AsyncSession, document_id: int, sid: str, graph: Dict[str, Any]) -> None:
    """Writes graph JSON to disk cache and persists durably in PostgreSQL/SQLite."""
    payload_str = json.dumps(graph, ensure_ascii=False)
    try:
        (settings.output_path / f"eng_graph_doc_{document_id}.json").write_text(payload_str, encoding="utf-8")
    except Exception as exc:
        logger.warning(f"Disk cache write note for railway graph doc #{document_id}: {exc}")
    existing = (
        await db.execute(select(RailwayGraphArtifact).where(RailwayGraphArtifact.document_id == document_id))
    ).scalar_one_or_none()
    if existing:
        existing.session_id = sid
        existing.graph_json = payload_str
    else:
        db.add(RailwayGraphArtifact(document_id=document_id, session_id=sid, graph_json=payload_str))


async def _load_railway_graph_artifact(db: AsyncSession, document_id: int, sid: str) -> Optional[Dict[str, Any]]:
    """Loads railway graph from disk cache or restores transparently from PostgreSQL/SQLite after restart."""
    graph_path = settings.output_path / f"eng_graph_doc_{document_id}.json"
    if graph_path.exists():
        try:
            return json.loads(graph_path.read_text(encoding="utf-8"))
        except Exception:
            pass
    row = (
        await db.execute(
            select(RailwayGraphArtifact).where(
                RailwayGraphArtifact.document_id == document_id,
                RailwayGraphArtifact.session_id == sid,
            )
        )
    ).scalar_one_or_none()
    if not row or not row.graph_json:
        return None
    try:
        graph = json.loads(row.graph_json)
        try:
            settings.output_path.mkdir(parents=True, exist_ok=True)
            graph_path.write_text(row.graph_json, encoding="utf-8")
        except Exception:
            pass
        return graph
    except Exception:
        return None


@router.get("/documents/{document_id}/railway-graph")
async def get_document_railway_graph(
    document_id: int,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    """Returns extracted Railway Track & Signal Topology Graph plus 11 categorized tables."""
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")
    try:
        from app.services.railway_intelligence import RailwaySignallingIntelligenceEngine
        graph = await _load_railway_graph_artifact(db, document_id, sid)
        if graph is None:
            return {"available": False, "document_id": document_id, "graph": None}
        graph = RailwaySignallingIntelligenceEngine._ensure_enriched_graph(graph)
        graph["verification_summary"] = RailwaySignallingIntelligenceEngine.compute_verification_summary(graph)
        return {"available": True, "document_id": document_id, "graph": graph}
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Failed to read railway graph: {exc}")


@router.post("/documents/{document_id}/railway-graph/verify-item")
async def verify_railway_graph_item(
    document_id: int,
    payload: Dict[str, Any],
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    """Records a human engineer's VERIFIED / NEEDS VERIFICATION / REJECTED review for one railway graph item."""
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")
    graph = await _load_railway_graph_artifact(db, document_id, sid)
    if graph is None:
        raise HTTPException(status_code=404, detail="Railway graph data not found for this document.")

    reviewer_name = str(payload.get("reviewer_name") or "").strip()
    reviewer_designation = str(payload.get("reviewer_designation") or "").strip()
    if not reviewer_name or not reviewer_designation:
        raise HTTPException(status_code=400, detail="reviewer_name and reviewer_designation are required for audit traceability.")

    from app.services.railway_intelligence import RailwaySignallingIntelligenceEngine
    try:
        graph = RailwaySignallingIntelligenceEngine._ensure_enriched_graph(graph)
        updated = RailwaySignallingIntelligenceEngine.apply_item_verification(
            graph,
            item_type=str(payload.get("item_type") or "node"),
            item_id=str(payload.get("item_id") or ""),
            decision=str(payload.get("decision") or ""),
            reviewer_name=reviewer_name,
            reviewer_designation=reviewer_designation,
            note=str(payload.get("note") or "").strip(),
        )
        await _save_railway_graph_artifact(db, document_id, sid, updated)
        db.add(ProcessingLog(
            document_id=document_id,
            job_id=f"verify_{document_id}",
            stage="engineering_verification",
            status="completed",
            message=f"{reviewer_name} ({reviewer_designation}) marked {payload.get('item_type')}:{payload.get('item_id')} -> {payload.get('decision')}",
        ))
        await db.commit()
        return {"ok": True, "document_id": document_id, "graph": updated}
    except ValueError as ve:
        raise HTTPException(status_code=400, detail=str(ve))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Failed to persist verification review: {exc}")


@router.post("/documents/{document_id}/railway-graph/signoff")
async def signoff_railway_graph(
    document_id: int,
    payload: Dict[str, Any],
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    """Records a human engineering review sign-off for a processed railway drawing."""
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")
    graph = await _load_railway_graph_artifact(db, document_id, sid)
    if graph is None:
        raise HTTPException(status_code=404, detail="Railway graph data not found for this document.")

    reviewer_name = str(payload.get("reviewer_name") or "").strip()
    reviewer_designation = str(payload.get("reviewer_designation") or "").strip()
    confirm_human_review = bool(payload.get("confirm_human_review"))
    if not reviewer_name or not reviewer_designation:
        raise HTTPException(status_code=400, detail="Engineer Name and Designation are required for sign-off.")
    if not confirm_human_review:
        raise HTTPException(status_code=400, detail="You must confirm that a qualified human engineer reviewed the extracted data.")

    from app.services.railway_intelligence import RailwaySignallingIntelligenceEngine
    graph = RailwaySignallingIntelligenceEngine._ensure_enriched_graph(graph)
    updated = RailwaySignallingIntelligenceEngine.record_engineer_signoff(
        graph,
        reviewer_name=reviewer_name,
        reviewer_designation=reviewer_designation,
        employee_id=str(payload.get("employee_id") or "").strip(),
        remarks=str(payload.get("remarks") or "").strip(),
    )
    await _save_railway_graph_artifact(db, document_id, sid, updated)
    so = updated["engineer_signoff"]
    db.add(ProcessingLog(
        document_id=document_id,
        job_id=f"signoff_{document_id}",
        stage="engineering_signoff",
        status="completed",
        message=f"Sign-off ({so['status']}) by {reviewer_name} ({reviewer_designation}) — {so['pending_items_at_signoff']} pending item(s).",
    ))
    await db.commit()
    return {"ok": True, "document_id": document_id, "signoff": so, "graph": updated}


@router.get("/documents/{document_id}/original-page-image")
async def get_original_drawing_hires_image(
    document_id: int,
    request: Request,
    response: Response,
    page: int = Query(1, ge=1),
    ws: Optional[str] = Query(None),
    pt: Optional[str] = Query(None),
    db: AsyncSession = Depends(get_db),
):
    """Renders crisp (up to 2400px wide) PNG image of original railway CAD drawing for Mode A viewer."""
    sid = ""
    if pt:
        claims = decode_signed_token(pt)
        if claims and claims.get("sid"):
            sid = str(claims["sid"])[:64]
    if not sid and ws and len(ws.strip()) >= 8:
        sid = ws.strip()[:64]
    if not sid:
        sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    images_dir = ensure_directory(settings.output_path / f"doc_{document_id}" / "images")
    hires_png = images_dir / f"hires_page_{page}.png"
    if not hires_png.exists():
        src_path = Path(doc.file_path)
        if src_path.exists() and src_path.suffix.lower() == ".pdf":
            def _render_hires():
                import os
                import fitz
                pdf = fitz.open(str(src_path))
                try:
                    p_idx = min(max(page - 1, 0), max(0, len(pdf) - 1))
                    pg = pdf[p_idx]
                    w_pt = max(float(pg.rect.width or 1.0), 1.0)
                    target_w = 1800.0 if (os.environ.get("RENDER") or "").lower() == "true" else 2400.0
                    scale = max(0.3, min(2.2, target_w / w_pt))
                    pix = pg.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                    pix.save(str(hires_png))
                    del pix
                    try:
                        fitz.TOOLS.store_shrink(100)
                    except Exception:
                        pass
                finally:
                    pdf.close()
            await asyncio.to_thread(_render_hires)
        else:
            for ext in ("png", "jpg", "jpeg", "webp"):
                cand = images_dir / f"page_{page}.{ext}"
                if cand.exists():
                    return FileResponse(
                        str(cand),
                        headers={"Cross-Origin-Resource-Policy": "cross-origin", "Cache-Control": "private, max-age=300"},
                    )
            raise HTTPException(status_code=404, detail=f"Drawing preview image for page {page} not found.")

    return FileResponse(
        str(hires_png),
        headers={"Cross-Origin-Resource-Policy": "cross-origin", "Cache-Control": "private, max-age=300"},
    )


@router.post("/railway-graph/compare")
async def compare_railway_drawings(
    payload: Dict[str, Any],
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    """Cross-document comparison between two uploaded railway drawings in the same session."""
    sid = get_session_id(request, response)
    try:
        doc_id_a = int(payload.get("doc_id_a") or 0)
        doc_id_b = int(payload.get("doc_id_b") or 0)
    except Exception:
        raise HTTPException(status_code=400, detail="Valid integer doc_id_a and doc_id_b are required.")
    if doc_id_a <= 0 or doc_id_b <= 0:
        raise HTTPException(status_code=400, detail="Both doc_id_a and doc_id_b must be provided.")

    docs = (
        await db.execute(select(Document).where(Document.id.in_([doc_id_a, doc_id_b]), Document.session_id == sid))
    ).scalars().all()
    if len(docs) < 2 and doc_id_a != doc_id_b:
        raise HTTPException(status_code=404, detail="One or both documents not found for this session.")

    graph_a = await _load_railway_graph_artifact(db, doc_id_a, sid)
    graph_b = await _load_railway_graph_artifact(db, doc_id_b, sid)
    if graph_a is None or graph_b is None:
        raise HTTPException(status_code=400, detail="Railway graph data not yet generated for one or both documents.")

    from app.services.railway_graph_builder import RailwayGraphBuilder
    return RailwayGraphBuilder.compare_graphs(graph_a, graph_b)


async def _load_session_railway_graphs(
    db: AsyncSession,
    sid: str,
    doc_ids: Optional[List[int]] = None,
) -> List[Dict[str, Any]]:
    """Loads session-isolated railway graph JSON payloads (optionally filtered by doc_ids)."""
    from app.services.railway_intelligence import RailwaySignallingIntelligenceEngine

    stmt = select(Document).where(Document.session_id == sid)
    if doc_ids:
        clean_ids = [int(x) for x in doc_ids if int(x) > 0]
        if not clean_ids:
            return []
        stmt = stmt.where(Document.id.in_(clean_ids))
    else:
        stmt = stmt.where(Document.domain.in_(("railway_signalling", "engineering_drawing")))
    docs = (await db.execute(stmt.order_by(Document.id.asc()))).scalars().all()
    if doc_ids and len(docs) < len(set(int(x) for x in doc_ids if int(x) > 0)):
        raise HTTPException(status_code=404, detail="One or more requested documents were not found for this session.")

    graphs: List[Dict[str, Any]] = []
    for d in docs:
        try:
            g = await _load_railway_graph_artifact(db, d.id, sid)
            if g is None:
                continue
            g.setdefault("document_id", d.id)
            g.setdefault("filename", d.filename)
            graphs.append(RailwaySignallingIntelligenceEngine._ensure_enriched_graph(g))
        except Exception as exc:
            logger.warning(f"Skipping unreadable railway graph for doc #{d.id}: {exc}")
    return graphs


@router.get("/railway-intelligence/project-summary")
async def get_railway_project_summary(
    request: Request,
    response: Response,
    doc_ids: Optional[str] = Query(None, description="Comma-separated document IDs"),
    db: AsyncSession = Depends(get_db),
):
    """Multi-PDF railway project summary: shared components, revision diffs, conflicts, and gaps."""
    sid = get_session_id(request, response)
    parsed_ids: Optional[List[int]] = None
    if doc_ids:
        try:
            parsed_ids = [int(x.strip()) for x in doc_ids.split(",") if x.strip()]
        except ValueError:
            raise HTTPException(status_code=400, detail="doc_ids must be comma-separated integers.")
    graphs = await _load_session_railway_graphs(db, sid, parsed_ids)
    from app.services.railway_intelligence import RailwaySignallingIntelligenceEngine
    return RailwaySignallingIntelligenceEngine.build_multi_pdf_project_summary(graphs)


@router.post("/railway-intelligence/assistant")
async def railway_engineering_assistant(
    payload: Dict[str, Any],
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    """Source-grounded Railway Signalling Engineering Assistant across one or multiple PDFs."""
    sid = get_session_id(request, response)
    question = str(payload.get("question") or "").strip()
    if not question:
        raise HTTPException(status_code=400, detail="A non-empty engineering question is required.")
    raw_ids = payload.get("doc_ids")
    parsed_ids = [int(x) for x in raw_ids if str(x).isdigit()] if isinstance(raw_ids, list) and raw_ids else None
    top_k = max(1, min(int(payload.get("top_k") or 6), 12))

    graphs = await _load_session_railway_graphs(db, sid, parsed_ids)
    rag_hits: List[Dict[str, Any]] = []
    if graphs:
        try:
            target_doc_id = graphs[0]["document_id"] if len(graphs) == 1 else None
            rag_hits = await asyncio.to_thread(
                RagDocumentEngine.hybrid_retrieve,
                query=question,
                session_id=sid,
                document_id=target_doc_id,
                top_k=top_k,
            )
        except Exception as exc:
            logger.debug(f"Railway assistant RAG retrieval note: {exc}")

    from app.services.railway_intelligence import RailwaySignallingIntelligenceEngine
    summary = RailwaySignallingIntelligenceEngine.build_multi_pdf_project_summary(graphs)
    return RailwaySignallingIntelligenceEngine.answer_railway_question(question, graphs, rag_hits=rag_hits, project_summary=summary)


@router.post("/railway-intelligence/export-consolidated-excel")
async def export_consolidated_railway_workbook(
    payload: Dict[str, Any],
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    """Generates & downloads the canonical 9-sheet consolidated Railway Signalling Excel workbook."""
    sid = get_session_id(request, response)
    raw_ids = payload.get("doc_ids")
    parsed_ids = [int(x) for x in raw_ids if str(x).isdigit()] if isinstance(raw_ids, list) and raw_ids else None
    graphs = await _load_session_railway_graphs(db, sid, parsed_ids)
    if not graphs:
        raise HTTPException(status_code=400, detail="No processed railway signalling documents found for export.")

    from app.services.railway_intelligence import RailwaySignallingIntelligenceEngine
    summary = RailwaySignallingIntelligenceEngine.build_multi_pdf_project_summary(graphs)
    recs = RailwaySignallingIntelligenceEngine.build_consolidated_9_sheet_records(graphs, summary)
    st_label = re.sub(r"[^A-Za-z0-9_-]+", "_", str(graphs[0].get("station_name") or "Railway")).strip("_") or "Railway"
    dl_name = f"{st_label}_Signalling_Intelligence_9Sheet.xlsx"

    xlsx_bytes = await asyncio.to_thread(
        ExcelAutomationEngine.export_records_to_xlsx_bytes,
        dl_name,
        [],
        recs,
    )
    return StreamingResponse(
        io.BytesIO(xlsx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{dl_name}"'},
    )


@router.post("/railway-intelligence/sync-consolidated-online")
async def sync_consolidated_railway_to_excel_online(
    payload: Dict[str, Any],
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    """Synchronizes the 9-sheet consolidated Railway Signalling workbook to Microsoft Excel Online."""
    from app.models.database_models import MicrosoftOAuthConnection
    from app.services.railway_intelligence import RailwaySignallingIntelligenceEngine

    sid = get_session_id(request, response)
    raw_ids = payload.get("doc_ids")
    parsed_ids = [int(x) for x in raw_ids if str(x).isdigit()] if isinstance(raw_ids, list) and raw_ids else None
    graphs = await _load_session_railway_graphs(db, sid, parsed_ids)
    if not graphs:
        raise HTTPException(status_code=400, detail="No processed railway signalling documents found to sync.")

    conn = (
        await db.execute(
            select(MicrosoftOAuthConnection)
            .where(MicrosoftOAuthConnection.session_id == sid, MicrosoftOAuthConnection.is_connected.is_(True))
            .limit(1)
        )
    ).scalar_one_or_none()
    if not conn or not conn.selected_item_id:
        raise HTTPException(
            status_code=400,
            detail="Microsoft Excel Online is not connected or no workbook is selected. Connect Microsoft 365 first.",
        )

    summary = RailwaySignallingIntelligenceEngine.build_multi_pdf_project_summary(graphs)
    recs = RailwaySignallingIntelligenceEngine.build_consolidated_9_sheet_records(graphs, summary)
    buckets: Dict[str, List[Dict[str, Any]]] = {}
    for r in recs:
        sr = r.get("structured_row") if isinstance(r.get("structured_row"), dict) else {}
        ws_name = ExcelAutomationEngine.sanitize_sheet_name(str(sr.get("_worksheet") or "DOCUMENT INFORMATION"))
        buckets.setdefault(ws_name, []).append(r)

    online_svc = ExcelOnlineService()
    synced_sheets: List[str] = []
    total_added = 0
    total_updated = 0
    total_skipped = 0
    all_verified = True
    errors: List[str] = []
    for tab_name, tab_recs in buckets.items():
        try:
            res = await online_svc.sync_records_to_online_workbook(
                db=db,
                conn=conn,
                records_to_insert=tab_recs,
                worksheet_name=tab_name,
                duplicate_handling="update_existing",
            )
            synced_sheets.append(tab_name)
            total_added += int(res.get("rows_added", 0))
            total_updated += int(res.get("rows_updated", 0))
            total_skipped += int(res.get("duplicates_skipped", 0))
            if not res.get("verified"):
                all_verified = False
                errors.append(f"{tab_name}: {res.get('verification_details') or 'read-back verification did not pass'}")
        except Exception as exc:
            all_verified = False
            errors.append(f"{tab_name}: {exc}")

    return {
        "status": "SYNCED" if (synced_sheets and not errors) else ("PARTIAL" if synced_sheets else "FAILED"),
        "workbook_name": conn.selected_workbook_name,
        "web_url": conn.selected_workbook_url,
        "synced_sheets": synced_sheets,
        "sheet_count": len(synced_sheets),
        "rows_added": total_added,
        "rows_updated": total_updated,
        "duplicates_skipped": total_skipped,
        "verified": all_verified and not errors,
        "errors": errors,
    }


@router.post("/railway-intelligence/channel-boq-preview")
async def preview_railway_channel_boq(
    payload: Dict[str, Any],
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    """Returns station-wise Voltage/Current Channel BOQ counts & totals derived strictly from extracted drawings."""
    from app.services.railway_channel_boq import group_graphs_by_station

    sid = get_session_id(request, response)
    raw_ids = payload.get("doc_ids")
    parsed_ids = [int(x) for x in raw_ids if str(x).isdigit()] if isinstance(raw_ids, list) and raw_ids else None
    graphs = await _load_session_railway_graphs(db, sid, parsed_ids)
    if not graphs:
        raise HTTPException(status_code=400, detail="No processed railway signalling documents found for Channel BOQ.")

    stations = group_graphs_by_station(graphs)
    return {
        "station_count": len(stations),
        "summary_sheet": f"total {len(stations)} stn",
        "stations": stations,
    }


@router.post("/railway-intelligence/export-channel-boq")
async def export_railway_channel_boq(
    payload: Dict[str, Any],
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    """Downloads the formatted station-wise Channel Estimation BOQ (.xlsx) with live Excel formulas & merges."""
    from app.services.railway_channel_boq import build_channel_boq_xlsx_bytes

    sid = get_session_id(request, response)
    raw_ids = payload.get("doc_ids")
    parsed_ids = [int(x) for x in raw_ids if str(x).isdigit()] if isinstance(raw_ids, list) and raw_ids else None
    graphs = await _load_session_railway_graphs(db, sid, parsed_ids)
    if not graphs:
        raise HTTPException(status_code=400, detail="No processed railway signalling documents found for Channel BOQ export.")

    dl_name, xlsx_bytes, _meta = await asyncio.to_thread(build_channel_boq_xlsx_bytes, graphs)
    return StreamingResponse(
        io.BytesIO(xlsx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{dl_name}"'},
    )


@router.post("/railway-intelligence/sync-channel-boq-online")
async def sync_railway_channel_boq_online(
    payload: Dict[str, Any],
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    """
    Uploads the exact formatted station-wise Channel Estimation BOQ (.xlsx) — preserving
    merges, green #92D050 station headers, amber verification cells, live formulas, and
    cross-sheet 'total N stn' links — directly to Microsoft Excel Online (OneDrive) and
    verifies every worksheet via Microsoft Graph read-back.
    """
    from app.models.database_models import ExcelSyncAudit, MicrosoftOAuthConnection
    from app.services.railway_channel_boq import build_channel_boq_xlsx_bytes

    sid = get_session_id(request, response)
    raw_ids = payload.get("doc_ids")
    parsed_ids = [int(x) for x in raw_ids if str(x).isdigit()] if isinstance(raw_ids, list) and raw_ids else None
    graphs = await _load_session_railway_graphs(db, sid, parsed_ids)
    if not graphs:
        raise HTTPException(status_code=400, detail="No processed railway signalling documents found to sync BOQ.")

    conn = (
        await db.execute(
            select(MicrosoftOAuthConnection)
            .where(MicrosoftOAuthConnection.session_id == sid, MicrosoftOAuthConnection.is_connected.is_(True))
            .limit(1)
        )
    ).scalar_one_or_none()
    if not conn:
        raise HTTPException(
            status_code=400,
            detail="Microsoft Excel Online is not connected. Connect Microsoft 365 under Excel Automation first.",
        )

    dl_name, xlsx_bytes, meta = await asyncio.to_thread(build_channel_boq_xlsx_bytes, graphs)
    online_svc = ExcelOnlineService()
    try:
        res = await online_svc.upload_formatted_xlsx_and_verify(
            db=db,
            conn=conn,
            filename=dl_name,
            xlsx_bytes=xlsx_bytes,
            expected_sheets=meta.get("sheet_names") or [],
            set_as_selected=bool(payload.get("select_workbook", False)),
        )
    except Exception as exc:
        logger.warning(f"Channel BOQ Excel Online upload failed: {exc}")
        raise HTTPException(status_code=502, detail=f"Microsoft Excel Online upload failed: {exc}")

    # Record audit entry for primary doc
    try:
        db.add(ExcelSyncAudit(
            session_id=sid,
            document_id=int(graphs[0]["document_id"]),
            workbook_name=res["workbook_name"],
            file_path=res.get("web_url") or f"graph://onedrive/{res.get('item_id')}",
            worksheet_name=", ".join(res.get("synced_sheets") or [])[:120],
            engine_used="microsoft_graph_excel_online_xlsx",
            operating_mode="manual",
            rows_inserted=17 * int(meta.get("station_count") or 1),
            rows_updated=0,
            duplicates_skipped=0,
            verified=bool(res.get("verified")),
            verification_details=res.get("verification_details", ""),
            status="Synchronized" if res.get("verified") else "Uploaded",
            error_message=None if res.get("verified") else res.get("verification_details"),
        ))
        await db.commit()
    except Exception as audit_exc:
        logger.debug(f"Channel BOQ audit log note: {audit_exc}")

    return {
        "status": res["status"],
        "workbook_name": res["workbook_name"],
        "web_url": res.get("web_url"),
        "synced_sheets": res.get("synced_sheets") or [],
        "sheet_count": int(res.get("sheet_count") or 0),
        "rows_added": 17 * int(meta.get("station_count") or 1),
        "rows_updated": 0,
        "duplicates_skipped": 0,
        "verified": bool(res.get("verified")),
        "verification_details": res.get("verification_details", ""),
        "errors": [] if res.get("verified") else [res.get("verification_details", "Worksheet verification incomplete")],
    }


@router.delete("/documents/{document_id}", response_model=MessageResponse)
async def delete_document(document_id: int, request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    await asyncio.to_thread(RagDocumentEngine.delete_document_vectors, document_id)
    try:
        Path(doc.file_path).unlink(missing_ok=True)
        shutil.rmtree(settings.output_path / f"doc_{document_id}", ignore_errors=True)
        (settings.output_path / f"eng_report_doc_{document_id}.json").unlink(missing_ok=True)
        (settings.output_path / f"eng_graph_doc_{document_id}.json").unlink(missing_ok=True)
    except Exception:
        pass

    await db.delete(doc)
    await db.commit()
    return MessageResponse(message=f"Deleted '{doc.filename}'.")


@router.get("/documents/{document_id}/content")
async def get_document_content(document_id: int, request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    pages = []
    if doc.page_texts_json:
        try:
            pages = json.loads(doc.page_texts_json)
        except Exception:
            pages = []

    return {
        "document_id": doc.id,
        "filename": doc.filename,
        "file_type": doc.file_type,
        "page_count": doc.page_count or len(pages) or 1,
        "domain": doc.domain,
        "domain_confidence": doc.domain_confidence or 0.0,
        "classification_summary": doc.classification_summary,
        "full_text": doc.full_text or doc.text_content_summary or "",
        "pages": pages,
        "failed_pages": _safe_json_list(doc.failed_pages_json),
    }


@router.get("/documents/{document_id}/pages/{page_num}/preview")
async def get_document_page_preview(
    document_id: int,
    page_num: int,
    request: Request,
    response: Response,
    ws: Optional[str] = Query(None),
    pt: Optional[str] = Query(None),
    db: AsyncSession = Depends(get_db),
):
    sid = ""
    if pt:
        claims = decode_signed_token(pt)
        if claims and claims.get("sid"):
            sid = str(claims["sid"])[:64]
    if not sid and ws and len(ws.strip()) >= 8:
        sid = ws.strip()[:64]
    if not sid:
        sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")
    images_dir = settings.output_path / f"doc_{document_id}" / "images"
    for ext in ("png", "jpg", "jpeg", "webp"):
        cand = images_dir / f"page_{page_num}.{ext}"
        if cand.exists():
            return FileResponse(
                str(cand),
                headers={"Cross-Origin-Resource-Policy": "cross-origin", "Cache-Control": "private, max-age=300"},
            )
    raise HTTPException(status_code=404, detail=f"Preview for page {page_num} not found.")


@router.get("/documents/{document_id}/processing-status", response_model=ProcessingStatus)
async def get_processing_status(document_id: int, request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    job = (
        await db.execute(
            select(ProcessingJob)
            .where(ProcessingJob.document_id == document_id)
            .order_by(ProcessingJob.created_at.desc())
            .limit(1)
        )
    ).scalar_one_or_none()
    logs = (
        await db.execute(
            select(ProcessingLog)
            .where(ProcessingLog.document_id == document_id)
            .order_by(ProcessingLog.timestamp.asc())
        )
    ).scalars().all()

    return ProcessingStatus(
        document_id=document_id,
        job_id=job.id if job else None,
        overall_status=job.status if job else doc.status,
        sync_status=doc.sync_status,
        current_stage=job.current_stage if job else doc.status,
        progress_percent=job.progress_percent if job else (100 if doc.status == "completed" else 0),
        stages=[
            ProcessingStage(
                stage=l.stage, status=l.status, message=l.message, job_id=l.job_id, timestamp=l.timestamp
            )
            for l in logs
        ],
    )


@router.get("/documents/{document_id}/tables", response_model=List[ExtractedTableItem])
async def get_document_tables(document_id: int, request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")
    rows = (
        await db.execute(
            select(ExtractedTable)
            .where(ExtractedTable.document_id == document_id)
            .order_by(ExtractedTable.page_number, ExtractedTable.table_index)
        )
    ).scalars().all()
    return [
        ExtractedTableItem(
            id=r.id,
            document_id=r.document_id,
            page_number=r.page_number,
            table_index=r.table_index,
            title=r.title,
            category=r.category,
            headers=json.loads(r.headers_json or "[]"),
            rows=json.loads(r.rows_json or "[]"),
            row_count=r.row_count,
            col_count=r.col_count,
            confidence=r.confidence,
            extraction_method=r.extraction_method,
        )
        for r in rows
    ]


@router.get("/documents/{document_id}/structured-json")
async def get_document_structured_json(document_id: int, request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    """Exports canonical structured JSON schema matching {document, page, table, columns, rows} per Section 7."""
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")
    tables = (
        await db.execute(
            select(ExtractedTable).where(ExtractedTable.document_id == document_id).order_by(ExtractedTable.page_number, ExtractedTable.table_index)
        )
    ).scalars().all()
    bundles = []
    for t in tables:
        cols = json.loads(t.headers_json or "[]")
        raw_rows = json.loads(t.rows_json or "[]")
        obj_rows = [{cols[i]: (r[i] if i < len(r) else "") for i in range(len(cols))} for r in raw_rows]
        bundles.append({
            "document": doc.filename,
            "page": t.page_number,
            "table": t.title or f"Table {t.table_index}",
            "columns": cols,
            "rows": obj_rows,
        })
    return {"document": doc.filename, "tables": bundles}


@router.get("/documents/{document_id}/diagrams")
async def get_document_diagrams(document_id: int, request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")
    rows = (
        await db.execute(
            select(ExtractedDiagram)
            .where(ExtractedDiagram.document_id == document_id)
            .order_by(ExtractedDiagram.page_number, ExtractedDiagram.diagram_index)
        )
    ).scalars().all()
    return [
        {
            "id": d.id,
            "page_number": d.page_number,
            "filename": d.filename,
            "url": d.image_url,
            "provider": d.provider,
            "needs_review": d.needs_review,
            "analysis": {
                "diagram_type": d.diagram_type,
                "description": d.description or "",
                "components": json.loads(d.components_json or "[]"),
                "connections": json.loads(d.connections_json or "[]"),
                "symbols": json.loads(d.symbols_json or "[]"),
                "labels": json.loads(d.labels_json or "[]"),
                "measurements": json.loads(d.measurements_json or "[]"),
                "confidence": d.confidence,
                "needs_review": d.needs_review,
            },
        }
        for d in rows
    ]


@router.get("/documents/{document_id}/rag-context")
async def get_document_rag_context(
    document_id: int, request: Request, response: Response, db: AsyncSession = Depends(get_db)
):
    """Returns persisted structure-aware chunks, embedding metadata, ChromaDB health, and retrieval logs."""
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    chunks = (
        await db.execute(
            select(DocumentChunk)
            .where(DocumentChunk.document_id == document_id)
            .order_by(DocumentChunk.chunk_index.asc())
        )
    ).scalars().all()
    logs = (
        await db.execute(
            select(RagRetrievalLog)
            .where(RagRetrievalLog.document_id == document_id)
            .order_by(RagRetrievalLog.id.asc())
        )
    ).scalars().all()
    rag_health = await asyncio.to_thread(RagDocumentEngine.get_health)

    return {
        "document_id": doc.id,
        "filename": doc.filename,
        "content_hash": doc.content_hash,
        "duplicate_of_document_id": doc.duplicate_of_document_id,
        "rag_indexed": bool(doc.rag_indexed),
        "vector_store": rag_health,
        "chunks_count": len(chunks),
        "chunks": [
            {
                "id": c.id,
                "chunk_index": c.chunk_index,
                "chunk_type": c.chunk_type,
                "page_number": c.page_number,
                "section_heading": c.section_heading,
                "table_title": c.table_title,
                "headers": json.loads(c.headers_json or "[]"),
                "token_count": c.token_count,
                "embedding_model": c.embedding_model,
                "embedding_dim": c.embedding_dim,
                "vector_id": c.vector_id,
                "content": c.content,
            }
            for c in chunks
        ],
        "retrieval_logs": [
            {
                "id": lg.id,
                "query_text": lg.query_text,
                "retrieval_strategy": lg.retrieval_strategy,
                "retrieved_count": lg.retrieved_count,
                "context_summary": lg.context_summary,
                "analysis_provider": lg.analysis_provider,
                "structured_findings_count": lg.structured_findings_count,
                "retrieved_chunks": json.loads(lg.retrieved_chunks_json or "[]"),
                "created_at": lg.created_at.isoformat(),
            }
            for lg in logs
        ],
    }


@router.post("/documents/{document_id}/rag-query")
async def query_document_rag_endpoint(
    document_id: int,
    payload: RagQueryRequest,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    """Runs hybrid ChromaDB Cosine + BM25 retrieval + evidence-grounded synthesis for a query."""
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")
    if not (payload.query or "").strip():
        raise HTTPException(status_code=400, detail="Query text cannot be empty.")

    return await RagDocumentEngine.query_document_rag(
        db_session=db,
        document_id=document_id,
        session_id=sid,
        query_text=payload.query.strip(),
        top_k=max(1, min(int(payload.top_k or 6), 20)),
        chunk_type=payload.chunk_type,
        page_number=payload.page_number,
        cross_document=bool(payload.cross_document),
    )


@router.get("/documents/{document_id}/extracted-data", response_model=List[ExtractedRecord])
async def get_extracted_data(
    document_id: int, request: Request, response: Response, validation_status: Optional[str] = Query(None), db: AsyncSession = Depends(get_db)
):
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")
    stmt = select(ExtractedData).where(ExtractedData.document_id == document_id)
    if validation_status:
        stmt = stmt.where(ExtractedData.validation_status == validation_status)
    stmt = stmt.order_by(ExtractedData.page_number, ExtractedData.id)
    return (await db.execute(stmt)).scalars().all()


@router.put("/documents/{document_id}/extracted-data/{record_id}", response_model=ExtractedRecord)
async def update_extracted_record(
    document_id: int,
    record_id: int,
    payload: ExtractedRecordUpdate,
    request: Request,
    response: Response,
    sync_excel: bool = Query(False),
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")
    rec = (
        await db.execute(select(ExtractedData).where(ExtractedData.id == record_id, ExtractedData.document_id == document_id))
    ).scalar_one_or_none()
    if not rec:
        raise HTTPException(status_code=404, detail="Extracted record not found.")

    old_val, old_status = rec.value, rec.validation_status
    update_data = payload.model_dump(exclude_unset=True)
    for k, v in update_data.items():
        setattr(rec, k, v)

    if ("value" in update_data or "field_name" in update_data) and rec.structured_json and "structured_json" not in update_data:
        try:
            srow = json.loads(rec.structured_json)
            if isinstance(srow, dict):
                tgt_k = next((k for k in srow if k.lower() == (rec.field_name or "").lower()), None)
                if tgt_k and rec.value is not None:
                    srow[tgt_k] = rec.value
                elif rec.value is not None:
                    # Handle "Col1: Val1 | Col2: Val2" formatted structured record strings
                    raw_val_str = str(rec.value)
                    parsed_pairs = {}
                    for segment in raw_val_str.split(" | "):
                        if ": " in segment:
                            pk, pv = segment.split(": ", 1)
                            matched = next((k for k in srow if k.lower() == pk.strip().lower()), None)
                            if matched:
                                parsed_pairs[matched] = pv.strip()
                    if parsed_pairs:
                        srow.update(parsed_pairs)
                    elif len(srow) == 1:
                        only_k = next(iter(srow))
                        srow[only_k] = raw_val_str
                rec.structured_json = json.dumps(srow, ensure_ascii=False)
        except Exception:
            pass

    if "value" in update_data or "field_name" in update_data or "structured_json" in update_data:
        rec.confidence = 1.0
        if "validation_status" not in update_data:
            rec.validation_status = "approved"
        rec.is_approved = True
    rec.updated_at = datetime.now()

    db.add(ExtractionAuditLog(
        extracted_record_id=rec.id,
        document_id=document_id,
        field_name=rec.field_name,
        old_value=old_val,
        new_value=rec.value,
        old_status=old_status,
        new_status=rec.validation_status,
    ))
    await db.commit()
    await db.refresh(rec)

    if sync_excel and rec.is_approved and rec.validation_status != "rejected":
        active_wb = (
            await db.execute(
                select(ExcelWorkbookConnection).where(
                    ExcelWorkbookConnection.session_id == sid,
                    ExcelWorkbookConnection.is_active.is_(True),
                ).limit(1)
            )
        ).scalar_one_or_none()
        cfg = await _get_or_create_settings(db, sid)
        if active_wb and not cfg.excel_disconnected:
            approved = await _approved_paths_for_session(db, sid)
            one_payload = _build_excel_payload([rec], doc.filename)
            try:
                res = await excel_dispatch(
                    sid,
                    "update_workbook",
                    {
                        "file_path": active_wb.file_path,
                        "worksheet_name": active_wb.default_worksheet,
                        "records": one_payload,
                        "duplicate_handling": "update_existing",
                        "create_missing_columns": bool(active_wb.create_missing_columns),
                        "force_incompatible_columns": True,
                        "approved_paths": approved,
                    },
                    ExcelAutomationEngine.update_workbook_records,
                    file_path_str=active_wb.file_path,
                    worksheet_name=active_wb.default_worksheet,
                    records_to_insert=one_payload,
                    duplicate_handling="update_existing",
                    create_missing_columns=bool(active_wb.create_missing_columns),
                    force_incompatible_columns=True,
                    approved_paths=approved,
                )
                if res.get("verified"):
                    active_wb.last_saved_at = datetime.now()
                    active_wb.total_rows_inserted += int(res.get("rows_added", 0))
                    db.add(ExcelSyncAudit(
                        session_id=sid,
                        document_id=doc.id,
                        workbook_name=res.get("workbook_name", active_wb.workbook_name),
                        file_path=res.get("file_path", active_wb.file_path),
                        worksheet_name=res.get("worksheet_name", active_wb.default_worksheet),
                        engine_used=res.get("engine_used", "openpyxl"),
                        operating_mode="app_edit_sync",
                        rows_inserted=res.get("rows_added", 0),
                        rows_updated=res.get("rows_updated", 0),
                        duplicates_skipped=res.get("duplicates_skipped", 0),
                        columns_added=res.get("columns_added", 0),
                        total_rows_after=res.get("total_rows", 0),
                        inserted_row_numbers_json=json.dumps(res.get("inserted_row_numbers", [])),
                        verified=True,
                        verification_details=res.get("verification_details", ""),
                        status="Synchronized",
                    ))
                    await capture_workbook_snapshot(db, sid, active_wb, approved, commit=False)
                    await db.commit()
            except Exception as sync_err:
                logger.debug(f"Auto app-edit Excel sync note: {sync_err}")

    return rec


@router.post("/documents/{document_id}/extracted-data/approve-batch", response_model=MessageResponse)
async def approve_extracted_records(
    document_id: int, request: Request, response: Response, record_ids: Optional[List[int]] = None, db: AsyncSession = Depends(get_db)
):
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")
    stmt = select(ExtractedData).where(ExtractedData.document_id == document_id)
    if record_ids:
        stmt = stmt.where(ExtractedData.id.in_(record_ids))
    records = (await db.execute(stmt)).scalars().all()
    for r in records:
        r.validation_status = "approved"
        r.is_approved = True
    await db.commit()
    return MessageResponse(message=f"Approved {len(records)} extracted record(s).")


# ═══════════════════════════════════════════════════════════════════════════
# 4. Microsoft Excel Desktop & Local Workbook Integration
# ═══════════════════════════════════════════════════════════════════════════

def _build_excel_payload(records: List[ExtractedData], doc_name: str) -> List[Dict[str, Any]]:
    payload = []
    for r in records:
        srow = None
        if r.structured_json:
            try:
                srow = json.loads(r.structured_json)
            except Exception:
                srow = None
        item: Dict[str, Any] = {
            "id": r.id,
            "category": r.category,
            "field_name": r.field_name,
            "value": r.value,
            "unit": r.unit,
            "confidence": r.confidence,
            "page_number": r.page_number or 1,
            "document_name": doc_name,
            "validation_status": r.validation_status,
        }
        if srow:
            item["structured_row"] = srow
        payload.append(item)
    return payload


async def _upsert_workbook_connection(
    db: AsyncSession, sid: str, info: Dict[str, Any], worksheet_name: Optional[str] = None,
    operating_mode: Optional[str] = None, separate_worksheet_per_doc: Optional[bool] = None,
    duplicate_handling: Optional[str] = None, create_missing_columns: Optional[bool] = None,
) -> ExcelWorkbookConnection:
    all_conns = (
        await db.execute(select(ExcelWorkbookConnection).where(ExcelWorkbookConnection.session_id == sid))
    ).scalars().all()
    for c in all_conns:
        c.is_active = False

    def_tab = worksheet_name or (info["sheets"][0]["sheet_name"] if info["sheets"] else "Sheet1")
    cfg = await _get_or_create_settings(db, sid)
    mode_val = operating_mode or cfg.operating_mode
    sep_val = separate_worksheet_per_doc if separate_worksheet_per_doc is not None else cfg.separate_worksheet_per_doc
    dup_val = duplicate_handling or cfg.duplicate_handling
    col_val = create_missing_columns if create_missing_columns is not None else cfg.create_missing_columns

    existing = (
        await db.execute(
            select(ExcelWorkbookConnection).where(
                ExcelWorkbookConnection.session_id == sid,
                ExcelWorkbookConnection.file_path == info["file_path"],
            )
        )
    ).scalar_one_or_none()
    if existing:
        existing.workbook_name = info["workbook_name"]
        existing.default_worksheet = def_tab
        existing.operating_mode = mode_val
        existing.separate_worksheet_per_doc = bool(sep_val)
        existing.duplicate_handling = dup_val
        existing.create_missing_columns = bool(col_val)
        existing.sheets_json = json.dumps(info["sheets"], default=str)
        existing.is_active = True
        conn = existing
    else:
        conn = ExcelWorkbookConnection(
            session_id=sid,
            workbook_name=info["workbook_name"],
            file_path=info["file_path"],
            default_worksheet=def_tab,
            operating_mode=mode_val,
            separate_worksheet_per_doc=bool(sep_val),
            duplicate_handling=dup_val,
            create_missing_columns=bool(col_val),
            sheets_json=json.dumps(info["sheets"], default=str),
            is_active=True,
        )
        db.add(conn)

    cfg.default_workbook_path = info["file_path"]
    cfg.default_workbook_name = info["workbook_name"]
    cfg.default_worksheet_name = def_tab
    cfg.excel_disconnected = False
    await db.commit()
    await db.refresh(conn)
    return conn


async def _flush_pending_excel_updates(
    db: AsyncSession, sid: str, fallback_file_path: Optional[str] = None, fallback_sheet: Optional[str] = None
) -> Dict[str, Any]:
    """Replays queued PendingExcelUpdate rows safely with duplicate protection once Excel reconnects."""
    pending_rows = (
        await db.execute(
            select(PendingExcelUpdate)
            .where(PendingExcelUpdate.session_id == sid, PendingExcelUpdate.status == "pending")
            .order_by(PendingExcelUpdate.id.asc())
        )
    ).scalars().all()
    if not pending_rows:
        return {"replayed": 0, "succeeded": 0, "failed": 0}

    active_wb = (
        await db.execute(
            select(ExcelWorkbookConnection).where(
                ExcelWorkbookConnection.session_id == sid,
                ExcelWorkbookConnection.is_active.is_(True),
            ).limit(1)
        )
    ).scalar_one_or_none()
    approved = await _approved_paths_for_session(db, sid)
    succeeded = 0
    failed = 0

    for item in pending_rows:
        target_path = fallback_file_path or item.target_file_path or (active_wb.file_path if active_wb else None)
        target_sheet = fallback_sheet or item.worksheet_name or (active_wb.default_worksheet if active_wb else "Sheet1")
        if not target_path:
            continue

        item.attempts += 1
        try:
            records_payload = json.loads(item.payload_json or "[]")
            col_map = json.loads(item.column_mapping_json) if item.column_mapping_json else None
            res = await excel_dispatch(
                sid,
                "update_workbook",
                {
                    "file_path": target_path,
                    "worksheet_name": target_sheet,
                    "records": records_payload,
                    "column_mapping": col_map,
                    "duplicate_handling": item.duplicate_handling or "update_existing",
                    "create_missing_columns": True,
                    "force_incompatible_columns": False,
                    "approved_paths": approved,
                },
                ExcelAutomationEngine.update_workbook_records,
                file_path_str=target_path,
                worksheet_name=target_sheet,
                records_to_insert=records_payload,
                column_mapping=col_map,
                duplicate_handling=item.duplicate_handling or "update_existing",
                create_missing_columns=True,
                force_incompatible_columns=False,
                approved_paths=approved,
            )
            if res.get("status") == "awaiting_approval":
                item.last_error = res.get("error_message")
                failed += 1
                continue

            item.status = "completed"
            item.last_error = None
            item.target_file_path = res.get("file_path", target_path)
            item.worksheet_name = res.get("worksheet_name", target_sheet)
            succeeded += 1

            doc = (await db.execute(select(Document).where(Document.id == item.document_id))).scalar_one_or_none()
            if doc:
                doc.sync_status = "synchronized" if res.get("verified") else "failed"
                doc.sync_error = None if res.get("verified") else res.get("verification_details")
                doc.last_synced_at = datetime.now() if res.get("verified") else None
            if active_wb and Path(active_wb.file_path).resolve() == Path(res["file_path"]).resolve():
                active_wb.last_saved_at = datetime.now()
                active_wb.total_rows_inserted += int(res.get("rows_added", 0))

            db.add(ExcelSyncAudit(
                session_id=sid,
                document_id=item.document_id,
                workbook_name=res["workbook_name"],
                file_path=res["file_path"],
                worksheet_name=res["worksheet_name"],
                engine_used=res.get("engine_used", "openpyxl"),
                operating_mode="pending_retry_replay",
                rows_inserted=res.get("rows_added", 0),
                rows_updated=res.get("rows_updated", 0),
                duplicates_skipped=res.get("duplicates_skipped", 0),
                columns_added=res.get("columns_added", 0),
                total_rows_after=res.get("total_rows", 0),
                inserted_row_numbers_json=json.dumps(res.get("inserted_row_numbers", [])),
                column_mapping_json=json.dumps(res.get("mapping_used", {})),
                backup_path=res.get("backup_created", ""),
                live_excel_updated=bool(res.get("live_excel_updated")),
                verified=bool(res.get("verified")),
                verification_details=res.get("verification_details", ""),
                status="Synchronized" if res.get("verified") else "Failed",
            ))
        except Exception as exc:
            item.last_error = str(exc)
            failed += 1

    await db.commit()
    return {"replayed": len(pending_rows), "succeeded": succeeded, "failed": failed}


@router.get("/excel/environment")
async def get_excel_environment(request: Request, response: Response, refresh: bool = Query(False)):
    """Detects paired Windows Excel Agent or local Microsoft Excel installation and open workbooks."""
    sid = get_session_id(request, response)
    return await _resolve_excel_env(sid, force_refresh=refresh)


@router.get("/excel/browse-fs")
async def browse_excel_filesystem(
    request: Request, response: Response, dir_path: Optional[str] = Query(None)
):
    """Lists permitted folders and .xlsx/.xlsm workbooks (via paired Windows Agent or locally)."""
    sid = get_session_id(request, response)
    try:
        return await excel_dispatch(
            sid,
            "browse_fs",
            {"dir_path": dir_path},
            ExcelAutomationEngine.browse_filesystem,
            dir_path,
        )
    except PermissionError as e:
        raise HTTPException(status_code=403, detail=str(e))
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))


@router.post("/excel/browse-dialog")
async def open_native_excel_browse_dialog(request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    """Opens native Windows file picker dialog, registers explicitly chosen workbook, and inspects it."""
    sid = get_session_id(request, response)
    chosen = None
    if agent_relay.has_online_agent(sid):
        dlg = await agent_relay.call_agent(sid, "browse_dialog", {})
        chosen = (dlg or {}).get("chosen") if dlg else None
    else:
        chosen = await asyncio.to_thread(ExcelAutomationEngine.open_native_file_dialog)

    if not chosen:
        return {"cancelled": True}

    try:
        info = await excel_dispatch(
            sid,
            "inspect",
            {"file_path": chosen, "approved_paths": [chosen]},
            ExcelAutomationEngine.inspect_workbook,
            chosen,
            [chosen],
        )
        conn = await _upsert_workbook_connection(db, sid, info)
        await capture_workbook_snapshot(db, sid, conn, [chosen], commit=False)
        replayed = await _flush_pending_excel_updates(db, sid, conn.file_path, conn.default_worksheet)
        info["cancelled"] = False
        info["connection_id"] = conn.id
        info["active_worksheet"] = conn.default_worksheet
        info["pending_replayed"] = replayed
        return info
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))


@router.post("/excel/connect")
async def connect_excel_workbook(
    req: ExcelConnectRequest, request: Request, response: Response, db: AsyncSession = Depends(get_db)
):
    sid = get_session_id(request, response)
    approved = await _approved_paths_for_session(db, sid)
    try:
        info = await excel_dispatch(
            sid,
            "inspect",
            {"file_path": req.file_path, "approved_paths": approved},
            ExcelAutomationEngine.inspect_workbook,
            req.file_path,
            approved,
        )
        conn = await _upsert_workbook_connection(
            db, sid, info,
            worksheet_name=req.worksheet_name,
            operating_mode=req.operating_mode,
            separate_worksheet_per_doc=req.separate_worksheet_per_doc,
            duplicate_handling=req.duplicate_handling,
            create_missing_columns=req.create_missing_columns,
        )
        approved_now = list(set(approved + [conn.file_path]))
        await capture_workbook_snapshot(db, sid, conn, approved_now, commit=False)
        replayed = await _flush_pending_excel_updates(db, sid, conn.file_path, conn.default_worksheet)
        info["connection_id"] = conn.id
        info["active_worksheet"] = conn.default_worksheet
        info["pending_replayed"] = replayed
        return info
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except PermissionError as e:
        raise HTTPException(status_code=403, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))


@router.post("/excel/auto-connect")
async def auto_connect_excel_workbook(
    req: Optional[ExcelAutoConnectRequest] = None,
    request: Request = None,
    response: Response = None,
    db: AsyncSession = Depends(get_db),
):
    """Auto-connects any open Microsoft Excel workbook or provisions ExcelFlow_Auto_Output.xlsx."""
    sid = get_session_id(request, response)
    open_in_desktop = bool(req.open_in_desktop) if req else False
    approved = await _approved_paths_for_session(db, sid)

    env = await excel_dispatch(
        sid,
        "detect_excel",
        {"refresh": True},
        ExcelAutomationEngine.detect_excel_installation,
        True,
    )
    open_books = env.get("open_workbooks") or []
    target_sheet = None
    if open_books and open_books[0].get("file_path"):
        target_path = open_books[0]["file_path"]
        target_sheet = open_books[0].get("active_sheet")
    else:
        target_path = str(get_session_auto_workbook_path(sid))

    approved_all = list(set(approved + [target_path]))
    try:
        try:
            info = await excel_dispatch(
                sid,
                "inspect",
                {"file_path": target_path, "approved_paths": approved_all},
                ExcelAutomationEngine.inspect_workbook,
                target_path,
                approved_all,
            )
        except (FileNotFoundError, zipfile.BadZipFile) as wb_err:
            if isinstance(wb_err, zipfile.BadZipFile):
                try:
                    Path(target_path).unlink(missing_ok=True)
                except Exception:
                    pass
            info = await excel_dispatch(
                sid,
                "create_workbook",
                {
                    "file_path": target_path,
                    "worksheet_name": target_sheet or "Extracted_Data",
                    "headers": None,
                    "approved_paths": approved_all,
                },
                ExcelAutomationEngine.create_new_workbook,
                target_path,
                target_sheet or "Extracted_Data",
                None,
                approved_all,
            )

        conn = await _upsert_workbook_connection(
            db, sid, info, worksheet_name=target_sheet, operating_mode="auto"
        )
        await capture_workbook_snapshot(db, sid, conn, approved_all, commit=False)
        replayed = await _flush_pending_excel_updates(db, sid, conn.file_path, conn.default_worksheet)

        opened_in_desktop = False
        if open_in_desktop:
            try:
                await excel_dispatch(
                    sid,
                    "open_desktop",
                    {"file_path": conn.file_path, "approved_paths": approved_all},
                    ExcelAutomationEngine.open_workbook_in_desktop_excel,
                    conn.file_path,
                    approved_all,
                )
                opened_in_desktop = True
            except Exception as exc:
                logger.debug(f"Auto-connect open desktop note: {exc}")

        info["connection_id"] = conn.id
        info["active_worksheet"] = conn.default_worksheet
        info["pending_replayed"] = replayed
        info["opened_in_desktop"] = opened_in_desktop
        info["auto_connected"] = True
        return info
    except PermissionError as e:
        raise HTTPException(status_code=403, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))


@router.post("/excel/create-workbook")
async def create_excel_workbook(
    req: ExcelCreateWorkbookRequest, request: Request, response: Response, db: AsyncSession = Depends(get_db)
):
    sid = get_session_id(request, response)
    approved = await _approved_paths_for_session(db, sid)
    try:
        info = await excel_dispatch(
            sid,
            "create_workbook",
            {
                "file_path": req.file_path,
                "worksheet_name": req.worksheet_name,
                "headers": req.headers,
                "approved_paths": approved,
            },
            ExcelAutomationEngine.create_new_workbook,
            req.file_path, req.worksheet_name, req.headers, approved,
        )
        conn = await _upsert_workbook_connection(
            db, sid, info, worksheet_name=req.worksheet_name, operating_mode=req.operating_mode
        )
        approved_now = list(set(approved + [conn.file_path]))
        await capture_workbook_snapshot(db, sid, conn, approved_now, commit=False)
        replayed = await _flush_pending_excel_updates(db, sid, conn.file_path, conn.default_worksheet)
        info["connection_id"] = conn.id
        info["active_worksheet"] = conn.default_worksheet
        info["pending_replayed"] = replayed
        return info
    except PermissionError as e:
        raise HTTPException(status_code=403, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))


@router.post("/excel/create-worksheet")
async def create_excel_worksheet(
    req: ExcelCreateWorksheetRequest, request: Request, response: Response, db: AsyncSession = Depends(get_db)
):
    sid = get_session_id(request, response)
    approved = await _approved_paths_for_session(db, sid)
    try:
        info = await excel_dispatch(
            sid,
            "create_worksheet",
            {
                "file_path": req.file_path,
                "worksheet_name": req.worksheet_name,
                "headers": req.headers,
                "approved_paths": approved,
            },
            ExcelAutomationEngine.create_worksheet, req.file_path, req.worksheet_name, req.headers, approved,
        )
        conn = await _upsert_workbook_connection(db, sid, info, worksheet_name=req.worksheet_name)
        await capture_workbook_snapshot(db, sid, conn, list(set(approved + [conn.file_path])), commit=True)
        info["connection_id"] = conn.id
        info["active_worksheet"] = conn.default_worksheet
        return info
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except PermissionError as e:
        msg = str(e)
        raise HTTPException(status_code=423 if ("locked" in msg.lower() or "errno 13" in msg.lower()) else 403, detail=msg)
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))


@router.post("/excel/open-desktop")
async def open_workbook_in_excel_desktop(
    req: ExcelConnectRequest, request: Request, response: Response, db: AsyncSession = Depends(get_db)
):
    sid = get_session_id(request, response)
    approved = await _approved_paths_for_session(db, sid)
    try:
        return await excel_dispatch(
            sid,
            "open_desktop",
            {"file_path": req.file_path, "approved_paths": approved},
            ExcelAutomationEngine.open_workbook_in_desktop_excel,
            req.file_path,
            approved,
        )
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except PermissionError as e:
        raise HTTPException(status_code=403, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@router.get("/excel/workbooks", response_model=List[ExcelWorkbookConnectionItem])
async def list_connected_workbooks(request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    conns = (
        await db.execute(
            select(ExcelWorkbookConnection)
            .where(ExcelWorkbookConnection.session_id == sid)
            .order_by(ExcelWorkbookConnection.created_at.desc())
        )
    ).scalars().all()
    dirty = False
    approved = [c.file_path for c in conns]
    for conn in conns:
        if conn.file_path and not agent_relay.has_online_agent(sid) and Path(conn.file_path).exists():
            try:
                info = await asyncio.to_thread(ExcelAutomationEngine.inspect_workbook, conn.file_path, approved)
                fresh_json = json.dumps(info.get("sheets", []), default=str)
                if fresh_json != conn.sheets_json:
                    conn.sheets_json = fresh_json
                    dirty = True
            except Exception:
                pass
    if dirty:
        await db.commit()
    return conns


@router.delete("/excel/workbooks/{workbook_id}", response_model=MessageResponse)
async def delete_workbook_connection(
    workbook_id: int, request: Request, response: Response, db: AsyncSession = Depends(get_db)
):
    sid = get_session_id(request, response)
    wb_conn = (
        await db.execute(
            select(ExcelWorkbookConnection).where(
                ExcelWorkbookConnection.id == workbook_id,
                ExcelWorkbookConnection.session_id == sid,
            )
        )
    ).scalar_one_or_none()
    if not wb_conn:
        raise HTTPException(status_code=404, detail="Workbook connection not found.")
    await db.delete(wb_conn)
    await db.commit()
    return MessageResponse(message="Disconnected workbook.")


@router.post("/excel/suggest-mapping")
async def suggest_excel_mapping(
    req: ExcelSuggestMappingRequest, request: Request, response: Response, db: AsyncSession = Depends(get_db)
):
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == req.document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    records = (
        await db.execute(
            select(ExtractedData).where(ExtractedData.document_id == req.document_id, ExtractedData.validation_status != "rejected")
        )
    ).scalars().all()
    if not records:
        raise HTTPException(status_code=400, detail="No extracted records available.")

    payload = _build_excel_payload(records, doc.filename)
    struct_only = [p for p in payload if "structured_row" in p]
    sample = struct_only if struct_only else payload

    active_wb = (
        await db.execute(
            select(ExcelWorkbookConnection).where(
                ExcelWorkbookConnection.session_id == sid,
                ExcelWorkbookConnection.is_active.is_(True),
            ).limit(1)
        )
    ).scalar_one_or_none()
    file_path = req.file_path or (active_wb.file_path if active_wb else None)
    tab = req.worksheet_name or (active_wb.default_worksheet if active_wb else "Sheet1")

    target_headers: Optional[List[str]] = None
    wb_name = active_wb.workbook_name if active_wb else "New Excel Schema"
    if file_path:
        approved = await _approved_paths_for_session(db, sid)
        try:
            wb_info = await excel_dispatch(
                sid,
                "inspect",
                {"file_path": file_path, "approved_paths": approved},
                ExcelAutomationEngine.inspect_workbook,
                file_path,
                approved,
            )
            wb_name = wb_info["workbook_name"]
            s_meta = next((s for s in wb_info["sheets"] if s["sheet_name"] == tab), None)
            if s_meta and s_meta.get("headers"):
                target_headers = s_meta["headers"]
        except PermissionError as e:
            raise HTTPException(status_code=403, detail=str(e))
        except FileNotFoundError:
            pass

    suggestion = ExcelAutomationEngine.suggest_column_mapping(sample, target_headers)
    suggestion.update({
        "workbook_name": wb_name,
        "file_path": file_path,
        "worksheet_name": tab,
        "total_candidate_records": len(sample),
    })
    return suggestion


@router.post("/excel/update")
async def update_excel_workbook(
    req: ExcelUpdateRequest, request: Request, response: Response, db: AsyncSession = Depends(get_db)
):
    sid = get_session_id(request, response)
    doc = (await db.execute(select(Document).where(Document.id == req.document_id, Document.session_id == sid))).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    active_wb = (
        await db.execute(
            select(ExcelWorkbookConnection).where(
                ExcelWorkbookConnection.session_id == sid,
                ExcelWorkbookConnection.is_active.is_(True),
            ).limit(1)
        )
    ).scalar_one_or_none()
    online_conn = (
        await db.execute(
            select(MicrosoftOAuthConnection).where(
                MicrosoftOAuthConnection.session_id == sid,
                MicrosoftOAuthConnection.is_connected.is_(True),
            ).limit(1)
        )
    ).scalar_one_or_none()
    cfg = await _get_or_create_settings(db, sid)

    dest_path = req.file_path or (active_wb.file_path if active_wb else cfg.default_workbook_path)
    has_online_wb = bool(online_conn and online_conn.selected_item_id)
    if not dest_path and not has_online_wb:
        raise HTTPException(status_code=400, detail="No Microsoft Excel workbook selected.")

    sep_mode = req.separate_worksheet_per_doc if req.separate_worksheet_per_doc is not None else cfg.separate_worksheet_per_doc
    tab = (
        ExcelAutomationEngine.make_document_worksheet_name(doc.filename, doc.id)
        if sep_mode
        else (
            req.worksheet_name
            or (active_wb.default_worksheet if active_wb else None)
            or (online_conn.selected_worksheet_name if has_online_wb else None)
            or cfg.default_worksheet_name
            or "Sheet1"
        )
    )
    dup_mode = req.duplicate_handling or cfg.duplicate_handling or "update_existing"

    stmt = select(ExtractedData).where(ExtractedData.document_id == req.document_id)
    if req.record_ids:
        stmt = stmt.where(ExtractedData.id.in_(req.record_ids))
    records = (await db.execute(stmt)).scalars().all()
    if not records:
        raise HTTPException(status_code=400, detail="No extracted records found for this document.")

    if req.include_unapproved or req.record_ids:
        filtered = [r for r in records if r.validation_status != "rejected"]
    else:
        filtered = [r for r in records if r.is_approved and r.validation_status != "rejected"]
    if not filtered:
        raise HTTPException(status_code=400, detail="Extracted records are flagged for review; approve them first.")

    if not dest_path and has_online_wb:
        from app.services.sync_manager import UnifiedSyncManager

        doc.sync_status = "writing_to_excel"
        doc.sync_error = None
        await db.commit()
        await ws_manager.broadcast_stage_event(doc.id, "live_excel_update", "running", f"Synchronizing to Microsoft Excel Online '{tab}'")
        online_sync = await UnifiedSyncManager().sync_document(
            db,
            document_id=doc.id,
            session_id=sid,
            destinations=["online"],
            target_worksheet=tab,
            force=True,
        )
        online_dest = (online_sync.get("destinations") or {}).get("online") or {}
        verified = bool(online_dest.get("status") == "SYNCED" and online_dest.get("verified"))
        doc.sync_status = "synchronized" if verified else "failed"
        doc.sync_error = None if verified else (online_dest.get("error") or "Microsoft Excel Online sync failed.")
        doc.last_synced_at = datetime.now() if verified else None
        await db.commit()
        online_result = {
            "verified": verified,
            "status": "Synchronized" if verified else "Failed",
            "workbook_name": online_conn.selected_workbook_name,
            "file_path": online_conn.selected_workbook_url or online_conn.selected_workbook_name,
            "worksheet_name": online_dest.get("target_worksheet") or tab,
            "engine_used": "microsoft_graph_excel_online",
            "rows_added": int(online_dest.get("rows_synced") or 0),
            "rows_updated": int(online_dest.get("rows_updated") or 0),
            "duplicates_skipped": int(online_dest.get("duplicates_skipped") or 0),
            "verification_details": online_dest.get("verification_details") or online_dest.get("error") or "",
        }
        await ws_manager.broadcast_stage_event(
            doc.id,
            "save_and_verify",
            "completed" if verified else "failed",
            online_result["verification_details"] or ("Verified" if verified else "Failed"),
            online_result,
        )
        if not verified:
            raise HTTPException(status_code=502, detail=doc.sync_error)
        return online_result

    payload = _build_excel_payload(filtered, doc.filename)
    struct_only = [p for p in payload if "structured_row" in p]
    to_write = struct_only if struct_only else payload
    approved = await _approved_paths_for_session(db, sid)

    if dest_path and Path(dest_path).name == "ExcelFlow_Auto_Output.xlsx" and not Path(dest_path).exists() and not agent_relay.has_online_agent(sid):
        dest_path = str(get_session_auto_workbook_path(sid))
        if dest_path not in approved:
            approved.append(dest_path)
        await excel_dispatch(
            sid,
            "create_workbook",
            {"file_path": dest_path, "worksheet_name": tab, "headers": None, "approved_paths": approved},
            ExcelAutomationEngine.create_new_workbook,
            dest_path,
            tab,
            None,
            approved,
        )
        if active_wb is not None:
            active_wb.file_path = dest_path
        cfg.default_workbook_path = dest_path

    doc.sync_status = "writing_to_excel"
    doc.sync_error = None
    await db.commit()
    await ws_manager.broadcast_stage_event(doc.id, "live_excel_update", "running", f"Updating Excel '{tab}'")

    try:
        result = await excel_dispatch(
            sid,
            "update_workbook",
            {
                "file_path": dest_path,
                "worksheet_name": tab,
                "records": to_write,
                "column_mapping": req.column_mapping,
                "duplicate_handling": dup_mode,
                "create_missing_columns": req.create_missing_columns,
                "force_incompatible_columns": req.force_incompatible_columns,
                "approved_paths": approved,
            },
            ExcelAutomationEngine.update_workbook_records,
            file_path_str=dest_path,
            worksheet_name=tab,
            records_to_insert=to_write,
            column_mapping=req.column_mapping,
            duplicate_handling=dup_mode,
            create_missing_columns=req.create_missing_columns,
            force_incompatible_columns=req.force_incompatible_columns,
            approved_paths=approved,
        )

        if result.get("status") == "awaiting_approval":
            doc.sync_status = "awaiting_approval"
            doc.sync_error = result.get("error_message")
            await db.commit()
            return result

        doc.sync_status = "synchronized" if result.get("verified") else "failed"
        doc.last_synced_at = datetime.now() if result.get("verified") else None
        res_fp = str(result.get("file_path") or "").replace("\\", "/").strip().lower()
        wb_fp = str(active_wb.file_path if active_wb else "").replace("\\", "/").strip().lower()
        if active_wb and (wb_fp == res_fp or (wb_fp and res_fp and wb_fp.rsplit("/", 1)[-1] == res_fp.rsplit("/", 1)[-1])):
            active_wb.last_saved_at = datetime.now()
            active_wb.total_rows_inserted += int(result.get("rows_added", 0))
            active_wb.column_mappings_json = json.dumps(result.get("mapping_used", {}))
            await capture_workbook_snapshot(db, sid, active_wb, approved, commit=False)

        db.add(ExcelSyncAudit(
            session_id=sid,
            document_id=doc.id,
            workbook_name=result["workbook_name"],
            file_path=result["file_path"],
            worksheet_name=result["worksheet_name"],
            engine_used=result.get("engine_used", "openpyxl"),
            operating_mode="manual_sync",
            rows_inserted=result.get("rows_added", 0),
            rows_updated=result.get("rows_updated", 0),
            duplicates_skipped=result.get("duplicates_skipped", 0),
            columns_added=result.get("columns_added", 0),
            total_rows_after=result.get("total_rows", 0),
            inserted_row_numbers_json=json.dumps(result.get("inserted_row_numbers", [])),
            column_mapping_json=json.dumps(result.get("mapping_used", {})),
            backup_path=result.get("backup_created", ""),
            live_excel_updated=bool(result.get("live_excel_updated")),
            verified=bool(result.get("verified")),
            verification_details=result.get("verification_details", ""),
            status=result.get("status", "Synchronized"),
        ))
        await db.commit()
        await ws_manager.broadcast_stage_event(doc.id, "save_and_verify", "completed", result.get("verification_details", "Verified"), result)
        return result
    except FileNotFoundError as e:
        doc.sync_status = "failed"
        doc.sync_error = str(e)
        await db.commit()
        raise HTTPException(status_code=404, detail=str(e))
    except PermissionError as e:
        doc.sync_status = "failed"
        doc.sync_error = str(e)
        await db.commit()
        msg = str(e)
        code = 423 if ("locked" in msg.lower() or "errno 13" in msg.lower() or "permission denied" in msg.lower()) else 403
        raise HTTPException(status_code=code, detail=msg)
    except Exception as e:
        doc.sync_status = "failed"
        doc.sync_error = str(e)
        await db.commit()
        raise HTTPException(status_code=500, detail=str(e))


@router.post("/excel/disconnect", response_model=MessageResponse)
async def disconnect_active_excel(request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    """Disconnects active workbook target cleanly; preserves history and enables pending queue retries."""
    sid = get_session_id(request, response)
    all_conns = (
        await db.execute(select(ExcelWorkbookConnection).where(ExcelWorkbookConnection.session_id == sid))
    ).scalars().all()
    for c in all_conns:
        c.is_active = False
    cfg = await _get_or_create_settings(db, sid)
    cfg.excel_disconnected = True
    cfg.default_workbook_path = None
    cfg.default_workbook_name = None
    await db.commit()
    ExcelAutomationEngine.invalidate_env_cache()
    return MessageResponse(message="Disconnected Microsoft Excel target. Pending updates will queue safely until reconnected.")


@router.get("/excel/pending")
async def list_pending_excel_updates(request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    rows = (
        await db.execute(
            select(PendingExcelUpdate)
            .where(PendingExcelUpdate.session_id == sid, PendingExcelUpdate.status == "pending")
            .order_by(PendingExcelUpdate.created_at.desc())
        )
    ).scalars().all()
    return [
        {
            "id": r.id,
            "document_id": r.document_id,
            "target_file_path": r.target_file_path,
            "worksheet_name": r.worksheet_name,
            "duplicate_handling": r.duplicate_handling,
            "attempts": r.attempts,
            "last_error": r.last_error,
            "created_at": r.created_at.isoformat(),
        }
        for r in rows
    ]


@router.post("/excel/retry-pending")
async def retry_pending_excel_updates(request: Request, response: Response, db: AsyncSession = Depends(get_db)):
    sid = get_session_id(request, response)
    return await _flush_pending_excel_updates(db, sid)


@router.get("/excel/audits", response_model=List[ExcelSyncAuditItem])
async def list_excel_sync_audits(
    request: Request, response: Response, limit: int = Query(50, le=200), db: AsyncSession = Depends(get_db)
):
    sid = get_session_id(request, response)
    return (
        await db.execute(
            select(ExcelSyncAudit).where(ExcelSyncAudit.session_id == sid).order_by(ExcelSyncAudit.created_at.desc()).limit(limit)
        )
    ).scalars().all()


@router.get("/excel/download")
async def download_active_excel_workbook(
    request: Request, response: Response, file_path: Optional[str] = Query(None), db: AsyncSession = Depends(get_db)
):
    """Downloads the active (or approved) local Microsoft Excel workbook."""
    sid = get_session_id(request, response)
    approved = await _approved_paths_for_session(db, sid)
    target = file_path
    if not target:
        active_wb = (
            await db.execute(
                select(ExcelWorkbookConnection).where(
                    ExcelWorkbookConnection.session_id == sid,
                    ExcelWorkbookConnection.is_active.is_(True),
                ).limit(1)
            )
        ).scalar_one_or_none()
        if active_wb:
            target = active_wb.file_path
    if not target:
        raise HTTPException(status_code=404, detail="No Excel workbook connected yet.")

    if agent_relay.has_online_agent(sid):
        try:
            dl = await agent_relay.call_agent(
                sid,
                "download_bytes",
                {"file_path": target, "approved_paths": approved},
            )
            if dl and dl.get("content_b64"):
                raw_bytes = base64.b64decode(dl["content_b64"])
                fname = dl.get("filename") or target.replace("\\", "/").rsplit("/", 1)[-1] or "workbook.xlsx"
                return StreamingResponse(
                    io.BytesIO(raw_bytes),
                    media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    headers={"Content-Disposition": f'attachment; filename="{fname}"'},
                )
        except PermissionError as e:
            raise HTTPException(status_code=403, detail=str(e))
        except FileNotFoundError as e:
            raise HTTPException(status_code=404, detail=str(e))
        except Exception as e:
            raise HTTPException(status_code=502, detail=f"Agent download failed: {e}")

    from app.core.config import resolve_local_workbook_path
    try:
        resolved = resolve_local_workbook_path(target, explicitly_approved_paths=approved)
    except PermissionError as e:
        raise HTTPException(status_code=403, detail=str(e))
    if not resolved.exists():
        raise HTTPException(status_code=404, detail="Workbook file not found on disk.")

    return FileResponse(
        path=str(resolved),
        filename=resolved.name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


async def _load_document_export_bundle(
    db: AsyncSession, sid: str, document_id: int, record_ids: Optional[List[int]] = None
):
    doc = (
        await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))
    ).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")
    stmt = select(ExtractedData).where(
        ExtractedData.document_id == document_id, ExtractedData.validation_status != "rejected"
    )
    if record_ids:
        stmt = stmt.where(ExtractedData.id.in_(record_ids))
    records = (await db.execute(stmt.order_by(ExtractedData.page_number, ExtractedData.id))).scalars().all()
    tables = (
        await db.execute(
            select(ExtractedTable)
            .where(ExtractedTable.document_id == document_id)
            .order_by(ExtractedTable.page_number, ExtractedTable.table_index)
        )
    ).scalars().all()
    payload = _build_excel_payload(records, doc.filename)
    table_dicts = [
        {
            "page_number": t.page_number,
            "headers": json.loads(t.headers_json or "[]"),
            "rows": json.loads(t.rows_json or "[]"),
        }
        for t in tables
    ]
    return doc, table_dicts, payload


@router.get("/excel/preview")
async def preview_connected_excel(
    request: Request,
    response: Response,
    file_path: Optional[str] = Query(None),
    worksheet_name: Optional[str] = Query(None),
    limit: int = Query(500, le=5000),
    db: AsyncSession = Depends(get_db),
):
    """Returns full worksheet grid rows, columns, and sheet list for interactive Excel Preview."""
    sid = get_session_id(request, response)
    approved = await _approved_paths_for_session(db, sid)
    target = file_path
    tab = worksheet_name
    if not target:
        active_wb = (
            await db.execute(
                select(ExcelWorkbookConnection).where(
                    ExcelWorkbookConnection.session_id == sid,
                    ExcelWorkbookConnection.is_active.is_(True),
                ).limit(1)
            )
        ).scalar_one_or_none()
        if active_wb:
            target = active_wb.file_path
            tab = tab or active_wb.default_worksheet
    if not target:
        raise HTTPException(status_code=404, detail="No Excel workbook connected yet.")

    try:
        return await excel_dispatch(
            sid,
            "read_grid",
            {"file_path": target, "worksheet_name": tab, "limit": limit, "approved_paths": approved},
            ExcelAutomationEngine.read_worksheet_grid,
            target,
            tab,
            limit,
            approved,
        )
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except PermissionError as e:
        raise HTTPException(status_code=403, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))


@router.get("/excel/export-csv")
async def export_connected_excel_to_csv(
    request: Request,
    response: Response,
    file_path: Optional[str] = Query(None),
    worksheet_name: Optional[str] = Query(None),
    db: AsyncSession = Depends(get_db),
):
    """Exports the active Excel worksheet as UTF-8 CSV."""
    grid = await preview_connected_excel(request, response, file_path=file_path, worksheet_name=worksheet_name, limit=5000, db=db)
    headers = grid.get("headers") or []
    rows = grid.get("rows") or []
    import csv
    buf = io.StringIO()
    writer = csv.writer(buf, quoting=csv.QUOTE_MINIMAL)
    if headers:
        writer.writerow(headers)
    writer.writerows(rows)
    csv_bytes = buf.getvalue().encode("utf-8-sig")
    stem = Path(grid.get("workbook_name") or "ExcelFlow_Workbook").stem
    tab_slug = re.sub(r"[^A-Za-z0-9_-]+", "_", grid.get("active_sheet") or "Sheet1")
    return StreamingResponse(
        io.BytesIO(csv_bytes),
        media_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": f'attachment; filename="{stem}_{tab_slug}.csv"'},
    )


@router.post("/excel/update-bytes")
async def update_uploaded_workbook_bytes(
    request: Request,
    response: Response,
    workbook_file: UploadFile = File(...),
    document_id: Optional[int] = Form(None),
    document_ids: Optional[str] = Form(None),
    record_ids: Optional[str] = Form(None),
    worksheet_name: str = Form("Extracted_Data"),
    duplicate_handling: str = Form("update_existing"),
    db: AsyncSession = Depends(get_db),
):
    """Updates user-selected browser File System Access workbook bytes preserving sheets & formatting."""
    sid = get_session_id(request, response)
    doc_id_list = _parse_id_csv(document_ids) or ([document_id] if document_id else [])
    rec_id_list = _parse_id_csv(record_ids)

    stmt = (
        select(ExtractedData, Document.filename)
        .join(Document, ExtractedData.document_id == Document.id)
        .where(Document.session_id == sid, ExtractedData.validation_status != "rejected")
    )
    if doc_id_list:
        stmt = stmt.where(Document.id.in_(doc_id_list))
    if rec_id_list:
        stmt = stmt.where(ExtractedData.id.in_(rec_id_list))
    rows = (await db.execute(stmt.order_by(Document.id, ExtractedData.page_number, ExtractedData.id))).all()
    if not rows:
        raise HTTPException(status_code=400, detail="No extracted records available to write into workbook.")

    payload: List[Dict[str, Any]] = []
    for rec, fname in rows:
        payload.extend(_build_excel_payload([rec], fname))
    struct_only = [p for p in payload if "structured_row" in p]
    to_write = struct_only if struct_only else payload

    raw_bytes = await workbook_file.read()
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="Uploaded workbook buffer is empty.")
    updated_bytes, stats = await asyncio.to_thread(
        ExcelAutomationEngine.update_workbook_bytes,
        raw_bytes,
        workbook_file.filename or "Workbook.xlsx",
        worksheet_name,
        to_write,
        duplicate_handling,
        True,
    )
    if doc_id_list:
        wb_display_name = Path(workbook_file.filename or "Workbook.xlsx").name
        db.add(ExcelSyncAudit(
            session_id=sid,
            document_id=doc_id_list[0],
            workbook_name=wb_display_name,
            file_path=f"browser-authorized://{wb_display_name}",
            worksheet_name=stats.get("worksheet_name", worksheet_name),
            engine_used="browser_fsapi",
            operating_mode="browser_file_sync",
            rows_inserted=stats.get("rows_added", 0),
            rows_updated=stats.get("rows_updated", 0),
            duplicates_skipped=stats.get("duplicates_skipped", 0),
            columns_added=stats.get("columns_added", 0),
            total_rows_after=stats.get("total_rows", 0),
            inserted_row_numbers_json=json.dumps(stats.get("inserted_row_numbers", [])),
            column_mapping_json=json.dumps(stats.get("mapping_used", {})),
            live_excel_updated=False,
            verified=bool(stats.get("verified", True)),
            verification_details=stats.get("verification_details", "Updated browser-authorized workbook cleanly."),
            status="Synchronized" if stats.get("verified", True) else "Failed",
        ))
        await db.commit()
    summary_header = json.dumps({
        "rows_added": stats.get("rows_added", 0),
        "rows_updated": stats.get("rows_updated", 0),
        "duplicates_skipped": stats.get("duplicates_skipped", 0),
        "worksheet": stats.get("worksheet_name", worksheet_name),
    })
    return StreamingResponse(
        io.BytesIO(updated_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f'attachment; filename="{workbook_file.filename or "Workbook.xlsx"}"',
            "X-ExcelFlow-Sync-Stats": summary_header,
        },
    )


@router.get("/documents/{document_id}/export-excel")
async def export_document_to_excel(
    document_id: int,
    request: Request,
    response: Response,
    record_ids: Optional[str] = Query(None),
    db: AsyncSession = Depends(get_db),
):
    """Exports any processed document (or selected record IDs) directly as a formatted .xlsx file."""
    sid = get_session_id(request, response)
    sel_ids = _parse_id_csv(record_ids)
    doc, table_dicts, payload = await _load_document_export_bundle(db, sid, document_id, sel_ids)
    xlsx_bytes = await asyncio.to_thread(
        ExcelAutomationEngine.export_records_to_xlsx_bytes,
        doc.filename,
        [] if sel_ids else table_dicts,
        payload,
    )
    safe_stem = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(doc.filename).stem).strip("_") or "document"
    return StreamingResponse(
        io.BytesIO(xlsx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{safe_stem}_extracted.xlsx"'},
    )


@router.get("/documents/{document_id}/export-csv")
async def export_document_to_csv(
    document_id: int,
    request: Request,
    response: Response,
    record_ids: Optional[str] = Query(None),
    db: AsyncSession = Depends(get_db),
):
    """Exports any processed document (or selected record IDs) as a UTF-8 CSV file."""
    sid = get_session_id(request, response)
    sel_ids = _parse_id_csv(record_ids)
    doc, _, payload = await _load_document_export_bundle(db, sid, document_id, sel_ids)
    csv_bytes = await asyncio.to_thread(ExcelAutomationEngine.export_records_to_csv_bytes, payload)
    safe_stem = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(doc.filename).stem).strip("_") or "document"
    return StreamingResponse(
        io.BytesIO(csv_bytes),
        media_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": f'attachment; filename="{safe_stem}_extracted.csv"'},
    )
