"""
REST Endpoints for:
  - Phase 5 Railway Signal Computer Vision & Human Verification
  - Phase 8 Microsoft Graph Excel Online OAuth & OneDrive Workbook APIs
  - Phase 9 Unified Dual-Destination Sync Manager & Retry APIs
"""

import json
import logging
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional
from urllib.parse import quote

from fastapi import APIRouter, Depends, HTTPException, Query, Request, Response
from fastapi.responses import HTMLResponse, RedirectResponse
from pydantic import BaseModel
from sqlalchemy import select
from sqlalchemy.ext.asyncio import AsyncSession

from app.core.config import get_settings
from app.core.database import get_db
from app.core.security import get_session_id
from app.models.database_models import (
    Document,
    ExtractedData,
    ExtractionAuditLog,
    MicrosoftOAuthConnection,
    RailwaySignalRecord,
)
from app.services.excel_online_service import (
    ExcelOnlineAPIError,
    ExcelOnlineAuthError,
    ExcelOnlineNotConfiguredError,
    ExcelOnlineService,
)
from app.services.railway_signal_analyzer import RailwaySignalAnalyzer, SAFETY_NOTICE
from app.services.sync_manager import UnifiedSyncManager

logger = logging.getLogger(__name__)
online_signals_router = APIRouter(prefix="/api", tags=["Railway Signals & Excel Online"])


class SignalVerifyRequest(BaseModel):
    signal_id: Optional[str] = None
    signal_type: Optional[str] = None
    visible_light_color: Optional[str] = None
    illumination_status: Optional[str] = None
    light_position: Optional[str] = None
    number_of_visible_aspects: Optional[int] = None
    verification_status: str = "VERIFIED"  # VERIFIED | REJECTED | REVIEW_REQUIRED
    analysis_notes: Optional[str] = None


class OnlineCreateWorkbookRequest(BaseModel):
    filename: str = "ExcelFlow_Online_Output.xlsx"
    worksheet_name: str = "Extracted_Data"


class OnlineSelectWorkbookRequest(BaseModel):
    item_id: str
    drive_id: Optional[str] = None
    workbook_name: str
    worksheet_name: str = "Extracted_Data"


class OnlineCreateWorksheetRequest(BaseModel):
    item_id: Optional[str] = None
    worksheet_name: str


class SyncTriggerRequest(BaseModel):
    document_id: int
    destinations: Optional[List[str]] = None  # ["desktop", "online"]
    target_worksheet: Optional[str] = None
    force: bool = False


class SyncRetryRequest(BaseModel):
    document_id: int
    destinations: Optional[List[str]] = None


def _serialize_signal_row(row: RailwaySignalRecord) -> Dict[str, Any]:
    try:
        colors = json.loads(row.visible_light_color_json or "[]")
    except Exception:
        colors = []
    try:
        positions = json.loads(row.light_positions_json or "[]")
    except Exception:
        positions = []
    try:
        ext_texts = json.loads(row.extracted_text_json or "[]")
    except Exception:
        ext_texts = []
    try:
        bboxes = json.loads(row.bbox_json or "[]")
    except Exception:
        bboxes = []

    return {
        "id": row.id,
        "document_id": row.document_id,
        "image_filename": row.image_filename,
        "signal_id": row.signal_id,
        "signal_type": row.signal_type,
        "signal_head_number": row.signal_head_number,
        "visible_light_color": colors[0] if colors else "UNKNOWN",
        "visible_light_colors": colors,
        "illumination_status": row.illumination_status,
        "light_position": positions[0] if positions else "UNKNOWN",
        "light_positions": positions,
        "number_of_visible_aspects": row.visible_aspect_count,
        "extracted_text": ext_texts[0] if ext_texts else "",
        "confidence_score": row.confidence_score,
        "verification_status": row.verification_status,
        "image_reference": row.image_reference,
        "lenses": bboxes,
        "analysis_notes": row.analysis_notes,
        "safety_notice": SAFETY_NOTICE,
        "extraction_timestamp": row.extraction_timestamp,
        "updated_at": row.updated_at.isoformat() if row.updated_at else None,
    }


# ═══════════════════════════════════════════════════════════════════════════
# Phase 5: Railway Signal Inspection & Human Verification
# ═══════════════════════════════════════════════════════════════════════════

@online_signals_router.get("/documents/{document_id}/signals")
async def get_document_signals(
    document_id: int,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    doc = (
        await db.execute(select(Document).where(Document.id == document_id, Document.session_id == sid))
    ).scalar_one_or_none()
    if not doc:
        raise HTTPException(status_code=404, detail="Document not found.")

    rows = (
        await db.execute(
            select(RailwaySignalRecord)
            .where(RailwaySignalRecord.document_id == document_id, RailwaySignalRecord.session_id == sid)
            .order_by(RailwaySignalRecord.signal_head_number.asc(), RailwaySignalRecord.id.asc())
        )
    ).scalars().all()
    return {
        "document_id": document_id,
        "filename": doc.filename,
        "safety_notice": SAFETY_NOTICE,
        "signals": [_serialize_signal_row(r) for r in rows],
    }


@online_signals_router.put("/signals/{signal_record_id}/verify")
async def verify_railway_signal(
    signal_record_id: int,
    payload: SignalVerifyRequest,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    row = (
        await db.execute(
            select(RailwaySignalRecord).where(
                RailwaySignalRecord.id == signal_record_id,
                RailwaySignalRecord.session_id == sid,
            )
        )
    ).scalar_one_or_none()
    if not row:
        raise HTTPException(status_code=404, detail="Railway signal record not found.")

    allowed_status = {"VERIFIED", "REJECTED", "REVIEW_REQUIRED"}
    next_status = (payload.verification_status or "VERIFIED").upper()
    if next_status not in allowed_status:
        raise HTTPException(status_code=400, detail=f"verification_status must be one of {sorted(allowed_status)}")

    old_snapshot = _serialize_signal_row(row)
    if payload.signal_id is not None:
        row.signal_id = payload.signal_id.strip() or None
    if payload.signal_type is not None:
        row.signal_type = payload.signal_type.strip().upper() or "UNKNOWN"
    if payload.visible_light_color is not None:
        row.visible_light_color_json = json.dumps([payload.visible_light_color.strip().upper()], ensure_ascii=False)
    if payload.illumination_status is not None:
        row.illumination_status = payload.illumination_status.strip().upper()
    if payload.light_position is not None:
        row.light_positions_json = json.dumps([payload.light_position.strip()], ensure_ascii=False)
    if payload.number_of_visible_aspects is not None:
        row.visible_aspect_count = int(payload.number_of_visible_aspects)
    if payload.analysis_notes is not None:
        row.analysis_notes = payload.analysis_notes.strip()
    row.verification_status = next_status
    row.updated_at = datetime.now(timezone.utc)

    # Propagate human verification update into matching ExtractedData rows for this document
    serialized = _serialize_signal_row(row)
    ext_rows = (
        await db.execute(
            select(ExtractedData).where(
                ExtractedData.document_id == row.document_id,
                ExtractedData.source_type == "railway_signal_cv",
            )
        )
    ).scalars().all()
    for er in ext_rows:
        try:
            sr = json.loads(er.structured_json or "{}")
        except Exception:
            sr = {}
        if int(sr.get("Signal Head Number") or 0) == int(row.signal_head_number or 0):
            updated_sr = RailwaySignalAnalyzer.to_excel_structured_row(serialized)
            prev_val = er.value
            er.field_name = serialized["signal_id"] or f"Signal Head #{row.signal_head_number}"
            er.value = f"{serialized['visible_light_color']} ({serialized['illumination_status']})"
            er.structured_json = json.dumps(updated_sr, ensure_ascii=False)
            er.validation_status = "valid" if next_status == "VERIFIED" else ("rejected" if next_status == "REJECTED" else "needs_review")
            er.is_approved = (next_status == "VERIFIED")
            er.validation_note = row.analysis_notes or SAFETY_NOTICE
            db.add(ExtractionAuditLog(
                extracted_record_id=er.id,
                document_id=row.document_id,
                field_name=er.field_name,
                old_value=prev_val,
                new_value=er.value,
                old_status=old_snapshot["verification_status"],
                new_status=next_status,
            ))

    await db.commit()
    return {"status": "ok", "signal": serialized}


# ═══════════════════════════════════════════════════════════════════════════
# Phase 8: Microsoft Graph Excel Online Integration
# ═══════════════════════════════════════════════════════════════════════════

@online_signals_router.get("/excel/online/status")
async def get_excel_online_status(
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    cfg = ExcelOnlineService.get_config_status()
    conn = (
        await db.execute(select(MicrosoftOAuthConnection).where(MicrosoftOAuthConnection.session_id == sid))
    ).scalar_one_or_none()

    if not conn or not conn.is_connected:
        return {
            **cfg,
            "connected": False,
            "connection": None,
        }

    return {
        **cfg,
        "connected": True,
        "connection": {
            "microsoft_user_name": conn.microsoft_user_name,
            "microsoft_user_email": conn.microsoft_user_email,
            "drive_type": conn.drive_type,
            "selected_item_id": conn.selected_item_id,
            "selected_drive_id": conn.selected_drive_id,
            "selected_workbook_name": conn.selected_workbook_name,
            "selected_worksheet_name": conn.selected_worksheet_name,
            "last_synced_at": conn.last_synced_at.isoformat() if conn.last_synced_at else None,
            "last_error": conn.last_error,
            "token_expires_at": conn.token_expires_at.isoformat() if conn.token_expires_at else None,
        },
    }


@online_signals_router.get("/excel/online/auth-url")
async def get_excel_online_auth_url(request: Request, response: Response):
    sid = get_session_id(request, response)
    svc = ExcelOnlineService()
    try:
        return svc.build_authorize_url(sid)
    except ExcelOnlineNotConfiguredError as exc:
        raise HTTPException(status_code=503, detail=str(exc))


def _oauth_callback_html(success: bool, frontend_base: str, error_msg: str = "") -> HTMLResponse:
    import html as _html
    safe_err = _html.escape(error_msg or "")
    fallback_url = (
        f"{frontend_base}/excel?online_connected=1"
        if success
        else f"{frontend_base}/excel?online_error={quote(error_msg[:220])}"
    )
    payload = json.dumps(
        {"type": "OAUTH_AUTH_SUCCESS", "provider": "microsoft_excel_online"}
        if success
        else {"type": "OAUTH_AUTH_ERROR", "provider": "microsoft_excel_online", "error": error_msg[:220]}
    )
    body = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8"><title>Microsoft Excel Online OAuth</title></head>
<body style="font-family:Inter,system-ui,sans-serif;padding:32px;color:#0F172A;background:#F8FAFC;">
  <p>{"Microsoft Excel Online connected. Closing window..." if success else f"Authentication failed: {safe_err}"}</p>
  <script>
    if (window.opener) {{
      window.opener.postMessage({payload}, '*');
      window.close();
    }} else {{
      window.location.href = {json.dumps(fallback_url)};
    }}
  </script>
</body></html>"""
    return HTMLResponse(content=body, status_code=200)


@online_signals_router.get("/excel/online/callback")
@online_signals_router.get("/excel/online/callback/")
async def excel_online_oauth_callback(
    request: Request,
    response: Response,
    code: Optional[str] = Query(default=None),
    state: Optional[str] = Query(default=None),
    error: Optional[str] = Query(default=None),
    error_description: Optional[str] = Query(default=None),
    db: AsyncSession = Depends(get_db),
):
    settings = get_settings()
    frontend_base = (settings.frontend_url or "http://localhost:5173").rstrip("/")
    if error:
        return _oauth_callback_html(False, frontend_base, error_description or error)
    if not code or not state:
        return _oauth_callback_html(False, frontend_base, "Missing OAuth authorization code")

    sid = get_session_id(request, response)
    svc = ExcelOnlineService()
    try:
        await svc.exchange_code_for_tokens(db=db, code=code, state=state, fallback_session_id=sid)
        return _oauth_callback_html(True, frontend_base)
    except (ExcelOnlineNotConfiguredError, ExcelOnlineAuthError, Exception) as exc:
        return _oauth_callback_html(False, frontend_base, str(exc))


@online_signals_router.post("/excel/online/disconnect")
async def disconnect_excel_online(
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    conn = (
        await db.execute(select(MicrosoftOAuthConnection).where(MicrosoftOAuthConnection.session_id == sid))
    ).scalar_one_or_none()
    if conn:
        conn.encrypted_access_token = ""
        conn.encrypted_refresh_token = None
        conn.workbook_session_id = None
        conn.is_connected = False
        conn.last_error = None
        await db.commit()
    return {"status": "disconnected", "connected": False}


async def _require_online_conn(db: AsyncSession, sid: str) -> MicrosoftOAuthConnection:
    conn = (
        await db.execute(
            select(MicrosoftOAuthConnection).where(
                MicrosoftOAuthConnection.session_id == sid,
                MicrosoftOAuthConnection.is_connected.is_(True),
            )
        )
    ).scalar_one_or_none()
    if not conn:
        raise HTTPException(status_code=400, detail="Microsoft Excel Online account is not connected.")
    return conn


@online_signals_router.get("/excel/online/workbooks")
async def list_online_workbooks(
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    conn = await _require_online_conn(db, sid)
    svc = ExcelOnlineService()
    try:
        workbooks = await svc.list_onedrive_workbooks(db, conn)
        return {"workbooks": workbooks}
    except (ExcelOnlineNotConfiguredError, ExcelOnlineAuthError) as exc:
        raise HTTPException(status_code=401, detail=str(exc))
    except ExcelOnlineAPIError as exc:
        raise HTTPException(status_code=502, detail=str(exc))


@online_signals_router.post("/excel/online/workbooks/create")
async def create_online_workbook(
    payload: OnlineCreateWorkbookRequest,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    conn = await _require_online_conn(db, sid)
    svc = ExcelOnlineService()
    try:
        created = await svc.create_workbook(db, conn, payload.filename, payload.worksheet_name)
        return {"status": "created", "workbook": created}
    except (ExcelOnlineNotConfiguredError, ExcelOnlineAuthError) as exc:
        raise HTTPException(status_code=401, detail=str(exc))
    except ExcelOnlineAPIError as exc:
        raise HTTPException(status_code=502, detail=str(exc))


@online_signals_router.post("/excel/online/workbooks/select")
async def select_online_workbook(
    payload: OnlineSelectWorkbookRequest,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    conn = await _require_online_conn(db, sid)
    conn.selected_item_id = payload.item_id
    if payload.drive_id:
        conn.selected_drive_id = payload.drive_id
    conn.selected_workbook_name = payload.workbook_name
    conn.selected_worksheet_name = payload.worksheet_name or "Extracted_Data"
    conn.last_error = None
    await db.commit()
    return {
        "status": "selected",
        "selected_item_id": conn.selected_item_id,
        "selected_workbook_name": conn.selected_workbook_name,
        "selected_worksheet_name": conn.selected_worksheet_name,
    }


@online_signals_router.get("/excel/online/worksheets")
async def list_online_worksheets(
    request: Request,
    response: Response,
    item_id: Optional[str] = Query(default=None),
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    conn = await _require_online_conn(db, sid)
    svc = ExcelOnlineService()
    try:
        sheets = await svc.list_worksheets(db, conn, item_id=item_id)
        return {"worksheets": sheets}
    except (ExcelOnlineNotConfiguredError, ExcelOnlineAuthError) as exc:
        raise HTTPException(status_code=401, detail=str(exc))
    except ExcelOnlineAPIError as exc:
        raise HTTPException(status_code=502, detail=str(exc))


@online_signals_router.get("/excel/online/worksheets/{worksheet_name}/headers")
async def discover_online_worksheet_headers(
    worksheet_name: str,
    request: Request,
    response: Response,
    item_id: Optional[str] = Query(default=None),
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    conn = await _require_online_conn(db, sid)
    svc = ExcelOnlineService()
    try:
        return await svc.discover_worksheet_headers(db, conn, worksheet_name=worksheet_name, item_id=item_id)
    except (ExcelOnlineNotConfiguredError, ExcelOnlineAuthError) as exc:
        raise HTTPException(status_code=401, detail=str(exc))
    except ExcelOnlineAPIError as exc:
        raise HTTPException(status_code=502, detail=str(exc))


@online_signals_router.post("/excel/online/worksheets/create")
async def create_online_worksheet(
    payload: OnlineCreateWorksheetRequest,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    conn = await _require_online_conn(db, sid)
    svc = ExcelOnlineService()
    try:
        ws = await svc.create_worksheet(db, conn, payload.worksheet_name, item_id=payload.item_id)
        conn.selected_worksheet_name = ws.get("name") or payload.worksheet_name
        await db.commit()
        return {"status": "created", "worksheet": ws}
    except (ExcelOnlineNotConfiguredError, ExcelOnlineAuthError) as exc:
        raise HTTPException(status_code=401, detail=str(exc))
    except ExcelOnlineAPIError as exc:
        raise HTTPException(status_code=502, detail=str(exc))


# ═══════════════════════════════════════════════════════════════════════════
# Phase 9: Unified Dual-Destination Sync Manager Endpoints
# ═══════════════════════════════════════════════════════════════════════════

@online_signals_router.get("/sync/status")
async def get_unified_sync_status(
    request: Request,
    response: Response,
    document_id: Optional[int] = Query(default=None),
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    statuses = await UnifiedSyncManager.get_sync_statuses(db, sid, document_id=document_id)
    return {"statuses": statuses}


@online_signals_router.post("/sync/trigger")
async def trigger_unified_sync(
    payload: SyncTriggerRequest,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    mgr = UnifiedSyncManager()
    try:
        return await mgr.sync_document(
            db=db,
            document_id=payload.document_id,
            session_id=sid,
            destinations=payload.destinations,
            force=payload.force,
            target_worksheet=payload.target_worksheet,
        )
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc))


@online_signals_router.post("/sync/retry")
async def retry_unified_sync(
    payload: SyncRetryRequest,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    mgr = UnifiedSyncManager()
    try:
        return await mgr.sync_document(
            db=db,
            document_id=payload.document_id,
            session_id=sid,
            destinations=payload.destinations or ["desktop", "online"],
            force=True,
        )
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
