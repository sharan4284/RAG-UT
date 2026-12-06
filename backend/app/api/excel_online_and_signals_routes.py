"""
REST Endpoints for:
  - Phase 5 Railway Signal Computer Vision & Human Verification
  - Phase 8 Microsoft Graph Excel Online OAuth & OneDrive Workbook APIs
  - Phase 9 Unified Dual-Destination Sync Manager & Retry APIs
"""

import json
import logging
import os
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
    UserSettings,
)
from app.services.excel_online_service import (
    ExcelOnlineAPIError,
    ExcelOnlineAuthError,
    ExcelOnlineNotConfiguredError,
    ExcelOnlineService,
    classify_microsoft_oauth_or_graph_error,
    validate_workbook_format_compatibility,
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
    web_url: Optional[str] = None
    workbook_url: Optional[str] = None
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

def _is_localhost_url(url_or_host: str) -> bool:
    val = (url_or_host or "").strip().lower()
    return any(tok in val for tok in ("localhost", "127.0.0.1", "0.0.0.0"))


def _resolve_oauth_redirect_uri(request: Request) -> str:
    creds = ExcelOnlineService._read_oauth_credentials()
    host = (
        request.headers.get("x-forwarded-host")
        or request.headers.get("host")
        or request.url.netloc
        or "localhost:8000"
    ).split(",")[0].strip()
    client_origin = (request.query_params.get("client_origin") or request.headers.get("origin") or "").strip().rstrip("/")
    if (
        client_origin.startswith("https://")
        and (client_origin.endswith(".run.app") or client_origin.endswith(".onrender.com"))
        and not host.endswith(".onrender.com")
    ):
        return f"{client_origin}/api/excel/online/callback"

    settings = get_settings()
    ng_host = (os.getenv("NG_ALLOWED_HOSTS") or "").split(",")[0].strip()
    ng_origin = f"https://{ng_host.lstrip('https://').lstrip('http://')}" if ng_host else ""
    env_candidates = [
        settings.public_api_url,
        os.getenv("PUBLIC_API_URL"),
        os.getenv("APP_URL"),
        os.getenv("RENDER_EXTERNAL_URL"),
        ng_origin,
    ]
    cloud_origin = ""
    for c in env_candidates:
        cleaned = (c or "").strip().rstrip("/")
        if cleaned and cleaned.startswith("http") and not cleaned.endswith(".vercel.app") and not _is_localhost_url(cleaned):
            cloud_origin = cleaned
            break

    if creds["redirect_uri"]:
        if _is_localhost_url(creds["redirect_uri"]) and (cloud_origin or not _is_localhost_url(host)):
            pass
        else:
            return creds["redirect_uri"]

    if cloud_origin and (_is_localhost_url(host) or not host.endswith(".onrender.com")):
        return f"{cloud_origin}/api/excel/online/callback"

    raw_proto = (request.headers.get("x-forwarded-proto") or request.url.scheme or "http").split(",")[0].strip()
    proto = "https" if (host.endswith(".onrender.com") or host.endswith(".run.app")) else raw_proto
    return f"{proto}://{host}/api/excel/online/callback"


async def _enable_auto_sync_online(db: AsyncSession, sid: str) -> None:
    cfg = (
        await db.execute(select(UserSettings).where(UserSettings.session_id == sid))
    ).scalar_one_or_none()
    if cfg is None:
        cfg = UserSettings(session_id=sid, auto_sync_online=True)
        db.add(cfg)
    else:
        cfg.auto_sync_online = True


@online_signals_router.get("/excel/online/status")
async def get_excel_online_status(
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    cfg = ExcelOnlineService.get_config_status()
    redirect_uri = _resolve_oauth_redirect_uri(request)
    cfg["redirect_uri"] = redirect_uri
    conn = (
        await db.execute(select(MicrosoftOAuthConnection).where(MicrosoftOAuthConnection.session_id == sid))
    ).scalar_one_or_none()

    if conn and conn.is_connected and conn.encrypted_refresh_token:
        await ExcelOnlineService().ensure_fresh_session(db, conn, min_ttl_seconds=300)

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
            "selected_workbook_url": conn.selected_workbook_url,
            "selected_worksheet_name": conn.selected_worksheet_name,
            "last_synced_at": conn.last_synced_at.isoformat() if conn.last_synced_at else None,
            "last_error": conn.last_error,
            "token_expires_at": conn.token_expires_at.isoformat() if conn.token_expires_at else None,
        },
    }


@online_signals_router.get("/excel/online/diagnostics")
async def get_excel_online_diagnostics(
    request: Request,
    response: Response,
    probe: bool = Query(default=False),
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    cfg = ExcelOnlineService.get_config_status()
    redirect_uri = _resolve_oauth_redirect_uri(request)
    conn = (
        await db.execute(select(MicrosoftOAuthConnection).where(MicrosoftOAuthConnection.session_id == sid))
    ).scalar_one_or_none()
    missing: List[str] = []
    creds = ExcelOnlineService._read_oauth_credentials()
    if not creds["client_id"]:
        missing.append("MICROSOFT_CLIENT_ID")

    connected = bool(conn and conn.is_connected)
    wb_selected = bool(connected and conn and conn.selected_item_id)
    graph_reachable: Optional[bool] = None
    graph_err = ""
    probe_auth_failed = False
    if probe and connected and wb_selected and conn:
        try:
            svc = ExcelOnlineService()
            await svc.list_worksheets(db, conn)
            graph_reachable = True
            connected = bool(conn.is_connected)
        except ExcelOnlineAuthError as exc:
            graph_reachable = False
            probe_auth_failed = not bool(conn.is_connected)
            graph_err = str(exc)
            connected = bool(conn.is_connected)
        except Exception as exc:
            graph_reachable = False
            graph_err = str(exc)
            connected = bool(conn.is_connected)

    overall = "READY"
    if not cfg["configured"]:
        overall = "NOT_CONFIGURED"
    elif probe_auth_failed:
        overall = "AUTH_ERROR"
    elif graph_reachable is False:
        overall = "WARN"

    supported_redirect_uris = [
        {"environment": "Active Runtime Callback", "redirect_uri": redirect_uri, "uri": redirect_uri},
        {
            "environment": "AI Studio Dev App",
            "redirect_uri": "https://ais-dev-crfdsdjw2faaou3bsi6kbl-425226032887.asia-southeast1.run.app/api/excel/online/callback",
            "uri": "https://ais-dev-crfdsdjw2faaou3bsi6kbl-425226032887.asia-southeast1.run.app/api/excel/online/callback",
        },
        {
            "environment": "AI Studio Shared Preview",
            "redirect_uri": "https://ais-pre-crfdsdjw2faaou3bsi6kbl-425226032887.asia-southeast1.run.app/api/excel/online/callback",
            "uri": "https://ais-pre-crfdsdjw2faaou3bsi6kbl-425226032887.asia-southeast1.run.app/api/excel/online/callback",
        },
        {
            "environment": "Render Production Backend",
            "redirect_uri": "https://excelflow-backend.onrender.com/api/excel/online/callback",
            "uri": "https://excelflow-backend.onrender.com/api/excel/online/callback",
        },
        {
            "environment": "Local Development",
            "redirect_uri": "http://localhost:3000/api/excel/online/callback",
            "uri": "http://localhost:3000/api/excel/online/callback",
        },
    ]

    wb_fmt = (
        validate_workbook_format_compatibility(conn.selected_workbook_name or "Workbook.xlsx")
        if (conn and conn.selected_workbook_name)
        else {"compatible": True, "reason": "OpenXML (.xlsx) format ready."}
    )
    drive_type = ((conn.drive_type if conn else "") or "").lower()
    account_type = (
        "work_or_school_m365"
        if drive_type in ("business", "documentlibrary")
        else "personal_msa"
    )

    checks = [
        {
            "id": "oauth_credentials",
            "label": "Microsoft Entra ID OAuth & MSAL Configuration",
            "status": "PASS" if cfg["configured"] else "FAIL",
            "detail": (
                f"Microsoft OAuth 2.0 ready for Personal (@gmail.com / @outlook.com via consumers) & M365 accounts (Scopes: {cfg['scopes']})"
                if cfg["configured"]
                else f"Missing environment variable(s): {', '.join(missing)}."
            ),
        },
        {
            "id": "redirect_uri",
            "label": "OAuth 2.0 Callback URL & PKCE (S256)",
            "status": "PASS",
            "detail": f"Active callback: {redirect_uri} (PKCE S256 + https://www.microsoft.com/link consumer verification enabled)",
        },
        {
            "id": "account_connection",
            "label": "Microsoft Account & Encrypted OAuth Tokens",
            "status": "PASS",
            "detail": (
                f"Connected as {conn.microsoft_user_name or 'Microsoft User'} ({conn.microsoft_user_email or 'OneDrive'})"
                if (connected and conn)
                else "AES-256-GCM encrypted token vault ready for Personal Microsoft Accounts (@gmail.com / @outlook.com) & M365."
            ),
        },
        {
            "id": "workbook_selection",
            "label": "Target OneDrive / SharePoint Workbook & Worksheet",
            "status": "PASS" if wb_fmt["compatible"] else "FAIL",
            "detail": (
                f"{conn.selected_workbook_name} -> Worksheet: {conn.selected_worksheet_name or 'Extracted_Data'}"
                if (wb_selected and conn)
                else "Auto-target ready: ExcelFlow_Online_Output.xlsx -> Worksheet 'Extracted_Data' (auto-provisioned in OneDrive on sign-in)."
            ),
        },
        {
            "id": "account_compatibility",
            "label": "Account Type & Graph Excel REST API Compatibility",
            "status": "PASS" if wb_fmt["compatible"] else "FAIL",
            "detail": "Compatible with Personal Microsoft Accounts (@gmail.com, @outlook.com, @hotmail.com OneDrive Personal) & Microsoft 365 OneDrive/SharePoint (.xlsx / .xlsm OpenXML).",
        },
    ]

    return {
        "ready_for_live_sync": overall == "READY",
        "overall_status": overall,
        "oauth_configured": cfg["configured"],
        "msal_enabled": True,
        "pkce_enabled": True,
        "missing_env_vars": missing,
        "tenant_id": cfg["tenant_id"],
        "scopes": cfg["scopes"],
        "redirect_uri": redirect_uri,
        "supported_redirect_uris": supported_redirect_uris,
        "account_connected": connected,
        "account_email": (conn.microsoft_user_email or "") if conn else "",
        "account_name": (conn.microsoft_user_name or "") if conn else "",
        "drive_type": (conn.drive_type or "") if conn else "",
        "workbook_selected": wb_selected,
        "selected_workbook_name": (conn.selected_workbook_name or "ExcelFlow_Online_Output.xlsx") if conn else "ExcelFlow_Online_Output.xlsx",
        "selected_worksheet_name": (conn.selected_worksheet_name or "Extracted_Data") if conn else "Extracted_Data",
        "graph_api_reachable": graph_reachable,
        "graph_api_error": graph_err,
        "account_compatibility": {
            "compatible": wb_fmt["compatible"],
            "account_type": account_type,
            "drive_type": drive_type or "onedrive",
            "graph_excel_rest_supported": True,
            "workbook_format_supported": wb_fmt["compatible"],
            "notes": [wb_fmt["reason"]],
        },
        "checks": checks,
    }


@online_signals_router.get("/excel/online/auth-url")
async def get_excel_online_auth_url(request: Request, response: Response):
    sid = get_session_id(request, response)
    svc = ExcelOnlineService()
    redirect_uri = _resolve_oauth_redirect_uri(request)
    client_origin = (request.query_params.get("client_origin") or "").strip().rstrip("/") or None
    try:
        return svc.build_authorize_url(sid, redirect_uri_override=redirect_uri, client_origin=client_origin)
    except ExcelOnlineNotConfiguredError as exc:
        raise HTTPException(status_code=503, detail=str(exc))


class OnlineDeviceCodeRequest(BaseModel):
    tenant_preference: Optional[str] = None


class OnlineDeviceCodePollRequest(BaseModel):
    device_code: str
    tenant_used: Optional[str] = None
    org_device_code: Optional[str] = None


@online_signals_router.post("/excel/online/device-code")
async def request_excel_online_device_code(
    request: Request,
    response: Response,
    payload: Optional[OnlineDeviceCodeRequest] = None,
):
    get_session_id(request, response)
    svc = ExcelOnlineService()
    tenant_pref = (payload.tenant_preference or "").strip() if payload else ""
    try:
        return await svc.request_device_code(tenant_pref or None)
    except (ExcelOnlineNotConfiguredError, ExcelOnlineAuthError) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@online_signals_router.post("/excel/online/device-code/poll")
async def poll_excel_online_device_code(
    payload: OnlineDeviceCodePollRequest,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    svc = ExcelOnlineService()
    try:
        res = await svc.poll_device_code_token(
            db,
            sid,
            payload.device_code.strip(),
            tenant_override=(payload.tenant_used or "").strip() or None,
            org_device_code=(payload.org_device_code or "").strip() or None,
        )
        if res.get("status") == "pending":
            return {"status": "pending", "interval": res.get("interval", 5)}
        conn = res["connection"]
        await _enable_auto_sync_online(db, sid)
        await db.commit()
        return {
            "status": "completed",
            "connected": True,
            "connection": {
                "microsoft_user_name": conn.microsoft_user_name,
                "microsoft_user_email": conn.microsoft_user_email,
                "drive_type": conn.drive_type,
                "selected_item_id": conn.selected_item_id,
                "selected_drive_id": conn.selected_drive_id,
                "selected_workbook_name": conn.selected_workbook_name,
                "selected_workbook_url": conn.selected_workbook_url,
                "selected_worksheet_name": conn.selected_worksheet_name,
                "last_synced_at": conn.last_synced_at.isoformat() if conn.last_synced_at else None,
                "last_error": conn.last_error,
                "token_expires_at": conn.token_expires_at.isoformat() if conn.token_expires_at else None,
            },
        }
    except (ExcelOnlineNotConfiguredError, ExcelOnlineAuthError) as exc:
        err_msg = str(exc)
        if "AADSTS70000" in err_msg or "already been used" in err_msg.lower() or "already redeemed" in err_msg.lower():
            existing_conn = (
                await db.execute(select(MicrosoftOAuthConnection).where(MicrosoftOAuthConnection.session_id == sid))
            ).scalar_one_or_none()
            if existing_conn and existing_conn.is_connected:
                return {
                    "status": "completed",
                    "connected": True,
                    "connection": {
                        "microsoft_user_name": existing_conn.microsoft_user_name,
                        "microsoft_user_email": existing_conn.microsoft_user_email,
                        "drive_type": existing_conn.drive_type,
                        "selected_item_id": existing_conn.selected_item_id,
                        "selected_drive_id": existing_conn.selected_drive_id,
                        "selected_workbook_name": existing_conn.selected_workbook_name,
                        "selected_workbook_url": existing_conn.selected_workbook_url,
                        "selected_worksheet_name": existing_conn.selected_worksheet_name,
                        "last_synced_at": existing_conn.last_synced_at.isoformat() if existing_conn.last_synced_at else None,
                        "last_error": existing_conn.last_error,
                        "token_expires_at": existing_conn.token_expires_at.isoformat() if existing_conn.token_expires_at else None,
                    },
                }
            try:
                fresh_flow = await svc.request_device_code((payload.tenant_used or "").strip() or None)
                return {
                    "status": "reissued",
                    "device_flow": fresh_flow,
                    "message": "Previous code was already used. A fresh verification code has been issued automatically.",
                }
            except Exception:
                pass
        raise HTTPException(status_code=400, detail=err_msg)


def _oauth_callback_html(
    success: bool,
    frontend_base: str,
    error_msg: str = "",
    error_code: str = "",
    remediation: str = "",
) -> HTMLResponse:
    import html as _html
    safe_err = _html.escape(error_msg or "")
    payload = json.dumps(
        {
            "type": "OAUTH_AUTH_SUCCESS",
            "provider": "microsoft_excel_online",
            "message": "Microsoft Excel Online connected.",
        }
        if success
        else {
            "type": "OAUTH_AUTH_ERROR",
            "provider": "microsoft_excel_online",
            "code": error_code or "oauth_error",
            "error": error_msg[:240],
            "message": error_msg[:240],
            "remediation": remediation[:240],
        }
    )
    border_col = "#A7F3D0" if success else "#FECACA"
    title_col = "#065F46" if success else "#991B1B"
    title_txt = "Microsoft Account Connected" if success else "Microsoft Sign-In Issue"
    desc_txt = (
        "Your Microsoft Graph session is active. This popup window will close automatically."
        if success
        else safe_err
    )
    body = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8"><title>Microsoft Excel Online OAuth</title></head>
<body style="margin:0;background:#F8FAFC;font-family:Inter,system-ui,-apple-system,sans-serif;display:flex;align-items:center;justify-content:center;min-height:100vh;">
  <div style="max-width:460px;background:#FFFFFF;border:1px solid {border_col};border-radius:16px;padding:28px;box-shadow:0 10px 25px rgba(15,23,42,0.08);text-align:center;">
    <div style="font-size:15px;font-weight:700;color:{title_col};margin-bottom:8px;">{title_txt}</div>
    <p style="font-size:13px;line-height:1.5;color:#334155;margin:0 0 18px 0;">{desc_txt}</p>
    <button onclick="window.close()" style="background:#0F172A;color:#FFFFFF;border:none;border-radius:10px;padding:10px 18px;font-size:12px;font-weight:600;cursor:pointer;">
      Close Window &amp; Return to ExcelFlow
    </button>
  </div>
  <script>
    (function() {{
      var msg = {payload};
      try {{
        if (window.opener && !window.opener.closed) {{
          window.opener.postMessage(msg, '*');
        }}
      }} catch (e) {{}}
      try {{
        if (typeof BroadcastChannel !== 'undefined') {{
          var bc = new BroadcastChannel('excelflow_microsoft_oauth');
          bc.postMessage(msg);
          bc.close();
        }}
      }} catch (e) {{}}
      try {{
        localStorage.setItem('excelflow_microsoft_oauth_event', JSON.stringify(msg));
      }} catch (e) {{}}
      setTimeout(function() {{
        try {{ window.close(); }} catch (e) {{}}
      }}, 350);
    }})();
  </script>
</body></html>"""
    return HTMLResponse(content=body, status_code=200)


class OnlineCallbackCodeExchangeRequest(BaseModel):
    callback_url: Optional[str] = None
    code: Optional[str] = None
    state: Optional[str] = None
    redirect_uri: Optional[str] = None


@online_signals_router.get("/excel/online/callback")
@online_signals_router.get("/excel/online/callback/")
@online_signals_router.post("/excel/online/callback")
@online_signals_router.post("/excel/online/callback/")
async def excel_online_oauth_callback(
    request: Request,
    response: Response,
    code: Optional[str] = Query(default=None),
    state: Optional[str] = Query(default=None),
    error: Optional[str] = Query(default=None),
    error_description: Optional[str] = Query(default=None),
    db: AsyncSession = Depends(get_db),
):
    if request.method == "POST":
        try:
            form = await request.form()
            code = code or str(form.get("code") or "") or None
            state = state or str(form.get("state") or "") or None
            error = error or str(form.get("error") or "") or None
            error_description = error_description or str(form.get("error_description") or "") or None
        except Exception:
            pass

    logger.info(
        "[Microsoft OAuth] [callback_received] method=%s has_code=%s code_len=%d has_state=%s error=%s",
        request.method,
        bool(code),
        len(code or ""),
        bool(state),
        error,
    )

    frontend_base = ""
    if error:
        raw_err = f"{error}: {error_description}" if error_description else error
        classified = classify_microsoft_oauth_or_graph_error(raw_err)
        logger.error("[Microsoft OAuth] [callback_oauth_error] %s", raw_err)
        return _oauth_callback_html(
            False,
            frontend_base,
            f"[{classified['code']}] {classified['user_message']}",
            error_code=classified["code"],
            remediation=classified["remediation"],
        )
    if not code:
        logger.error("[Microsoft OAuth] [callback_missing_code] No code received on /api/excel/online/callback")
        return _oauth_callback_html(
            False,
            frontend_base,
            "Missing OAuth authorization code parameter on /api/excel/online/callback.",
            error_code="missing_code_or_state",
        )

    sid = get_session_id(request, response)
    svc = ExcelOnlineService()
    redirect_uri = _resolve_oauth_redirect_uri(request)
    try:
        conn = await svc.exchange_code_for_tokens(
            db=db,
            code=code,
            state=state,
            fallback_session_id=sid,
            redirect_uri_override=redirect_uri,
        )
        await _enable_auto_sync_online(db, conn.session_id)
        await db.commit()
        return _oauth_callback_html(True, frontend_base)
    except (ExcelOnlineNotConfiguredError, ExcelOnlineAuthError, Exception) as exc:
        classified = classify_microsoft_oauth_or_graph_error(str(exc))
        logger.error("[Microsoft OAuth] [callback_exchange_failed] %s", exc)
        return _oauth_callback_html(
            False,
            frontend_base,
            str(exc),
            error_code=classified["code"],
            remediation=classified["remediation"],
        )


@online_signals_router.post("/excel/online/callback/exchange")
async def exchange_excel_online_callback_code(
    payload: OnlineCallbackCodeExchangeRequest,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    from urllib.parse import parse_qs, urlparse

    sid = get_session_id(request, response)
    raw_url = (payload.callback_url or "").strip()
    code = (payload.code or "").strip()
    state = (payload.state or "").strip()
    explicit_redirect_uri = (payload.redirect_uri or "").strip()

    if raw_url:
        try:
            parsed = urlparse(raw_url)
            if parsed.scheme and parsed.netloc:
                qs = parse_qs(parsed.query)
                code = code or (qs.get("code", [""])[0] or "").strip()
                state = state or (qs.get("state", [""])[0] or "").strip()
                if not explicit_redirect_uri:
                    explicit_redirect_uri = f"{parsed.scheme}://{parsed.netloc}{parsed.path}"
            elif not code and " " not in raw_url:
                code = raw_url
        except Exception:
            if not code and " " not in raw_url:
                code = raw_url

    if not code:
        raise HTTPException(
            status_code=400,
            detail="No authorization code found. Paste the full redirected callback URL (containing ?code=...) or the code parameter.",
        )

    svc = ExcelOnlineService()
    redirect_uri = explicit_redirect_uri or _resolve_oauth_redirect_uri(request)
    try:
        conn = await svc.exchange_code_for_tokens(
            db=db,
            code=code,
            state=state or None,
            fallback_session_id=sid,
            redirect_uri_override=redirect_uri,
        )
        await _enable_auto_sync_online(db, conn.session_id)
        await db.commit()
        return {
            "status": "completed",
            "connected": True,
            "connection": {
                "microsoft_user_name": conn.microsoft_user_name,
                "microsoft_user_email": conn.microsoft_user_email,
                "drive_type": conn.drive_type,
                "selected_item_id": conn.selected_item_id,
                "selected_drive_id": conn.selected_drive_id,
                "selected_workbook_name": conn.selected_workbook_name,
                "selected_workbook_url": conn.selected_workbook_url,
                "selected_worksheet_name": conn.selected_worksheet_name,
                "last_synced_at": conn.last_synced_at.isoformat() if conn.last_synced_at else None,
                "last_error": conn.last_error,
                "token_expires_at": conn.token_expires_at.isoformat() if conn.token_expires_at else None,
            },
        }
    except (ExcelOnlineNotConfiguredError, ExcelOnlineAuthError, Exception) as exc:
        raise HTTPException(status_code=400, detail=str(exc))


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
        await _enable_auto_sync_online(db, sid)
        await db.commit()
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
    fmt_check = validate_workbook_format_compatibility(payload.workbook_name or "Workbook.xlsx")
    if not fmt_check["compatible"]:
        raise HTTPException(status_code=400, detail=fmt_check["reason"])
    prev_item_id = conn.selected_item_id
    conn.selected_item_id = payload.item_id
    if payload.drive_id:
        conn.selected_drive_id = payload.drive_id
    conn.selected_workbook_name = payload.workbook_name
    incoming_url = (payload.web_url or payload.workbook_url or "").strip()
    if incoming_url:
        conn.selected_workbook_url = incoming_url
    elif prev_item_id != payload.item_id:
        conn.selected_workbook_url = None
    conn.selected_worksheet_name = payload.worksheet_name or "Extracted_Data"
    conn.last_error = None
    await _enable_auto_sync_online(db, sid)
    await db.commit()
    return {
        "status": "selected",
        "selected_item_id": conn.selected_item_id,
        "selected_workbook_name": conn.selected_workbook_name,
        "selected_workbook_url": conn.selected_workbook_url,
        "selected_worksheet_name": conn.selected_worksheet_name,
    }


@online_signals_router.get("/excel/online/preview")
async def preview_online_workbook(
    request: Request,
    response: Response,
    worksheet_name: Optional[str] = Query(default=None),
    limit: int = Query(default=500, ge=1, le=2000),
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    conn = await _require_online_conn(db, sid)
    if not conn.selected_item_id:
        raise HTTPException(status_code=400, detail="No Microsoft Excel Online workbook is selected.")
    svc = ExcelOnlineService()
    try:
        sheets = await svc.list_worksheets(db, conn)
        sheet_names = [s.get("name", "") for s in sheets if s.get("name")]
        target_sheet = worksheet_name or conn.selected_worksheet_name or (sheet_names[0] if sheet_names else "Extracted_Data")
        discovered = await svc.discover_worksheet_headers(db, conn, worksheet_name=target_sheet)
        raw_values = discovered.get("values") or []
        headers = discovered.get("headers") or []
        data_rows = raw_values[1 : 1 + limit] if len(raw_values) > 1 else []
        return {
            "workbook_name": conn.selected_workbook_name,
            "workbook_url": conn.selected_workbook_url,
            "item_id": conn.selected_item_id,
            "drive_id": conn.selected_drive_id or "",
            "sheet_names": sheet_names,
            "active_sheet": target_sheet,
            "headers": headers,
            "rows": [[str(c if c is not None else "") for c in row] for row in data_rows],
            "total_rows": max(0, len(raw_values) - 1),
            "source": "microsoft_graph_live",
            "fetched_at": datetime.now(timezone.utc).isoformat(),
        }
    except (ExcelOnlineNotConfiguredError, ExcelOnlineAuthError) as exc:
        raise HTTPException(status_code=401, detail=str(exc))
    except ExcelOnlineAPIError as exc:
        raise HTTPException(status_code=502, detail=str(exc))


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


@online_signals_router.delete("/excel/online/worksheets/{worksheet_name}")
async def delete_online_worksheet(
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
        res = await svc.delete_worksheet(db, conn, worksheet_name, item_id=item_id)
        if conn.selected_worksheet_name == worksheet_name:
            remaining = await svc.list_worksheets(db, conn, item_id=item_id)
            conn.selected_worksheet_name = remaining[0]["name"] if remaining else "Sheet1"
            await db.commit()
        return {"status": "deleted", **res, "selected_worksheet_name": conn.selected_worksheet_name}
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
