"""
Authentication, Paired Windows Excel Agent WebSocket Relay, Installable Agent Bundle,
Bidirectional Excel <-> App Sync & Conflict Resolution, and Quality Metrics Routes.
"""

from __future__ import annotations

import asyncio
import io
import json
import logging
import secrets
import zipfile
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional

from fastapi import APIRouter, Depends, File, Form, HTTPException, Request, Response, UploadFile, WebSocket, WebSocketDisconnect
from fastapi.responses import StreamingResponse
from sqlalchemy import func, select
from sqlalchemy.ext.asyncio import AsyncSession

from app.core.config import BACKEND_DIR, PROJECT_ROOT, get_settings
from app.core.database import async_session_factory, get_db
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
    AgentPairingToken,
    Document,
    DocumentChunk,
    ExcelAgentDevice,
    ExcelSyncAudit,
    ExcelSyncConflict,
    ExcelWorkbookConnection,
    ExtractedData,
    RagRetrievalLog,
    UserAccount,
)
from app.models.schemas import (
    AgentPairCodeRequest,
    AgentPairExchangeRequest,
    ConflictResolveRequest,
    MessageResponse,
    UserLoginRequest,
    UserRegisterRequest,
)
from app.services.agent_relay import agent_relay
from app.services.bidirectional_sync import (
    resolve_sync_conflict,
    sync_from_snapshot_to_app,
    sync_from_workbook_to_app,
)
from app.services.excel_automation import ExcelAutomationEngine

logger = logging.getLogger(__name__)
cloud_router = APIRouter(prefix="/api", tags=["Auth & Cloud Agent"])
settings = get_settings()

REFRESH_COOKIE_NAME = "excelflow_refresh_token"


def _set_auth_cookies(request: Request, response: Response, access_tok: str, refresh_tok: str) -> None:
    is_https = (request.headers.get("x-forwarded-proto") or request.url.scheme) == "https"
    response.set_cookie(
        key=ACCESS_COOKIE_NAME,
        value=access_tok,
        httponly=True,
        samesite="none" if is_https else "lax",
        secure=is_https,
        max_age=settings.access_token_exp_minutes * 60,
        path="/",
    )
    response.set_cookie(
        key=REFRESH_COOKIE_NAME,
        value=refresh_tok,
        httponly=True,
        samesite="none" if is_https else "lax",
        secure=is_https,
        max_age=settings.refresh_token_exp_days * 86400,
        path="/",
    )


def _issue_user_tokens(user: UserAccount) -> Dict[str, Any]:
    sid = f"usr_{user.id}"
    access_tok = create_signed_token(
        {"sub": str(user.id), "sid": sid, "username": user.username, "role": user.role, "typ": "access"},
        ttl_seconds=settings.access_token_exp_minutes * 60,
    )
    refresh_tok = create_signed_token(
        {"sub": str(user.id), "sid": sid, "username": user.username, "role": user.role, "typ": "refresh"},
        ttl_seconds=settings.refresh_token_exp_days * 86400,
    )
    return {
        "access_token": access_tok,
        "refresh_token": refresh_tok,
        "token_type": "bearer",
        "expires_in": settings.access_token_exp_minutes * 60,
        "session_id": sid,
        "user": {
            "id": user.id,
            "username": user.username,
            "email": user.email,
            "role": user.role,
        },
    }


# ═══════════════════════════════════════════════════════════════════════════
# 1. Multi-User Authentication & Workspace Isolation
# ═══════════════════════════════════════════════════════════════════════════

@cloud_router.post("/auth/register")
async def register_account(
    req: UserRegisterRequest,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    client_ip = request.client.host if request.client else "unknown"
    rate_limiter.check(f"auth:{client_ip}", settings.rate_limit_auth_per_min, 60)

    uname = (req.username or "").strip()
    email = (req.email or "").strip().lower()
    if len(uname) < 2:
        raise HTTPException(status_code=400, detail="Username must be at least 2 characters.")
    if "@" not in email or "." not in email:
        raise HTTPException(status_code=400, detail="Valid email address is required.")
    if len(req.password or "") < 6:
        raise HTTPException(status_code=400, detail="Password must be at least 6 characters.")

    existing = (
        await db.execute(
            select(UserAccount).where((UserAccount.username == uname) | (UserAccount.email == email))
        )
    ).scalar_one_or_none()
    if existing:
        raise HTTPException(status_code=409, detail="Username or email already registered.")

    user = UserAccount(
        username=uname,
        email=email,
        password_hash=hash_password(req.password),
        role="user",
        is_active=True,
    )
    db.add(user)
    await db.commit()
    await db.refresh(user)

    bundle = _issue_user_tokens(user)
    _set_auth_cookies(request, response, bundle["access_token"], bundle["refresh_token"])
    return bundle


@cloud_router.post("/auth/login")
async def login_account(
    req: UserLoginRequest,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    client_ip = request.client.host if request.client else "unknown"
    rate_limiter.check(f"auth:{client_ip}", settings.rate_limit_auth_per_min, 60)

    ident = (req.username_or_email or "").strip()
    user = (
        await db.execute(
            select(UserAccount).where(
                (UserAccount.username == ident) | (UserAccount.email == ident.lower())
            )
        )
    ).scalar_one_or_none()
    if not user or not verify_password(req.password or "", user.password_hash):
        raise HTTPException(status_code=401, detail="Invalid username/email or password.")
    if not user.is_active:
        raise HTTPException(status_code=403, detail="Account disabled.")

    bundle = _issue_user_tokens(user)
    _set_auth_cookies(request, response, bundle["access_token"], bundle["refresh_token"])
    return bundle


@cloud_router.post("/auth/refresh")
async def refresh_access_token(
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    raw_ref = (request.cookies.get(REFRESH_COOKIE_NAME) or "").strip()
    if not raw_ref:
        auth_h = (request.headers.get("Authorization") or "").strip()
        if auth_h.lower().startswith("bearer "):
            raw_ref = auth_h[7:].strip()
    claims = decode_signed_token(raw_ref)
    if not claims or claims.get("typ") != "refresh":
        raise HTTPException(status_code=401, detail="Invalid or expired refresh token.")

    uid = int(claims["sub"])
    user = (await db.execute(select(UserAccount).where(UserAccount.id == uid))).scalar_one_or_none()
    if not user or not user.is_active:
        raise HTTPException(status_code=401, detail="User not active.")
    bundle = _issue_user_tokens(user)
    _set_auth_cookies(request, response, bundle["access_token"], bundle["refresh_token"])
    return bundle


@cloud_router.post("/auth/logout", response_model=MessageResponse)
async def logout_account(response: Response):
    response.delete_cookie(ACCESS_COOKIE_NAME, path="/")
    response.delete_cookie(REFRESH_COOKIE_NAME, path="/")
    return MessageResponse(message="Signed out cleanly.")


@cloud_router.get("/auth/me")
async def get_current_user_profile(
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    claims = extract_bearer_or_cookie_claims(request)
    sid = get_session_id(request, response)
    if not claims:
        return {"authenticated": False, "session_id": sid, "user": None}
    uid = int(claims["sub"])
    user = (await db.execute(select(UserAccount).where(UserAccount.id == uid))).scalar_one_or_none()
    if not user:
        return {"authenticated": False, "session_id": sid, "user": None}
    return {
        "authenticated": True,
        "session_id": f"usr_{user.id}",
        "user": {
            "id": user.id,
            "username": user.username,
            "email": user.email,
            "role": user.role,
        },
    }


# ═══════════════════════════════════════════════════════════════════════════
# 2. Windows Local Excel Agent Pairing, WebSocket Relay & Bundle Download
# ═══════════════════════════════════════════════════════════════════════════

@cloud_router.post("/agent/pair-code")
async def generate_agent_pairing_code(
    req: Optional[AgentPairCodeRequest] = None,
    request: Request = None,
    response: Response = None,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    claims = extract_bearer_or_cookie_claims(request)
    user_id = int(claims["sub"]) if claims else None

    code = f"EF-{secrets.token_hex(2).upper()}-{secrets.token_hex(2).upper()}"
    expires = datetime.now() + timedelta(minutes=10)
    tok = AgentPairingToken(
        session_id=sid,
        user_id=user_id,
        pairing_code=code,
        device_name=(req.device_name if req else None),
        expires_at=expires,
    )
    db.add(tok)
    await db.commit()

    server_url = (settings.public_api_url or "").strip().rstrip("/")
    if not server_url and request is not None:
        server_url = str(request.base_url).rstrip("/")

    return {
        "pairing_code": code,
        "expires_at": expires.isoformat(),
        "expires_in_seconds": 600,
        "session_id": sid,
        "server_url": server_url,
        "cli_command": f'python excelflow_agent.py --server "{server_url}" --pair {code}',
    }


@cloud_router.post("/agent/pair")
async def pair_windows_agent_device(
    req: AgentPairExchangeRequest,
    db: AsyncSession = Depends(get_db),
):
    code = (req.pairing_code or "").strip().upper()
    if not code:
        raise HTTPException(status_code=400, detail="Pairing code is required.")

    tok = (
        await db.execute(select(AgentPairingToken).where(AgentPairingToken.pairing_code == code))
    ).scalar_one_or_none()
    if not tok:
        raise HTTPException(status_code=404, detail="Invalid pairing code.")
    if tok.claimed:
        raise HTTPException(status_code=409, detail="Pairing code was already used. Generate a new code.")
    if tok.expires_at < datetime.now():
        raise HTTPException(status_code=410, detail="Pairing code expired. Generate a fresh code.")

    raw_device_token = f"ag_{secrets.token_urlsafe(36)}"
    tok_hash = hash_agent_token(raw_device_token)

    device = ExcelAgentDevice(
        session_id=tok.session_id,
        user_id=tok.user_id,
        device_name=(req.device_name or tok.device_name or "Windows-PC").strip()[:250],
        machine_id=(req.machine_id or "win32").strip()[:120],
        agent_token_hash=tok_hash,
        excel_status="PAIRED",
        is_online=False,
    )
    tok.claimed = True
    db.add(device)
    await db.commit()
    await db.refresh(device)

    return {
        "agent_id": device.id,
        "device_name": device.device_name,
        "session_id": device.session_id,
        "device_token": raw_device_token,
        "ws_path": "/api/agent/ws",
    }


@cloud_router.get("/agent/devices")
async def list_paired_agents(
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    rows = (
        await db.execute(
            select(ExcelAgentDevice)
            .where(ExcelAgentDevice.session_id == sid)
            .order_by(ExcelAgentDevice.created_at.desc())
        )
    ).scalars().all()
    online_conn = agent_relay.get_online_agent(sid)
    result = []
    for dev in rows:
        is_live = bool(online_conn and online_conn.agent_id == dev.id)
        open_wbs = online_conn.open_workbooks if is_live else []
        if not open_wbs and dev.open_workbooks_json:
            try:
                open_wbs = json.loads(dev.open_workbooks_json)
            except Exception:
                open_wbs = []
        result.append({
            "id": dev.id,
            "device_name": dev.device_name,
            "machine_id": dev.machine_id,
            "is_online": is_live,
            "excel_installed": online_conn.excel_installed if is_live else dev.excel_installed,
            "excel_status": online_conn.excel_status if is_live else dev.excel_status,
            "open_workbooks": open_wbs,
            "last_seen_at": dev.last_seen_at.isoformat() if dev.last_seen_at else None,
            "created_at": dev.created_at.isoformat(),
        })
    return result


@cloud_router.delete("/agent/devices/{agent_id}", response_model=MessageResponse)
async def revoke_paired_agent(
    agent_id: int,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    dev = (
        await db.execute(
            select(ExcelAgentDevice).where(
                ExcelAgentDevice.id == agent_id,
                ExcelAgentDevice.session_id == sid,
            )
        )
    ).scalar_one_or_none()
    if not dev:
        raise HTTPException(status_code=404, detail="Paired agent device not found.")

    active = agent_relay.get_online_agent(sid)
    if active and active.agent_id == dev.id:
        await agent_relay.unregister(dev.id)
        try:
            await active.websocket.close(code=1000)
        except Exception:
            pass
    await db.delete(dev)
    await db.commit()
    return MessageResponse(message=f"Revoked Windows Excel Agent '{dev.device_name}'.")


@cloud_router.get("/agent/download-bundle")
async def download_windows_agent_bundle():
    """Packages a clean, standalone Windows Excel Agent zip archive (zero secrets included)."""
    agent_dir = PROJECT_ROOT / "windows_excel_agent"
    agent_script = agent_dir / "excelflow_agent.py"
    if not agent_script.exists():
        raise HTTPException(status_code=404, detail="Windows Excel Agent script not found on server.")

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("excelflow_agent.py", agent_script.read_text(encoding="utf-8"))
        for fname in ("requirements-agent.txt", "Start_ExcelFlow_Agent.bat", "Pair_Agent.ps1"):
            fp = agent_dir / fname
            if fp.exists():
                zf.writestr(fname, fp.read_text(encoding="utf-8"))

        # Include shared core Excel & Config modules so zip works standalone on any user Windows PC
        zf.writestr("app/__init__.py", "")
        zf.writestr("app/core/__init__.py", "")
        zf.writestr("app/services/__init__.py", "")
        zf.writestr("app/core/config.py", (BACKEND_DIR / "app" / "core" / "config.py").read_text(encoding="utf-8"))
        zf.writestr("app/services/excel_automation.py", (BACKEND_DIR / "app" / "services" / "excel_automation.py").read_text(encoding="utf-8"))
        zf.writestr(
            "README_AGENT.txt",
            "ExcelFlow Windows Local Excel Agent\n"
            "==================================\n"
            "1. Ensure Python 3.10+ and Microsoft Excel Desktop are installed on Windows.\n"
            "2. Double-click Start_ExcelFlow_Agent.bat\n"
            "3. Paste your ExcelFlow Web App URL + 10-minute Pairing Code from Excel Connection.\n"
            "4. Click 'Pair & Connect to Cloud'. Your local Excel Desktop is now linked securely.\n",
        )

    buf.seek(0)
    return StreamingResponse(
        buf,
        media_type="application/zip",
        headers={"Content-Disposition": 'attachment; filename="ExcelFlow_Windows_Agent.zip"'},
    )


@cloud_router.websocket("/agent/ws")
async def windows_agent_websocket_endpoint(websocket: WebSocket):
    """Persistent outbound TLS/WebSocket tunnel from user's Windows PC Excel Agent."""
    raw_token = (websocket.query_params.get("token") or "").strip()
    if not raw_token:
        auth_h = (websocket.headers.get("authorization") or "").strip()
        if auth_h.lower().startswith("bearer "):
            raw_token = auth_h[7:].strip()

    if not raw_token:
        await websocket.close(code=4401)
        return

    tok_hash = hash_agent_token(raw_token)
    async with async_session_factory() as db:
        device = (
            await db.execute(select(ExcelAgentDevice).where(ExcelAgentDevice.agent_token_hash == tok_hash))
        ).scalar_one_or_none()
        if not device:
            await websocket.close(code=4401)
            return
        agent_id = device.id
        sid = device.session_id
        dev_name = device.device_name
        device.is_online = True
        device.last_seen_at = datetime.now()
        await db.commit()

    await websocket.accept()
    await agent_relay.register(agent_id, sid, dev_name, websocket)

    try:
        while True:
            raw_msg = await websocket.receive_text()
            msg = json.loads(raw_msg)
            mtype = msg.get("type")
            if mtype == "rpc_response":
                req_id = msg.get("request_id")
                if req_id:
                    agent_relay.resolve_rpc_response(req_id, msg)
            elif mtype in ("telemetry", "heartbeat"):
                await agent_relay.update_telemetry(agent_id, msg)
                async with async_session_factory() as db:
                    dev = (await db.execute(select(ExcelAgentDevice).where(ExcelAgentDevice.id == agent_id))).scalar_one_or_none()
                    if dev:
                        dev.is_online = True
                        dev.last_seen_at = datetime.now()
                        dev.excel_installed = bool(msg.get("excel_installed", dev.excel_installed))
                        dev.excel_status = str(msg.get("status", dev.excel_status))
                        if "open_workbooks" in msg:
                            dev.open_workbooks_json = json.dumps(msg.get("open_workbooks") or [], default=str)
                        await db.commit()
            elif mtype == "workbook_changed":
                # Auto-trigger bidirectional check cleanly when paired agent reports local Excel save
                async with async_session_factory() as db:
                    conn = (
                        await db.execute(
                            select(ExcelWorkbookConnection).where(
                                ExcelWorkbookConnection.session_id == sid,
                                ExcelWorkbookConnection.is_active.is_(True),
                            ).limit(1)
                        )
                    ).scalar_one_or_none()
                    if conn:
                        approved = list((
                            await db.execute(select(ExcelWorkbookConnection.file_path).where(ExcelWorkbookConnection.session_id == sid))
                        ).scalars().all())
                        try:
                            await sync_from_workbook_to_app(db, sid, conn, approved)
                        except Exception as exc:
                            logger.debug(f"Agent change pull sync note: {exc}")
    except WebSocketDisconnect:
        pass
    except Exception as exc:
        logger.debug(f"Agent WebSocket closed for #{agent_id}: {exc}")
    finally:
        await agent_relay.unregister(agent_id)
        async with async_session_factory() as db:
            dev = (await db.execute(select(ExcelAgentDevice).where(ExcelAgentDevice.id == agent_id))).scalar_one_or_none()
            if dev:
                dev.is_online = False
                dev.last_seen_at = datetime.now()
                await db.commit()


# ═══════════════════════════════════════════════════════════════════════════
# 3. Bidirectional Excel <-> App Sync & Conflict Resolution
# ═══════════════════════════════════════════════════════════════════════════

@cloud_router.post("/excel/sync-from-workbook")
async def trigger_bidirectional_pull(
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    active_wb = (
        await db.execute(
            select(ExcelWorkbookConnection).where(
                ExcelWorkbookConnection.session_id == sid,
                ExcelWorkbookConnection.is_active.is_(True),
            ).limit(1)
        )
    ).scalar_one_or_none()
    if not active_wb:
        raise HTTPException(status_code=404, detail="No active Excel workbook connected.")

    approved = list((
        await db.execute(select(ExcelWorkbookConnection.file_path).where(ExcelWorkbookConnection.session_id == sid))
    ).scalars().all())
    try:
        return await sync_from_workbook_to_app(db, sid, active_wb, approved)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@cloud_router.post("/excel/sync-from-workbook-bytes")
async def trigger_bidirectional_pull_from_bytes(
    request: Request,
    response: Response,
    workbook_file: UploadFile = File(...),
    worksheet_name: Optional[str] = Form(None),
    db: AsyncSession = Depends(get_db),
):
    """Pulls edits made inside a Browser File System Access .xlsx/.xlsm workbook back into App records."""
    sid = get_session_id(request, response)
    raw_bytes = await workbook_file.read()
    if not raw_bytes:
        raise HTTPException(status_code=400, detail="Uploaded workbook buffer is empty.")
    try:
        snap_res = await asyncio.to_thread(
            ExcelAutomationEngine.read_worksheet_snapshot_bytes,
            raw_bytes,
            workbook_file.filename or "Workbook.xlsx",
            worksheet_name or None,
        )
        return await sync_from_snapshot_to_app(db, sid, snap_res, conn=None, approved_paths=None)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@cloud_router.get("/excel/conflicts")
async def list_sync_conflicts(
    request: Request,
    response: Response,
    status: str = "open",
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    stmt = select(ExcelSyncConflict).where(ExcelSyncConflict.session_id == sid)
    if status != "all":
        stmt = stmt.where(ExcelSyncConflict.status == status)
    rows = (await db.execute(stmt.order_by(ExcelSyncConflict.created_at.desc()))).scalars().all()
    return [
        {
            "id": c.id,
            "document_id": c.document_id,
            "worksheet_name": c.worksheet_name,
            "row_number": c.row_number,
            "primary_key": c.primary_key,
            "column_name": c.column_name,
            "app_value": c.app_value,
            "excel_value": c.excel_value,
            "status": c.status,
            "created_at": c.created_at.isoformat(),
        }
        for c in rows
    ]


@cloud_router.post("/excel/conflicts/{conflict_id}/resolve")
async def resolve_sync_conflict_endpoint(
    conflict_id: int,
    req: ConflictResolveRequest,
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    conflict = (
        await db.execute(
            select(ExcelSyncConflict).where(
                ExcelSyncConflict.id == conflict_id,
                ExcelSyncConflict.session_id == sid,
            )
        )
    ).scalar_one_or_none()
    if not conflict:
        raise HTTPException(status_code=404, detail="Conflict record not found.")

    approved = list((
        await db.execute(select(ExcelWorkbookConnection.file_path).where(ExcelWorkbookConnection.session_id == sid))
    ).scalars().all())
    try:
        return await resolve_sync_conflict(db, sid, conflict, req.resolution, approved)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))


# ═══════════════════════════════════════════════════════════════════════════
# 4. System Quality Telemetry Endpoint (Grounded Production Metrics Only)
# ═══════════════════════════════════════════════════════════════════════════

@cloud_router.get("/evaluation/quality-summary")
async def get_workspace_quality_summary(
    request: Request,
    response: Response,
    db: AsyncSession = Depends(get_db),
):
    sid = get_session_id(request, response)
    docs = (await db.execute(select(Document).where(Document.session_id == sid))).scalars().all()
    doc_ids = [d.id for d in docs]
    if not doc_ids:
        return {
            "total_documents": 0,
            "avg_extraction_confidence": 0.0,
            "verified_sync_rate": 0.0,
            "rag_chunks_indexed": 0,
            "rag_retrievals": 0,
            "needs_review_count": 0,
            "failed_pages_total": 0,
        }

    avg_conf = (
        await db.execute(select(func.avg(ExtractedData.confidence)).where(ExtractedData.document_id.in_(doc_ids)))
    ).scalar_one() or 0.0
    needs_review_cnt = (
        await db.execute(
            select(func.count(ExtractedData.id)).where(
                ExtractedData.document_id.in_(doc_ids),
                ExtractedData.validation_status == "needs_review",
            )
        )
    ).scalar_one()
    chunks_cnt = (
        await db.execute(select(func.count(DocumentChunk.id)).where(DocumentChunk.document_id.in_(doc_ids)))
    ).scalar_one()
    ret_cnt = (
        await db.execute(select(func.count(RagRetrievalLog.id)).where(RagRetrievalLog.document_id.in_(doc_ids)))
    ).scalar_one()
    audits = (
        await db.execute(select(ExcelSyncAudit).where(ExcelSyncAudit.session_id == sid))
    ).scalars().all()
    verified_rate = (sum(1 for a in audits if a.verified) / len(audits)) if audits else 0.0
    failed_pages_total = sum(len(json.loads(d.failed_pages_json or "[]")) for d in docs if d.failed_pages_json)

    return {
        "total_documents": len(docs),
        "avg_extraction_confidence": round(float(avg_conf), 4),
        "verified_sync_rate": round(verified_rate, 4),
        "rag_chunks_indexed": int(chunks_cnt),
        "rag_retrievals": int(ret_cnt),
        "needs_review_count": int(needs_review_cnt),
        "failed_pages_total": int(failed_pages_total),
    }
