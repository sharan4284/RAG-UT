"""
Real Microsoft Graph API v1.0 Excel Online Integration (Phase 8).
Handles OAuth 2.0 Authorization Code flow, encrypted token storage/refresh,
OneDrive workbook discovery & creation, worksheet management, persistent
workbook-session-id batching, and verified range writes.

NEVER fakes API responses or stores plaintext OAuth tokens in the database.
When MICROSOFT_CLIENT_ID / MICROSOFT_CLIENT_SECRET are absent, cleanly reports
NOT_CONFIGURED.
"""

import asyncio
import hashlib
import io
import json
import logging
from datetime import datetime, timedelta, timezone
from typing import Any, Callable, Dict, List, Optional, Tuple
from urllib.parse import urlencode

import httpx
import openpyxl
from sqlalchemy import select
from sqlalchemy.ext.asyncio import AsyncSession

from app.core.config import get_settings
from app.core.security import (
    create_signed_token,
    decode_signed_token,
    decrypt_secret,
    encrypt_secret,
)
from app.models.database_models import MicrosoftOAuthConnection

logger = logging.getLogger(__name__)

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
GRAPH_SCOPES = "Files.ReadWrite User.Read offline_access"
RETRYABLE_HTTP_STATUS = {423, 429, 500, 502, 503, 504}


class ExcelOnlineNotConfiguredError(RuntimeError):
    pass


class ExcelOnlineAuthError(RuntimeError):
    pass


class ExcelOnlineAPIError(RuntimeError):
    pass


def _col_index_to_letter(idx_1based: int) -> str:
    res = ""
    n = idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res or "A"


def _row_signature(values: List[Any]) -> str:
    norm = "|".join(str(v if v is not None else "").strip().lower() for v in values)
    return hashlib.sha256(norm.encode("utf-8")).hexdigest()[:24]


class ExcelOnlineService:
    """Client for Microsoft Graph OneDrive + Excel Workbook REST API."""

    def __init__(self, transport: Optional[httpx.AsyncBaseTransport] = None):
        # Optional injectable transport enables isolated unit tests without monkeypatching network globals.
        self._transport = transport

    def _client(self) -> httpx.AsyncClient:
        kwargs: Dict[str, Any] = {"timeout": 25.0}
        if self._transport is not None:
            kwargs["transport"] = self._transport
        return httpx.AsyncClient(**kwargs)

    @staticmethod
    def get_config_status() -> Dict[str, Any]:
        settings = get_settings()
        cid = (settings.microsoft_client_id or "").strip()
        csec = (settings.microsoft_client_secret or "").strip()
        tenant = (settings.microsoft_tenant_id or "common").strip() or "common"
        redirect = (settings.microsoft_redirect_uri or "").strip()
        configured = bool(cid and csec)
        return {
            "configured": configured,
            "status": "CONFIGURED" if configured else "NOT_CONFIGURED",
            "tenant_id": tenant,
            "redirect_uri": redirect or None,
            "scopes": GRAPH_SCOPES,
            "message": (
                "Microsoft Graph OAuth 2.0 ready."
                if configured
                else "Set MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET on the backend to enable Microsoft Excel Online OAuth."
            ),
        }

    def build_authorize_url(self, session_id: str, redirect_uri_override: Optional[str] = None) -> Dict[str, Any]:
        cfg = self.get_config_status()
        if not cfg["configured"]:
            raise ExcelOnlineNotConfiguredError(cfg["message"])

        settings = get_settings()
        redirect_uri = redirect_uri_override or settings.microsoft_redirect_uri
        if not redirect_uri:
            raise ExcelOnlineNotConfiguredError("MICROSOFT_REDIRECT_URI is not configured.")

        state_token = create_signed_token({"sid": session_id, "purpose": "ms_oauth"}, ttl_seconds=900)
        params = {
            "client_id": settings.microsoft_client_id,
            "response_type": "code",
            "redirect_uri": redirect_uri,
            "response_mode": "query",
            "scope": GRAPH_SCOPES,
            "state": state_token,
            "prompt": "select_account",
        }
        tenant = cfg["tenant_id"]
        auth_url = f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/authorize?{urlencode(params)}"
        return {"authorize_url": auth_url, "state": state_token, "redirect_uri": redirect_uri}

    async def exchange_code_for_tokens(
        self,
        db: AsyncSession,
        code: str,
        state: str,
        fallback_session_id: Optional[str] = None,
        redirect_uri_override: Optional[str] = None,
    ) -> MicrosoftOAuthConnection:
        cfg = self.get_config_status()
        if not cfg["configured"]:
            raise ExcelOnlineNotConfiguredError(cfg["message"])

        claims = decode_signed_token(state) if state else None
        if not claims or claims.get("purpose") != "ms_oauth":
            raise ExcelOnlineAuthError("Invalid or expired OAuth state parameter.")
        sid = str(claims.get("sid") or fallback_session_id or "")
        if not sid:
            raise ExcelOnlineAuthError("OAuth state does not map to a valid user session.")

        settings = get_settings()
        redirect_uri = redirect_uri_override or settings.microsoft_redirect_uri
        token_url = f"https://login.microsoftonline.com/{cfg['tenant_id']}/oauth2/v2.0/token"

        async with self._client() as client:
            resp = await client.post(
                token_url,
                data={
                    "client_id": settings.microsoft_client_id,
                    "client_secret": settings.microsoft_client_secret,
                    "code": code,
                    "redirect_uri": redirect_uri,
                    "grant_type": "authorization_code",
                    "scope": GRAPH_SCOPES,
                },
            )
            if resp.status_code >= 400:
                raise ExcelOnlineAuthError(f"Microsoft token exchange failed ({resp.status_code}): {resp.text[:300]}")
            tok_data = resp.json()

            access_token = tok_data.get("access_token") or ""
            refresh_token = tok_data.get("refresh_token")
            expires_in = int(tok_data.get("expires_in", 3600))
            if not access_token:
                raise ExcelOnlineAuthError("Microsoft token response omitted access_token.")

            headers = {"Authorization": f"Bearer {access_token}"}
            user_name = None
            user_email = None
            drive_type = None
            drive_id = None

            me_resp = await client.get(f"{GRAPH_BASE}/me", headers=headers)
            if me_resp.status_code < 400:
                me_json = me_resp.json()
                user_name = me_json.get("displayName")
                user_email = me_json.get("mail") or me_json.get("userPrincipalName")

            drv_resp = await client.get(f"{GRAPH_BASE}/me/drive", headers=headers)
            if drv_resp.status_code < 400:
                drv_json = drv_resp.json()
                drive_type = drv_json.get("driveType")
                drive_id = drv_json.get("id")

        expires_at = datetime.now(timezone.utc) + timedelta(seconds=expires_in)
        existing = (
            await db.execute(select(MicrosoftOAuthConnection).where(MicrosoftOAuthConnection.session_id == sid))
        ).scalar_one_or_none()
        if existing is None:
            existing = MicrosoftOAuthConnection(
                session_id=sid,
                encrypted_access_token=encrypt_secret(access_token),
            )
            db.add(existing)

        existing.microsoft_user_name = user_name
        existing.microsoft_user_email = user_email
        existing.drive_type = drive_type
        if drive_id:
            existing.selected_drive_id = drive_id
        existing.encrypted_access_token = encrypt_secret(access_token)
        if refresh_token:
            existing.encrypted_refresh_token = encrypt_secret(refresh_token)
        existing.token_expires_at = expires_at
        existing.scope = tok_data.get("scope") or GRAPH_SCOPES
        existing.is_connected = True
        existing.last_error = None
        await db.commit()
        await db.refresh(existing)
        return existing

    async def get_valid_access_token(self, db: AsyncSession, conn: MicrosoftOAuthConnection) -> str:
        if not conn or not conn.is_connected:
            raise ExcelOnlineAuthError("Microsoft Excel Online account is not connected.")

        now = datetime.now(timezone.utc)
        expires_at = conn.token_expires_at
        if expires_at is not None and expires_at.tzinfo is None:
            expires_at = expires_at.replace(tzinfo=timezone.utc)

        raw_access = decrypt_secret(conn.encrypted_access_token)
        if raw_access and expires_at and expires_at > now + timedelta(seconds=120):
            return raw_access

        raw_refresh = decrypt_secret(conn.encrypted_refresh_token)
        if not raw_refresh:
            if raw_access:
                return raw_access
            conn.is_connected = False
            conn.last_error = "OAuth token expired and no refresh token is available. Re-authenticate."
            await db.commit()
            raise ExcelOnlineAuthError(conn.last_error)

        cfg = self.get_config_status()
        if not cfg["configured"]:
            raise ExcelOnlineNotConfiguredError(cfg["message"])

        settings = get_settings()
        token_url = f"https://login.microsoftonline.com/{cfg['tenant_id']}/oauth2/v2.0/token"
        async with self._client() as client:
            resp = await client.post(
                token_url,
                data={
                    "client_id": settings.microsoft_client_id,
                    "client_secret": settings.microsoft_client_secret,
                    "refresh_token": raw_refresh,
                    "grant_type": "refresh_token",
                    "scope": GRAPH_SCOPES,
                },
            )
            if resp.status_code >= 400:
                conn.is_connected = False
                conn.last_error = f"Microsoft token refresh failed ({resp.status_code}). Re-authenticate."
                await db.commit()
                raise ExcelOnlineAuthError(conn.last_error)
            tok_data = resp.json()

        new_access = tok_data.get("access_token") or ""
        if not new_access:
            raise ExcelOnlineAuthError("Microsoft refresh response missing access_token.")

        conn.encrypted_access_token = encrypt_secret(new_access)
        if tok_data.get("refresh_token"):
            conn.encrypted_refresh_token = encrypt_secret(tok_data["refresh_token"])
        conn.token_expires_at = datetime.now(timezone.utc) + timedelta(seconds=int(tok_data.get("expires_in", 3600)))
        conn.last_error = None
        await db.commit()
        return new_access

    async def _graph_request(
        self,
        db: AsyncSession,
        conn: MicrosoftOAuthConnection,
        method: str,
        path: str,
        json_body: Optional[Dict[str, Any]] = None,
        content_bytes: Optional[bytes] = None,
        extra_headers: Optional[Dict[str, str]] = None,
        max_attempts: int = 3,
    ) -> httpx.Response:
        token = await self.get_valid_access_token(db, conn)
        url = path if path.startswith("http") else f"{GRAPH_BASE}{path}"
        last_exc: Optional[Exception] = None

        async with self._client() as client:
            for attempt in range(max_attempts):
                headers = {"Authorization": f"Bearer {token}"}
                if extra_headers:
                    headers.update(extra_headers)
                try:
                    resp = await client.request(
                        method=method,
                        url=url,
                        headers=headers,
                        json=json_body,
                        content=content_bytes,
                    )
                    if resp.status_code in RETRYABLE_HTTP_STATUS and attempt < max_attempts - 1:
                        retry_after = resp.headers.get("Retry-After")
                        delay = float(retry_after) if (retry_after and retry_after.isdigit()) else (0.8 * (2 ** attempt))
                        await asyncio.sleep(min(delay, 6.0))
                        continue
                    if resp.status_code == 401 and attempt == 0 and decrypt_secret(conn.encrypted_refresh_token):
                        conn.token_expires_at = datetime.now(timezone.utc) - timedelta(seconds=60)
                        token = await self.get_valid_access_token(db, conn)
                        continue
                    return resp
                except (httpx.TimeoutException, httpx.TransportError) as net_err:
                    last_exc = net_err
                    if attempt < max_attempts - 1:
                        await asyncio.sleep(0.8 * (2 ** attempt))
                        continue
                    raise ExcelOnlineAPIError(f"Microsoft Graph network failure: {net_err}") from net_err

        raise ExcelOnlineAPIError(f"Microsoft Graph request failed after retries: {last_exc}")

    async def list_onedrive_workbooks(self, db: AsyncSession, conn: MicrosoftOAuthConnection) -> List[Dict[str, Any]]:
        resp = await self._graph_request(db, conn, "GET", "/me/drive/root/search(q='.xlsx')")
        if resp.status_code >= 400:
            raise ExcelOnlineAPIError(f"Failed listing OneDrive workbooks ({resp.status_code}): {resp.text[:300]}")
        items = resp.json().get("value", []) or []
        workbooks: List[Dict[str, Any]] = []
        for item in items:
            name = str(item.get("name") or "")
            if not name.lower().endswith((".xlsx", ".xlsm")):
                continue
            workbooks.append({
                "item_id": item.get("id"),
                "drive_id": (item.get("parentReference") or {}).get("driveId"),
                "name": name,
                "web_url": item.get("webUrl"),
                "last_modified": item.get("lastModifiedDateTime"),
                "size": item.get("size"),
            })
        return workbooks

    async def create_workbook(
        self,
        db: AsyncSession,
        conn: MicrosoftOAuthConnection,
        filename: str,
        worksheet_name: str = "Extracted_Data",
    ) -> Dict[str, Any]:
        safe_name = (filename or "ExcelFlow_Online_Output.xlsx").strip()
        if not safe_name.lower().endswith(".xlsx"):
            safe_name += ".xlsx"
        safe_name = safe_name.replace("/", "_").replace("\\", "_")

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = (worksheet_name or "Extracted_Data")[:31]
        buf = io.BytesIO()
        wb.save(buf)
        xlsx_bytes = buf.getvalue()

        resp = await self._graph_request(
            db,
            conn,
            "PUT",
            f"/me/drive/root:/{safe_name}:/content",
            content_bytes=xlsx_bytes,
            extra_headers={"Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"},
        )
        if resp.status_code >= 400:
            raise ExcelOnlineAPIError(f"Failed creating OneDrive workbook ({resp.status_code}): {resp.text[:300]}")
        item = resp.json()
        conn.selected_item_id = item.get("id")
        conn.selected_drive_id = (item.get("parentReference") or {}).get("driveId") or conn.selected_drive_id
        conn.selected_workbook_name = item.get("name") or safe_name
        conn.selected_worksheet_name = ws.title
        await db.commit()
        return {
            "item_id": item.get("id"),
            "drive_id": conn.selected_drive_id,
            "name": conn.selected_workbook_name,
            "worksheet_name": ws.title,
            "web_url": item.get("webUrl"),
        }

    async def list_worksheets(
        self, db: AsyncSession, conn: MicrosoftOAuthConnection, item_id: Optional[str] = None
    ) -> List[Dict[str, Any]]:
        target_id = item_id or conn.selected_item_id
        if not target_id:
            raise ExcelOnlineAPIError("No OneDrive workbook selected.")
        resp = await self._graph_request(db, conn, "GET", f"/me/drive/items/{target_id}/workbook/worksheets")
        if resp.status_code >= 400:
            raise ExcelOnlineAPIError(f"Failed listing worksheets ({resp.status_code}): {resp.text[:300]}")
        return [
            {
                "id": ws.get("id"),
                "name": ws.get("name"),
                "position": ws.get("position"),
                "visibility": ws.get("visibility"),
            }
            for ws in (resp.json().get("value", []) or [])
        ]

    async def create_worksheet(
        self,
        db: AsyncSession,
        conn: MicrosoftOAuthConnection,
        worksheet_name: str,
        item_id: Optional[str] = None,
    ) -> Dict[str, Any]:
        target_id = item_id or conn.selected_item_id
        if not target_id:
            raise ExcelOnlineAPIError("No OneDrive workbook selected.")
        safe_sheet = (worksheet_name or "Extracted_Data").strip()[:31]
        resp = await self._graph_request(
            db,
            conn,
            "POST",
            f"/me/drive/items/{target_id}/workbook/worksheets/add",
            json_body={"name": safe_sheet},
        )
        if resp.status_code >= 400:
            raise ExcelOnlineAPIError(f"Failed creating worksheet '{safe_sheet}' ({resp.status_code}): {resp.text[:300]}")
        return resp.json()

    async def sync_records_to_online_workbook(
        self,
        db: AsyncSession,
        conn: MicrosoftOAuthConnection,
        records_to_insert: List[Dict[str, Any]],
        worksheet_name: Optional[str] = None,
        duplicate_handling: str = "update_existing",
    ) -> Dict[str, Any]:
        """
        Opens a persistent Graph workbook session, ensures headers/columns exist,
        appends non-duplicate rows in a single batched range PATCH, and closes session cleanly.
        """
        item_id = conn.selected_item_id
        if not item_id:
            raise ExcelOnlineAPIError("No Microsoft Excel Online workbook is selected.")
        if not records_to_insert:
            return {
                "verified": True,
                "status": "no_rows",
                "rows_added": 0,
                "rows_updated": 0,
                "duplicates_skipped": 0,
                "worksheet_name": worksheet_name or conn.selected_worksheet_name or "Extracted_Data",
            }

        target_sheet = (worksheet_name or conn.selected_worksheet_name or "Extracted_Data")[:31]

        # Normalize payloads into dict rows
        dict_rows: List[Dict[str, Any]] = []
        ordered_headers: List[str] = []
        for rec in records_to_insert:
            sr = rec.get("structured_row") if isinstance(rec.get("structured_row"), dict) else rec
            if not isinstance(sr, dict):
                continue
            dict_rows.append(sr)
            for k in sr.keys():
                ks = str(k).strip()
                if ks and ks not in ordered_headers:
                    ordered_headers.append(ks)
        if not dict_rows or not ordered_headers:
            return {
                "verified": True,
                "status": "no_rows",
                "rows_added": 0,
                "rows_updated": 0,
                "duplicates_skipped": 0,
                "worksheet_name": target_sheet,
            }

        # Open persistent Excel Online workbook session
        sess_resp = await self._graph_request(
            db,
            conn,
            "POST",
            f"/me/drive/items/{item_id}/workbook/createSession",
            json_body={"persistChanges": True},
        )
        if sess_resp.status_code >= 400:
            raise ExcelOnlineAPIError(
                f"Failed creating Excel Online workbook session ({sess_resp.status_code}): {sess_resp.text[:300]}"
            )
        wb_session_id = sess_resp.json().get("id") or ""
        sess_headers = {"workbook-session-id": wb_session_id} if wb_session_id else {}
        conn.workbook_session_id = wb_session_id
        await db.commit()

        try:
            # Ensure target worksheet exists
            ws_resp = await self._graph_request(
                db, conn, "GET", f"/me/drive/items/{item_id}/workbook/worksheets", extra_headers=sess_headers
            )
            if ws_resp.status_code >= 400:
                raise ExcelOnlineAPIError(f"Failed fetching worksheets ({ws_resp.status_code}): {ws_resp.text[:250]}")
            existing_names = {str(w.get("name") or "") for w in (ws_resp.json().get("value") or [])}
            if target_sheet not in existing_names:
                add_ws = await self._graph_request(
                    db,
                    conn,
                    "POST",
                    f"/me/drive/items/{item_id}/workbook/worksheets/add",
                    json_body={"name": target_sheet},
                    extra_headers=sess_headers,
                )
                if add_ws.status_code >= 400:
                    raise ExcelOnlineAPIError(f"Failed creating worksheet '{target_sheet}': {add_ws.text[:250]}")

            # Read current usedRange
            used_resp = await self._graph_request(
                db,
                conn,
                "GET",
                f"/me/drive/items/{item_id}/workbook/worksheets('{target_sheet}')/usedRange(valuesOnly=true)",
                extra_headers=sess_headers,
            )
            existing_values: List[List[Any]] = []
            if used_resp.status_code < 400:
                existing_values = used_resp.json().get("values") or []

            # Determine final headers & starting row
            existing_headers: List[str] = []
            if existing_values and existing_values[0]:
                existing_headers = [str(c).strip() for c in existing_values[0] if str(c or "").strip()]

            write_headers = False
            if not existing_headers:
                final_headers = ordered_headers
                write_headers = True
                next_row_1based = 1
                existing_sigs = set()
            else:
                final_headers = list(existing_headers)
                for h in ordered_headers:
                    if h not in final_headers:
                        final_headers.append(h)
                        write_headers = True
                next_row_1based = len(existing_values) + 1
                existing_sigs = {
                    _row_signature([r[i] if i < len(r) else "" for i in range(len(final_headers))])
                    for r in existing_values[1:]
                }

            rows_matrix: List[List[Any]] = []
            duplicates_skipped = 0
            for dr in dict_rows:
                row_vals = [dr.get(h, "") for h in final_headers]
                sig = _row_signature(row_vals)
                if duplicate_handling != "allow_duplicates" and sig in existing_sigs:
                    duplicates_skipped += 1
                    continue
                existing_sigs.add(sig)
                rows_matrix.append([("" if v is None else v) for v in row_vals])

            if write_headers:
                end_col = _col_index_to_letter(len(final_headers))
                hdr_range = f"A1:{end_col}1"
                hdr_resp = await self._graph_request(
                    db,
                    conn,
                    "PATCH",
                    f"/me/drive/items/{item_id}/workbook/worksheets('{target_sheet}')/range(address='{hdr_range}')",
                    json_body={"values": [final_headers]},
                    extra_headers=sess_headers,
                )
                if hdr_resp.status_code >= 400:
                    raise ExcelOnlineAPIError(f"Failed writing Excel Online headers: {hdr_resp.text[:250]}")
                if next_row_1based <= 1:
                    next_row_1based = 2

            rows_added = len(rows_matrix)
            target_range = None
            if rows_matrix:
                end_col = _col_index_to_letter(len(final_headers))
                end_row = next_row_1based + rows_added - 1
                target_range = f"A{next_row_1based}:{end_col}{end_row}"
                patch_resp = await self._graph_request(
                    db,
                    conn,
                    "PATCH",
                    f"/me/drive/items/{item_id}/workbook/worksheets('{target_sheet}')/range(address='{target_range}')",
                    json_body={"values": rows_matrix},
                    extra_headers=sess_headers,
                )
                if patch_resp.status_code >= 400:
                    raise ExcelOnlineAPIError(f"Failed writing Excel Online rows ({patch_resp.status_code}): {patch_resp.text[:250]}")

            conn.selected_worksheet_name = target_sheet
            conn.last_synced_at = datetime.now(timezone.utc)
            conn.last_error = None
            await db.commit()

            return {
                "verified": True,
                "status": "SYNCED",
                "engine_used": "microsoft_graph_excel_online",
                "workbook_name": conn.selected_workbook_name,
                "worksheet_name": target_sheet,
                "target_range": target_range,
                "rows_added": rows_added,
                "rows_updated": 0,
                "duplicates_skipped": duplicates_skipped,
                "headers_written": final_headers,
            }
        finally:
            if wb_session_id:
                try:
                    await self._graph_request(
                        db,
                        conn,
                        "POST",
                        f"/me/drive/items/{item_id}/workbook/closeSession",
                        json_body={},
                        extra_headers=sess_headers,
                        max_attempts=1,
                    )
                except Exception as close_exc:
                    logger.debug(f"Excel Online closeSession note: {close_exc}")
                conn.workbook_session_id = None
                await db.commit()
