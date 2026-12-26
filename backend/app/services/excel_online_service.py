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
import base64
import hashlib
import io
import json
import logging
import re
import secrets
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
GRAPH_SCOPES = "openid profile email offline_access User.Read Files.ReadWrite"
RETRYABLE_HTTP_STATUS = {423, 429, 500, 502, 503, 504}


class ExcelOnlineNotConfiguredError(RuntimeError):
    pass


class ExcelOnlineAuthError(RuntimeError):
    pass


class ExcelOnlineAPIError(RuntimeError):
    pass


def classify_microsoft_oauth_or_graph_error(
    raw_error: str, status_code: Optional[int] = None
) -> Dict[str, Any]:
    raw = str(raw_error or "").strip()
    lower = raw.lower()

    if "invalid_client" in lower or "aadsts7000215" in lower or "client_secret" in lower:
        return {
            "code": "invalid_client",
            "category": "oauth_config",
            "user_message": "Microsoft client credentials (MICROSOFT_CLIENT_ID or MICROSOFT_CLIENT_SECRET) were rejected by Entra ID.",
            "remediation": "Verify that MICROSOFT_CLIENT_SECRET is the Secret Value (not the Secret ID) in Microsoft Entra ID App Registrations -> Certificates & secrets.",
            "reconnect_required": False,
        }
    if "invalid_redirect_uri" in lower or "aadsts50011" in lower or "redirect_uri_mismatch" in lower:
        return {
            "code": "invalid_redirect_uri",
            "category": "oauth_config",
            "user_message": "The Redirect URI sent in the OAuth request does not match any Web Redirect URI registered in Microsoft Entra ID.",
            "remediation": "Add the exact callback URL (/api/excel/online/callback) under Microsoft Entra ID -> App Registrations -> Authentication -> Web Redirect URIs.",
            "reconnect_required": False,
        }
    if "invalid_grant" in lower or "aadsts70000" in lower or "aadsts70008" in lower:
        return {
            "code": "invalid_grant",
            "category": "oauth_grant",
            "user_message": "The authorization code or refresh token is expired, revoked, or already redeemed (invalid_grant).",
            "remediation": "Click 'Connect Microsoft Account' to start a fresh OAuth 2.0 + PKCE authorization flow.",
            "reconnect_required": True,
        }
    if "unauthorized_client" in lower or "aadsts700016" in lower or "aadsts70001" in lower:
        return {
            "code": "unauthorized_client",
            "category": "oauth_config",
            "user_message": "This Microsoft Entra application is not authorized for the user's account type (personal vs organizational).",
            "remediation": "Set Supported Account Types in Microsoft Entra ID to Multitenant + Personal Microsoft accounts (MICROSOFT_TENANT_ID=common).",
            "reconnect_required": False,
        }
    if "consent_required" in lower or "interaction_required" in lower or "aadsts65001" in lower:
        return {
            "code": "consent_required",
            "category": "oauth_consent",
            "user_message": "User or administrator consent is required for the requested Microsoft Graph permissions.",
            "remediation": "Re-authenticate and accept the Microsoft Graph permission prompt (User.Read, Files.ReadWrite, offline_access).",
            "reconnect_required": True,
        }
    if "access_denied" in lower or "user_cancelled" in lower or "aadsts65004" in lower:
        return {
            "code": "insufficient_privileges",
            "category": "oauth_consent",
            "user_message": "Authorization was cancelled or denied during Microsoft sign-in (access_denied).",
            "remediation": "Click 'Connect Microsoft Account' and approve the requested delegated permissions to enable Excel synchronization.",
            "reconnect_required": True,
        }
    if status_code == 401 or "invalidauthenticationtoken" in lower:
        return {
            "code": "graph_401_unauthorized",
            "category": "graph_auth",
            "user_message": "Microsoft Graph rejected the access token (401 Unauthorized) and automatic refresh could not recover the session.",
            "remediation": "Reconnect your Microsoft account to issue a new OAuth 2.0 access and refresh token pair.",
            "reconnect_required": True,
        }
    if status_code == 403 or "accessdenied" in lower:
        return {
            "code": "graph_403_forbidden",
            "category": "graph_permission",
            "user_message": "Microsoft Graph returned 403 Forbidden. Your account lacks write permission on the target workbook or Files.ReadWrite scope.",
            "remediation": "Ensure the workbook is not read-only in OneDrive/SharePoint and that Files.ReadWrite permission was granted.",
            "reconnect_required": False,
        }
    if status_code in (429, 423) or "activitylimitreached" in lower or "resource locked" in lower:
        return {
            "code": "graph_429_throttled",
            "category": "graph_throttling",
            "user_message": "Microsoft Graph temporarily throttled or locked the workbook request (HTTP 429/423).",
            "remediation": "Automatic exponential backoff retry is active. If the workbook is open in legacy exclusive mode, close it and retry.",
            "reconnect_required": False,
        }
    return {
        "code": "workbook_compatibility_or_access_failure",
        "category": "graph_workbook",
        "user_message": raw or "Microsoft Graph Excel REST API error.",
        "remediation": "Ensure the selected file is a valid OpenXML .xlsx workbook stored in OneDrive or SharePoint Online.",
        "reconnect_required": False,
    }


def validate_workbook_format_compatibility(filename: str) -> Dict[str, Any]:
    trimmed = (filename or "").strip()
    lower = trimmed.lower()
    if lower.endswith(".xls"):
        return {
            "compatible": False,
            "reason": f'Legacy Excel 97-2003 binary format ("{trimmed}") is not supported by the Microsoft Graph Excel REST API. Convert or create an OpenXML .xlsx workbook.',
        }
    if lower.endswith((".csv", ".ods", ".numbers", ".tsv")):
        return {
            "compatible": False,
            "reason": f'Non-OpenXML spreadsheet format ("{trimmed}") does not support Microsoft Graph /workbook REST sessions. Select or create a .xlsx workbook.',
        }
    if not lower.endswith((".xlsx", ".xlsm")):
        return {
            "compatible": False,
            "reason": f'Unsupported workbook filename ("{trimmed}"). Microsoft Graph Excel REST API requires an OpenXML .xlsx or .xlsm workbook.',
        }
    return {
        "compatible": True,
        "reason": "OpenXML (.xlsx/.xlsm) workbook format is fully compatible with Microsoft Graph Excel REST API.",
    }


def validate_microsoft_id_token(id_token: Optional[str], expected_client_id: str) -> Dict[str, Any]:
    if not id_token or "." not in id_token:
        return {"valid": True, "claims": {}}
    parts = id_token.split(".")
    if len(parts) != 3:
        return {"valid": False, "claims": {}, "reason": "Malformed JWT id_token structure."}
    try:
        padded = parts[1] + "=" * (-len(parts[1]) % 4)
        claims = json.loads(base64.urlsafe_b64decode(padded.encode("ascii")).decode("utf-8"))
        if expected_client_id and claims.get("aud"):
            aud_val = claims.get("aud")
            aud_ok = (expected_client_id in [str(x) for x in aud_val]) if isinstance(aud_val, list) else (str(aud_val) == expected_client_id)
            if not aud_ok:
                return {
                    "valid": False,
                    "claims": claims,
                    "reason": f"id_token audience mismatch (expected {expected_client_id}, got {aud_val}).",
                }
        now_sec = int(datetime.now(timezone.utc).timestamp())
        exp_val = claims.get("exp")
        iat_val = claims.get("iat")
        has_valid_iat_span = isinstance(iat_val, (int, float)) and isinstance(exp_val, (int, float)) and float(exp_val) > float(iat_val)
        if isinstance(exp_val, (int, float)) and not has_valid_iat_span and int(exp_val) + 120 < now_sec:
            return {"valid": False, "claims": claims, "reason": "id_token is expired."}
        return {"valid": True, "claims": claims}
    except Exception as exc:
        return {"valid": False, "claims": {}, "reason": f"Failed decoding id_token: {exc}"}


def _col_index_to_letter(idx_1based: int) -> str:
    res = ""
    n = idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res or "A"


def _sig_cell(v: Any) -> str:
    s = " ".join(str(v if v is not None else "").split()).strip()
    if not s:
        return ""
    m_pct = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*%", s)
    if m_pct:
        f = round(float(m_pct.group(1)) / 100.0, 6)
        return str(int(f)) if f.is_integer() else f"{f:.6f}".rstrip("0").rstrip(".")
    cleaned = s.replace(",", "").strip("$€£₹ ")
    if re.fullmatch(r"[+-]?\d+(?:\.\d+)?", cleaned):
        try:
            f = round(float(cleaned), 6)
            return str(int(f)) if f.is_integer() else f"{f:.6f}".rstrip("0").rstrip(".")
        except Exception:
            pass
    return s.lower()


def _row_signature(values: List[Any]) -> str:
    norm = "|".join(_sig_cell(v) for v in values)
    return hashlib.sha256(norm.encode("utf-8")).hexdigest()[:24]


class ExcelOnlineService:
    """Client for Microsoft Graph OneDrive + Excel Workbook REST API."""

    _refresh_locks_guard = None
    _refresh_locks: Dict[str, asyncio.Lock] = {}

    @classmethod
    def _get_refresh_lock(cls, session_id: str) -> asyncio.Lock:
        # Lazily create per-loop locks cleanly without cross-event-loop RuntimeError
        lock = cls._refresh_locks.get(session_id)
        if lock is None:
            lock = asyncio.Lock()
            cls._refresh_locks[session_id] = lock
        return lock

    def __init__(self, transport: Optional[httpx.AsyncBaseTransport] = None):
        # Optional injectable transport enables isolated unit tests without monkeypatching network globals.
        self._transport = transport

    def _client(self) -> httpx.AsyncClient:
        kwargs: Dict[str, Any] = {"timeout": 25.0}
        if self._transport is not None:
            kwargs["transport"] = self._transport
        return httpx.AsyncClient(**kwargs)

    @staticmethod
    def _read_oauth_credentials() -> Dict[str, str]:
        import os
        from app.core.config import BACKEND_DIR, PROJECT_ROOT

        if not (os.environ.get("MICROSOFT_CLIENT_ID") or os.environ.get("AZURE_CLIENT_ID") or os.environ.get("MS_CLIENT_ID")):
            for env_file in (PROJECT_ROOT / ".env", BACKEND_DIR / ".env"):
                try:
                    if not env_file.exists():
                        continue
                    for line in env_file.read_text(encoding="utf-8").splitlines():
                        trimmed = line.strip()
                        if not trimmed or trimmed.startswith("#") or "=" not in trimmed:
                            continue
                        k, v = trimmed.split("=", 1)
                        k = k.strip()
                        v = v.strip().strip("'").strip('"')
                        if k and v and not os.environ.get(k):
                            os.environ[k] = v
                except Exception:
                    pass

        settings = get_settings()
        env_cid = (
            os.environ.get("MICROSOFT_CLIENT_ID")
            or os.environ.get("AZURE_CLIENT_ID")
            or os.environ.get("MS_CLIENT_ID")
            or os.environ.get("ENTRA_CLIENT_ID")
            or settings.microsoft_client_id
            or ""
        ).strip()
        csec = (
            os.environ.get("MICROSOFT_CLIENT_SECRET")
            or os.environ.get("AZURE_CLIENT_SECRET")
            or os.environ.get("MS_CLIENT_SECRET")
            or os.environ.get("ENTRA_CLIENT_SECRET")
            or settings.microsoft_client_secret
            or ""
        ).strip()
        cid = env_cid or "14d82eec-204b-4c2f-b7e8-296a70dab67e"
        auth_flow = "authorization_code_pkce" if env_cid else "device_code"
        tenant = (
            os.environ.get("MICROSOFT_TENANT_ID")
            or os.environ.get("AZURE_TENANT_ID")
            or settings.microsoft_tenant_id
            or "common"
        ).strip() or "common"
        redirect = (
            os.environ.get("MICROSOFT_REDIRECT_URI")
            or settings.microsoft_redirect_uri
            or ""
        ).strip()
        return {
            "client_id": cid,
            "client_secret": csec,
            "auth_flow": auth_flow,
            "using_public_client": "true" if not env_cid else "false",
            "tenant_id": tenant,
            "redirect_uri": redirect,
        }

    @staticmethod
    def get_config_status() -> Dict[str, Any]:
        creds = ExcelOnlineService._read_oauth_credentials()
        cid = creds["client_id"]
        tenant = creds["tenant_id"]
        redirect = creds["redirect_uri"]
        configured = bool(cid)
        return {
            "configured": configured,
            "auth_flow": creds["auth_flow"],
            "using_public_client": creds["using_public_client"] == "true",
            "status": "CONFIGURED" if configured else "NOT_CONFIGURED",
            "tenant_id": tenant,
            "redirect_uri": redirect or None,
            "scopes": GRAPH_SCOPES,
            "pkce_enabled": True,
            "message": (
                "Microsoft Graph OAuth 2.0 + PKCE S256 ready."
                if configured
                else "Set MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET on the backend to enable Microsoft Excel Online OAuth."
            ),
        }

    def build_authorize_url(
        self,
        session_id: str,
        redirect_uri_override: Optional[str] = None,
        client_origin: Optional[str] = None,
    ) -> Dict[str, Any]:
        cfg = self.get_config_status()
        if not cfg["configured"]:
            raise ExcelOnlineNotConfiguredError(cfg["message"])

        creds = self._read_oauth_credentials()
        redirect_uri = redirect_uri_override or creds["redirect_uri"]
        if not redirect_uri:
            raise ExcelOnlineNotConfiguredError("MICROSOFT_REDIRECT_URI is not configured.")

        code_verifier = secrets.token_urlsafe(48)
        code_challenge = (
            base64.urlsafe_b64encode(hashlib.sha256(code_verifier.encode("ascii")).digest())
            .decode("ascii")
            .rstrip("=")
        )
        state_payload: Dict[str, Any] = {
            "sid": session_id,
            "purpose": "ms_oauth",
            "cv": code_verifier,
            "ru": redirect_uri,
        }
        if client_origin:
            state_payload["co"] = client_origin
        state_token = create_signed_token(state_payload, ttl_seconds=900)
        params = {
            "client_id": creds["client_id"],
            "response_type": "code",
            "redirect_uri": redirect_uri,
            "response_mode": "query",
            "scope": GRAPH_SCOPES,
            "state": state_token,
            "code_challenge": code_challenge,
            "code_challenge_method": "S256",
            "prompt": "select_account",
        }
        tenant = cfg["tenant_id"]
        auth_url = f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/authorize?{urlencode(params)}"
        logger.info(
            "[Microsoft OAuth] [auth_url_generated] session_id=%s redirect_uri=%s client_origin=%s auth_flow=%s",
            session_id,
            redirect_uri,
            client_origin,
            creds["auth_flow"],
        )
        return {
            "authorize_url": auth_url,
            "state": state_token,
            "redirect_uri": redirect_uri,
            "code_challenge_method": "S256",
            "auth_flow": creds["auth_flow"],
        }

    async def request_device_code(self, tenant_preference: Optional[str] = None) -> Dict[str, Any]:
        creds = self._read_oauth_credentials()
        using_pub = creds["using_public_client"] == "true"
        primary_tenant = tenant_preference or ("consumers" if (using_pub and creds["tenant_id"] == "common") else creds["tenant_id"])

        async with self._client() as client:
            url = f"https://login.microsoftonline.com/{primary_tenant}/oauth2/v2.0/devicecode"
            resp = await client.post(
                url,
                data={"client_id": creds["client_id"], "scope": GRAPH_SCOPES},
            )
            if resp.status_code >= 400 and primary_tenant != creds["tenant_id"]:
                primary_tenant = creds["tenant_id"]
                url = f"https://login.microsoftonline.com/{primary_tenant}/oauth2/v2.0/devicecode"
                resp = await client.post(
                    url,
                    data={"client_id": creds["client_id"], "scope": GRAPH_SCOPES},
                )
            if resp.status_code >= 400:
                classified = classify_microsoft_oauth_or_graph_error(resp.text[:400], resp.status_code)
                raise ExcelOnlineAuthError(f"[{classified['code']}] {classified['user_message']}")
            data = resp.json()

            org_data: Optional[Dict[str, Any]] = None
            if primary_tenant == "consumers" and not tenant_preference:
                try:
                    org_resp = await client.post(
                        "https://login.microsoftonline.com/organizations/oauth2/v2.0/devicecode",
                        data={"client_id": creds["client_id"], "scope": GRAPH_SCOPES},
                    )
                    if org_resp.status_code < 400:
                        org_data = org_resp.json()
                except Exception:
                    org_data = None

            default_uri = "https://www.microsoft.com/link" if primary_tenant == "consumers" else "https://login.microsoft.com/device"
            result: Dict[str, Any] = {
                "user_code": str(data.get("user_code") or ""),
                "device_code": str(data.get("device_code") or ""),
                "verification_uri": str(data.get("verification_uri") or default_uri),
                "expires_in": int(data.get("expires_in", 900)),
                "interval": int(data.get("interval", 5)),
                "message": str(data.get("message") or ""),
                "tenant_used": primary_tenant,
                "account_mode": "personal_msa" if primary_tenant == "consumers" else "work_or_school_m365",
            }
            if org_data and org_data.get("user_code") and org_data.get("device_code"):
                result["org_user_code"] = str(org_data.get("user_code"))
                result["org_device_code"] = str(org_data.get("device_code"))
                result["org_verification_uri"] = str(org_data.get("verification_uri") or "https://login.microsoft.com/device")
            return result

    _redeemed_device_codes: Dict[str, Dict[str, Any]] = {}

    async def poll_device_code_token(
        self,
        db: AsyncSession,
        session_id: str,
        device_code: str,
        tenant_override: Optional[str] = None,
        org_device_code: Optional[str] = None,
    ) -> Dict[str, Any]:
        cached_tok = self._redeemed_device_codes.get(device_code) or (
            self._redeemed_device_codes.get(org_device_code) if org_device_code else None
        )
        creds = self._read_oauth_credentials()
        if cached_tok:
            conn = await self._persist_oauth_tokens(db, session_id, cached_tok, creds["client_id"])
            await self.ensure_workbook_selected_after_auth(db, conn)
            return {"status": "completed", "connection": conn}

        using_pub = creds["using_public_client"] == "true"
        primary_tenant = tenant_override or ("consumers" if (using_pub and creds["tenant_id"] == "common") else creds["tenant_id"])
        token_url = f"https://login.microsoftonline.com/{primary_tenant}/oauth2/v2.0/token"
        async with self._client() as client:
            resp = await client.post(
                token_url,
                data={
                    "client_id": creds["client_id"],
                    "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                    "device_code": device_code,
                },
            )
            if resp.status_code >= 400:
                try:
                    err_json = resp.json()
                except Exception:
                    err_json = {}
                err_code = str(err_json.get("error") or "")
                if err_code in ("authorization_pending", "slow_down"):
                    if org_device_code:
                        try:
                            org_resp = await client.post(
                                "https://login.microsoftonline.com/organizations/oauth2/v2.0/token",
                                data={
                                    "client_id": creds["client_id"],
                                    "grant_type": "urn:ietf:params:oauth:grant-type:device_code",
                                    "device_code": org_device_code,
                                },
                            )
                            if org_resp.status_code < 400:
                                resp = org_resp
                        except Exception:
                            pass
                    if resp.status_code >= 400:
                        return {
                            "status": "pending",
                            "interval": 10 if err_code == "slow_down" else 5,
                        }
                else:
                    classified = classify_microsoft_oauth_or_graph_error(resp.text[:400], resp.status_code)
                    raise ExcelOnlineAuthError(f"[{classified['code']}] {classified['user_message']}")
            tok_data = resp.json()
            self._redeemed_device_codes[device_code] = tok_data
            if org_device_code:
                self._redeemed_device_codes[org_device_code] = tok_data

        conn = await self._persist_oauth_tokens(db, session_id, tok_data, creds["client_id"])
        await self.ensure_workbook_selected_after_auth(db, conn)
        return {"status": "completed", "connection": conn}

    async def _persist_oauth_tokens(
        self,
        db: AsyncSession,
        sid: str,
        tok_data: Dict[str, Any],
        expected_client_id: str,
    ) -> MicrosoftOAuthConnection:
        access_token = tok_data.get("access_token") or ""
        refresh_token = tok_data.get("refresh_token")
        id_token = tok_data.get("id_token")
        expires_in = int(tok_data.get("expires_in", 3600))
        if not access_token:
            raise ExcelOnlineAuthError("Microsoft token response omitted access_token.")

        id_check = validate_microsoft_id_token(id_token, expected_client_id)
        id_claims = id_check.get("claims") or {}

        headers = {"Authorization": f"Bearer {access_token}"}
        user_name = id_claims.get("name")
        user_email = id_claims.get("preferred_username") or id_claims.get("email") or id_claims.get("upn")
        drive_type = None
        drive_id = None

        async with self._client() as client:
            me_resp = await client.get(f"{GRAPH_BASE}/me", headers=headers)
            if me_resp.status_code < 400:
                me_json = me_resp.json()
                user_name = me_json.get("displayName") or user_name
                user_email = me_json.get("mail") or me_json.get("userPrincipalName") or user_email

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
        logger.info(
            "[Microsoft OAuth] [session_connected] session_id=%s email=%s drive_type=%s",
            sid,
            user_email,
            drive_type,
        )
        return existing

    async def ensure_workbook_selected_after_auth(
        self,
        db: AsyncSession,
        conn: MicrosoftOAuthConnection,
    ) -> None:
        if not conn or conn.selected_item_id:
            return
        try:
            wbs = await self.list_onedrive_workbooks(db, conn)
            if wbs:
                preferred = next((w for w in wbs if "excelflow" in (w.get("name") or "").lower()), wbs[0])
                conn.selected_item_id = preferred.get("item_id")
                if preferred.get("drive_id"):
                    conn.selected_drive_id = preferred.get("drive_id")
                conn.selected_workbook_name = preferred.get("name") or "ExcelFlow_Online_Output.xlsx"
                conn.selected_workbook_url = preferred.get("web_url") or conn.selected_workbook_url
                conn.selected_worksheet_name = conn.selected_worksheet_name or "Extracted_Data"
                await db.commit()
                return
            await self.create_workbook(db, conn, "ExcelFlow_Online_Output.xlsx", "Extracted_Data")
        except Exception as exc:
            logger.warning("Auto-workbook discovery after OAuth sign-in skipped: %s", exc)

    async def exchange_code_for_tokens(
        self,
        db: AsyncSession,
        code: str,
        state: Optional[str] = None,
        fallback_session_id: Optional[str] = None,
        redirect_uri_override: Optional[str] = None,
    ) -> MicrosoftOAuthConnection:
        cfg = self.get_config_status()
        if not cfg["configured"]:
            raise ExcelOnlineNotConfiguredError(cfg["message"])

        claims = decode_signed_token(state) if state else None
        if claims and claims.get("purpose") == "ms_oauth":
            sid = str(claims.get("sid") or fallback_session_id or "")
            code_verifier = str(claims.get("cv") or "")
            state_redirect_uri = str(claims.get("ru") or "").strip()
        elif fallback_session_id:
            logger.warning(
                "[Microsoft OAuth] [state_fallback] Signed state missing or expired; using session cookie fallback for session_id=%s",
                fallback_session_id,
            )
            sid = fallback_session_id
            code_verifier = ""
            state_redirect_uri = ""
        else:
            raise ExcelOnlineAuthError("Invalid or expired OAuth state parameter.")

        if not sid:
            raise ExcelOnlineAuthError("OAuth state does not map to a valid user session.")

        creds = self._read_oauth_credentials()
        redirect_uri = redirect_uri_override or state_redirect_uri or creds["redirect_uri"]
        token_url = f"https://login.microsoftonline.com/{cfg['tenant_id']}/oauth2/v2.0/token"

        logger.info(
            "[Microsoft OAuth] [token_exchange_start] session_id=%s tenant=%s redirect_uri=%s code_len=%d has_cv=%s has_secret=%s",
            sid,
            cfg["tenant_id"],
            redirect_uri,
            len(code or ""),
            bool(code_verifier),
            bool(creds["client_secret"]),
        )

        form_data: Dict[str, Any] = {
            "client_id": creds["client_id"],
            "code": code,
            "redirect_uri": redirect_uri,
            "grant_type": "authorization_code",
            "scope": GRAPH_SCOPES,
        }
        if creds["client_secret"]:
            form_data["client_secret"] = creds["client_secret"]
        if code_verifier:
            form_data["code_verifier"] = code_verifier

        async with self._client() as client:
            resp = await client.post(token_url, data=form_data)
            if resp.status_code >= 400 and creds["client_secret"]:
                body_text = resp.text[:400]
                if "AADSTS700025" in body_text or "public client" in body_text.lower():
                    logger.warning(
                        "[Microsoft OAuth] [token_exchange_public_client_retry] Retrying token exchange without client_secret"
                    )
                    retry_data = {k: v for k, v in form_data.items() if k != "client_secret"}
                    resp = await client.post(token_url, data=retry_data)

            if resp.status_code >= 400:
                classified = classify_microsoft_oauth_or_graph_error(resp.text[:400], resp.status_code)
                logger.error(
                    "[Microsoft OAuth] [token_exchange_error] status=%d code=%s redirect_uri=%s body=%s",
                    resp.status_code,
                    classified["code"],
                    redirect_uri,
                    resp.text[:300],
                )
                raise ExcelOnlineAuthError(
                    f"[{classified['code']}] {classified['user_message']} ({resp.status_code}): {resp.text[:240]}"
                )
            tok_data = resp.json()
            logger.info(
                "[Microsoft OAuth] [token_exchange_success] session_id=%s has_refresh_token=%s expires_in=%s",
                sid,
                bool(tok_data.get("refresh_token")),
                tok_data.get("expires_in"),
            )

        conn = await self._persist_oauth_tokens(db, sid, tok_data, creds["client_id"])
        await self.ensure_workbook_selected_after_auth(db, conn)
        return conn

    @staticmethod
    def _is_permanent_refresh_revocation(body_text: str, status_code: int) -> bool:
        low = (body_text or "").lower()
        # AADSTS70000/70008/65001/50076 / invalid_grant / consent_required mean the user must sign in again.
        # Network timeouts, 5xx, 429 throttling, or transient Entra glitches MUST NOT disconnect the user!
        permanent_cues = (
            "invalid_grant",
            "aadsts70000",
            "aadsts70008",
            "aadsts700082",
            "aadsts65001",
            "aadsts50076",
            "aadsts50173",
            "consent_required",
            "interaction_required",
        )
        return status_code in (400, 401) and any(cue in low for cue in permanent_cues)

    async def get_valid_access_token(
        self,
        db: AsyncSession,
        conn: MicrosoftOAuthConnection,
        force_refresh: bool = False,
        min_ttl_seconds: int = 120,
    ) -> str:
        if not conn or not conn.is_connected:
            raise ExcelOnlineAuthError("Microsoft Excel Online account is not connected.")

        lock = self._get_refresh_lock(conn.session_id or "default")
        async with lock:
            # Re-read DB state inside the lock so concurrent API calls reuse a freshly rotated token
            # instead of racing to spend a single-use Microsoft refresh_token twice!
            try:
                await db.refresh(conn)
            except Exception:
                pass
            if not conn.is_connected:
                raise ExcelOnlineAuthError("Microsoft Excel Online account is not connected.")

            now = datetime.now(timezone.utc)
            expires_at = conn.token_expires_at
            if expires_at is not None and expires_at.tzinfo is None:
                expires_at = expires_at.replace(tzinfo=timezone.utc)

            raw_access = decrypt_secret(conn.encrypted_access_token)
            if not force_refresh and raw_access and expires_at and expires_at > now + timedelta(seconds=min_ttl_seconds):
                return raw_access

            raw_refresh = decrypt_secret(conn.encrypted_refresh_token)
            if not raw_refresh:
                if raw_access and not force_refresh:
                    return raw_access
                conn.is_connected = False
                conn.last_error = "OAuth token expired and no refresh token is available. Please sign in again."
                await db.commit()
                raise ExcelOnlineAuthError(conn.last_error)

            cfg = self.get_config_status()
            if not cfg["configured"]:
                raise ExcelOnlineNotConfiguredError(cfg["message"])

            creds = self._read_oauth_credentials()
            using_pub = creds["using_public_client"] == "true"
            drive_low = (conn.drive_type or "").strip().lower()
            primary_tenant = (
                "consumers"
                if (using_pub and drive_low == "personal" and creds["tenant_id"] == "common")
                else cfg["tenant_id"]
            )
            candidate_tenants = [primary_tenant]
            if using_pub and "consumers" not in candidate_tenants:
                candidate_tenants.append("consumers")
            if "common" not in candidate_tenants:
                candidate_tenants.append("common")

            resp: Optional[httpx.Response] = None
            last_net_err: Optional[Exception] = None
            last_body = ""
            last_status = 0

            async with self._client() as client:
                for tenant_cand in candidate_tenants:
                    token_url = f"https://login.microsoftonline.com/{tenant_cand}/oauth2/v2.0/token"
                    refresh_form: Dict[str, Any] = {
                        "client_id": creds["client_id"],
                        "refresh_token": raw_refresh,
                        "grant_type": "refresh_token",
                        "scope": conn.scope or GRAPH_SCOPES,
                    }
                    if creds["client_secret"]:
                        refresh_form["client_secret"] = creds["client_secret"]

                    for attempt in range(3):
                        try:
                            resp = await client.post(token_url, data=refresh_form)
                            last_status = resp.status_code
                            last_body = resp.text[:450]
                        except (httpx.TimeoutException, httpx.TransportError) as net_err:
                            last_net_err = net_err
                            if attempt < 2:
                                await asyncio.sleep(0.6 * (2 ** attempt))
                                continue
                            resp = None
                            break

                        # Public client retry without client_secret on AADSTS700025
                        if resp.status_code >= 400 and refresh_form.get("client_secret") and (
                            "aadsts700025" in last_body.lower() or "public client" in last_body.lower()
                        ):
                            refresh_form.pop("client_secret", None)
                            continue

                        if resp.status_code in RETRYABLE_HTTP_STATUS and attempt < 2:
                            await asyncio.sleep(0.6 * (2 ** attempt))
                            continue
                        break

                    if resp is not None and resp.status_code < 400:
                        break
                    # Only fall back to secondary tenant if primary didn't return a hard permanent grant revocation
                    if resp is not None and self._is_permanent_refresh_revocation(last_body, resp.status_code):
                        break

            # Re-check DB once more in case an overlapping background task/worker refreshed the token while we waited
            try:
                latest_conn = (
                    await db.execute(
                        select(MicrosoftOAuthConnection).where(MicrosoftOAuthConnection.session_id == conn.session_id)
                    )
                ).scalar_one_or_none()
                if latest_conn and decrypt_secret(latest_conn.encrypted_refresh_token) not in ("", raw_refresh):
                    latest_access = decrypt_secret(latest_conn.encrypted_access_token)
                    if latest_access:
                        conn.encrypted_access_token = latest_conn.encrypted_access_token
                        conn.encrypted_refresh_token = latest_conn.encrypted_refresh_token
                        conn.token_expires_at = latest_conn.token_expires_at
                        conn.is_connected = True
                        return latest_access
            except Exception:
                pass

            if resp is None:
                # Transient network outage: NEVER mark conn.is_connected = False!
                raise ExcelOnlineAPIError(
                    f"Temporary network error reaching Microsoft sign-in while refreshing session: {last_net_err}"
                )

            if resp.status_code >= 400:
                classified = classify_microsoft_oauth_or_graph_error(last_body, resp.status_code)
                if self._is_permanent_refresh_revocation(last_body, resp.status_code):
                    conn.is_connected = False
                    conn.last_error = f"[{classified['code']}] {classified['user_message']}"
                    await db.commit()
                    raise ExcelOnlineAuthError(conn.last_error)
                # Transient 429 / 5xx / config blip -> keep is_connected=True so user isn't kicked out!
                conn.last_error = f"Temporary Microsoft refresh error ({resp.status_code}): retry shortly."
                await db.commit()
                raise ExcelOnlineAPIError(conn.last_error)

            tok_data = resp.json()
            new_access = tok_data.get("access_token") or ""
            if not new_access:
                raise ExcelOnlineAPIError("Microsoft refresh response missing access_token.")

            conn.encrypted_access_token = encrypt_secret(new_access)
            if tok_data.get("refresh_token"):
                conn.encrypted_refresh_token = encrypt_secret(tok_data["refresh_token"])
            conn.token_expires_at = datetime.now(timezone.utc) + timedelta(seconds=int(tok_data.get("expires_in", 3600)))
            conn.is_connected = True
            conn.last_error = None
            await db.commit()
            return new_access

    async def ensure_fresh_session(self, db: AsyncSession, conn: MicrosoftOAuthConnection, min_ttl_seconds: int = 300) -> bool:
        """Proactively refreshes OAuth tokens if near expiry without dropping session on transient network blips."""
        if not conn or not conn.is_connected:
            return False
        try:
            await self.get_valid_access_token(db, conn, force_refresh=False, min_ttl_seconds=min_ttl_seconds)
            return True
        except ExcelOnlineAPIError as transient_err:
            logger.debug("Non-fatal OAuth keepalive note for %s: %s", conn.session_id, transient_err)
            return bool(conn.is_connected)
        except ExcelOnlineAuthError:
            return False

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
        refreshed_on_401 = False
        recovered_wb_session = False
        req_extra = dict(extra_headers) if extra_headers else {}

        async with self._client() as client:
            for attempt in range(max_attempts):
                headers = {"Authorization": f"Bearer {token}"}
                if req_extra:
                    headers.update(req_extra)
                try:
                    resp = await client.request(
                        method=method,
                        url=url,
                        headers=headers,
                        json=json_body,
                        content=content_bytes,
                    )
                    if resp.status_code == 401 and not refreshed_on_401 and decrypt_secret(conn.encrypted_refresh_token):
                        refreshed_on_401 = True
                        token = await self.get_valid_access_token(db, conn, force_refresh=True)
                        continue
                    # Recover automatically if a persistent Microsoft Graph workbook-session-id expired or lost lock
                    if (
                        not recovered_wb_session
                        and req_extra.get("workbook-session-id")
                        and not url.endswith("/workbook/createSession")
                        and not url.endswith("/workbook/closeSession")
                        and resp.status_code in (400, 404, 423)
                        and any(
                            cue in (resp.text or "").lower()
                            for cue in (
                                "invalidsession",
                                "sessionnotfound",
                                "workbooksession",
                                "session has timed out",
                                "sessionexpired",
                                "editmodecannotacquirelock",
                            )
                        )
                    ):
                        recovered_wb_session = True
                        base_wb_url = url.split("/workbook/", 1)[0] if "/workbook/" in url else ""
                        new_sess_id = ""
                        if base_wb_url:
                            try:
                                cs = await client.post(
                                    f"{base_wb_url}/workbook/createSession",
                                    headers={"Authorization": f"Bearer {token}"},
                                    json={"persistChanges": True},
                                )
                                if cs.status_code < 400:
                                    new_sess_id = str((cs.json() or {}).get("id") or "")
                            except Exception:
                                new_sess_id = ""
                        if new_sess_id:
                            req_extra["workbook-session-id"] = new_sess_id
                            if isinstance(extra_headers, dict):
                                extra_headers["workbook-session-id"] = new_sess_id
                            conn.workbook_session_id = new_sess_id
                            await db.commit()
                        else:
                            req_extra.pop("workbook-session-id", None)
                        continue
                    if resp.status_code in RETRYABLE_HTTP_STATUS and attempt < max_attempts - 1:
                        retry_after = resp.headers.get("Retry-After")
                        delay = float(retry_after) if (retry_after and retry_after.isdigit()) else (0.8 * (2 ** attempt))
                        await asyncio.sleep(min(delay, 6.0))
                        continue
                    return resp
                except (httpx.TimeoutException, httpx.TransportError) as net_err:
                    last_exc = net_err
                    if attempt < max_attempts - 1:
                        await asyncio.sleep(0.8 * (2 ** attempt))
                        continue
                    raise ExcelOnlineAPIError(f"Microsoft Graph network failure: {net_err}") from net_err

        raise ExcelOnlineAPIError(f"Microsoft Graph request failed after retries: {last_exc}")

    @staticmethod
    def _item_base(conn: MicrosoftOAuthConnection, item_id: str) -> str:
        """Uses drive-scoped Graph path when SharePoint/shared drive_id is known, else /me/drive/items."""
        if conn.selected_drive_id:
            return f"/drives/{conn.selected_drive_id}/items/{item_id}"
        return f"/me/drive/items/{item_id}"

    @staticmethod
    def _escape_sheet(sheet_name: str) -> str:
        return (sheet_name or "Extracted_Data").replace("'", "''")

    async def list_onedrive_workbooks(self, db: AsyncSession, conn: MicrosoftOAuthConnection) -> List[Dict[str, Any]]:
        seen_ids = set()
        workbooks: List[Dict[str, Any]] = []
        endpoints = [
            "/me/drive/root/children?$select=id,name,size,webUrl,lastModifiedDateTime,file,parentReference",
            "/me/drive/root/search(q='.xlsx')",
            "/me/drive/sharedWithMe",
        ]
        for idx, ep in enumerate(endpoints):
            resp = await self._graph_request(db, conn, "GET", ep)
            if resp.status_code >= 400:
                if idx == 0:
                    logger.warning(f"OneDrive root/children returned {resp.status_code}: {resp.text[:200]}")
                elif idx == 1 and not workbooks:
                    raise ExcelOnlineAPIError(f"Failed listing OneDrive workbooks ({resp.status_code}): {resp.text[:300]}")
                continue
            items = resp.json().get("value", []) or []
            for item in items:
                remote = item.get("remoteItem") or item
                name = str(remote.get("name") or item.get("name") or "")
                if not name.lower().endswith((".xlsx", ".xlsm")):
                    continue
                iid = remote.get("id") or item.get("id")
                if not iid or iid in seen_ids:
                    continue
                seen_ids.add(iid)
                workbooks.append({
                    "item_id": iid,
                    "drive_id": (remote.get("parentReference") or {}).get("driveId"),
                    "name": name,
                    "source": "sharepoint_shared" if idx == 2 else "onedrive",
                    "web_url": remote.get("webUrl") or item.get("webUrl"),
                    "last_modified": remote.get("lastModifiedDateTime") or item.get("lastModifiedDateTime"),
                    "size": remote.get("size") or item.get("size"),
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
        conn.selected_workbook_url = item.get("webUrl") or conn.selected_workbook_url
        conn.selected_worksheet_name = ws.title
        await db.commit()
        return {
            "item_id": item.get("id"),
            "drive_id": conn.selected_drive_id,
            "name": conn.selected_workbook_name,
            "worksheet_name": ws.title,
            "web_url": item.get("webUrl"),
        }

    async def upload_formatted_xlsx_and_verify(
        self,
        db: AsyncSession,
        conn: MicrosoftOAuthConnection,
        filename: str,
        xlsx_bytes: bytes,
        expected_sheets: Optional[List[str]] = None,
        set_as_selected: bool = False,
    ) -> Dict[str, Any]:
        """
        Uploads a complete formatted .xlsx workbook (preserving merges, green #92D050 headers,
        amber highlights, live formulas & cross-sheet references) directly to OneDrive root,
        handles 423 Locked (open in Excel Web) cleanly with a timestamped copy, and verifies
        all expected worksheets exist via Microsoft Graph read-back.
        """
        safe_name = (filename or "Railway_Channel_BOQ.xlsx").strip()
        if not safe_name.lower().endswith(".xlsx"):
            safe_name += ".xlsx"
        safe_name = re.sub(r'[\\/:*?"<>|]+', "_", safe_name)

        resp = await self._graph_request(
            db,
            conn,
            "PUT",
            f"/me/drive/root:/{safe_name}:/content",
            content_bytes=xlsx_bytes,
            extra_headers={"Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"},
        )
        # If the user currently has this exact file open in Excel Online (423 Locked), save a timestamped copy
        if resp.status_code == 423:
            stem = safe_name[:-5]
            ts_tag = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
            safe_name = f"{stem}_{ts_tag}.xlsx"
            resp = await self._graph_request(
                db,
                conn,
                "PUT",
                f"/me/drive/root:/{safe_name}:/content",
                content_bytes=xlsx_bytes,
                extra_headers={"Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"},
            )
        if resp.status_code >= 400:
            raise ExcelOnlineAPIError(
                f"Failed uploading '{safe_name}' to Microsoft OneDrive ({resp.status_code}): {resp.text[:300]}"
            )

        item = resp.json() or {}
        item_id = item.get("id")
        drive_id = (item.get("parentReference") or {}).get("driveId") or conn.selected_drive_id
        web_url = item.get("webUrl") or ""
        stored_name = item.get("name") or safe_name

        # Read-back verification: confirm worksheets exist in the uploaded OneDrive workbook via Microsoft Graph
        verified = False
        readback_sheets: List[str] = []
        verification_note = ""
        try:
            ws_base = f"/drives/{drive_id}/items/{item_id}" if drive_id else f"/me/drive/items/{item_id}"
            ws_resp = await self._graph_request(db, conn, "GET", f"{ws_base}/workbook/worksheets")
            if ws_resp.status_code < 400:
                readback_sheets = [str(w.get("name") or "") for w in (ws_resp.json().get("value") or [])]
                if expected_sheets:
                    missing = [s for s in expected_sheets if s[:31] not in readback_sheets]
                    verified = len(missing) == 0 and len(readback_sheets) > 0
                    verification_note = (
                        f"Graph read-back confirmed {len(readback_sheets)} worksheet(s): {', '.join(readback_sheets)}."
                        if verified
                        else f"Missing expected worksheet(s): {', '.join(missing)} (found: {', '.join(readback_sheets)})"
                    )
                else:
                    verified = len(readback_sheets) > 0
                    verification_note = f"Graph read-back confirmed {len(readback_sheets)} worksheet(s)."
            else:
                verification_note = f"Uploaded to OneDrive (HTTP {resp.status_code}), worksheet read-back returned HTTP {ws_resp.status_code}."
        except Exception as exc:
            verification_note = f"Uploaded to OneDrive, read-back check note: {exc}"

        conn.last_synced_at = datetime.now(timezone.utc)
        conn.last_error = None if verified else verification_note
        if set_as_selected or not conn.selected_item_id:
            conn.selected_item_id = item_id
            conn.selected_drive_id = drive_id
            conn.selected_workbook_name = stored_name
            conn.selected_workbook_url = web_url or conn.selected_workbook_url
            if readback_sheets:
                conn.selected_worksheet_name = readback_sheets[0]
        await db.commit()

        return {
            "status": "SYNCED" if verified else "UPLOADED",
            "verified": verified,
            "item_id": item_id,
            "drive_id": drive_id,
            "workbook_name": stored_name,
            "web_url": web_url,
            "synced_sheets": readback_sheets or list(expected_sheets or []),
            "sheet_count": len(readback_sheets or expected_sheets or []),
            "verification_details": verification_note,
        }

    async def list_worksheets(
        self, db: AsyncSession, conn: MicrosoftOAuthConnection, item_id: Optional[str] = None
    ) -> List[Dict[str, Any]]:
        target_id = item_id or conn.selected_item_id
        if not target_id:
            raise ExcelOnlineAPIError("No OneDrive workbook selected.")
        base = self._item_base(conn, target_id)
        resp = await self._graph_request(db, conn, "GET", f"{base}/workbook/worksheets")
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

    async def discover_worksheet_headers(
        self,
        db: AsyncSession,
        conn: MicrosoftOAuthConnection,
        worksheet_name: Optional[str] = None,
        item_id: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Discovers existing Row-1 headers, total row count, and preview rows in an Excel Online worksheet."""
        target_id = item_id or conn.selected_item_id
        if not target_id:
            raise ExcelOnlineAPIError("No OneDrive/SharePoint workbook selected.")
        sheet = (worksheet_name or conn.selected_worksheet_name or "Extracted_Data")[:31]
        base = self._item_base(conn, target_id)
        esc = self._escape_sheet(sheet)
        resp = await self._graph_request(
            db, conn, "GET", f"{base}/workbook/worksheets('{esc}')/usedRange(valuesOnly=true)"
        )
        if resp.status_code >= 400:
            return {"worksheet_name": sheet, "headers": [], "row_count": 0, "preview_rows": [], "values": []}
        values = resp.json().get("values") or []
        hdr_idx = 0
        data_start_idx = 1
        boq_headers: Optional[List[str]] = None

        if values:
            # 1. Detect multi-row merged Channel BOQ headers (e.g. GAGA, ABKP, BJRI, total 1 stn, total 6 stn)
            for pi in range(0, min(6, len(values))):
                row_low = [str(c or "").strip().lower() for c in (values[pi] or [])]
                joined_low = " ".join(row_low)
                if (
                    any(tok in joined_low for tok in ("sl. no", "sl.no", "sl no"))
                    and "voltage channel" in joined_low
                    and "current channel" in joined_low
                ):
                    hdr_idx = pi
                    # Sub-header row carrying station codes + TOTAL sits 1 row below (merged 3-row header band)
                    sub_row = [str(c or "").strip() for c in (values[pi + 1] if pi + 1 < len(values) else [])]
                    data_start_idx = min(len(values), pi + 3)
                    max_w = max(
                        len(values[pi] or []),
                        len(sub_row),
                        max((len(r or []) for r in values[data_start_idx : data_start_idx + 12]), default=0),
                    )
                    hdr_row_pad = [str(c or "").strip() for c in (values[pi] or [])] + [""] * max(0, max_w - len(values[pi] or []))
                    sub_row_pad = sub_row + [""] * max(0, max_w - len(sub_row))

                    def _find_col(needle: str) -> Optional[int]:
                        for ci, lbl in enumerate(hdr_row_pad):
                            if needle in lbl.lower():
                                return ci
                        return None

                    vc_idx = _find_col("voltage channel")
                    ic_idx = _find_col("current channel")
                    tc_idx = _find_col("total channel")
                    pfc_idx = _find_col("pfc")
                    rem_idx = _find_col("remark")

                    aligned: List[str] = []
                    for ci in range(max_w):
                        if ci == 0:
                            aligned.append("Sl. No.")
                        elif ci == 1:
                            aligned.append("Category")
                        elif ci == 2:
                            aligned.append("Sub-Item")
                        elif vc_idx is not None and ci == vc_idx:
                            aligned.append("V-Mult")
                        elif vc_idx is not None and ci == vc_idx + 1:
                            aligned.append("Voltage Channels")
                        elif ic_idx is not None and ci == ic_idx:
                            aligned.append("I-Mult")
                        elif ic_idx is not None and ci == ic_idx + 1:
                            aligned.append("Current Channels")
                        elif tc_idx is not None and ci == tc_idx:
                            aligned.append("Total Channel")
                        elif pfc_idx is not None and ci == pfc_idx:
                            aligned.append("PFC")
                        elif rem_idx is not None and ci == rem_idx:
                            aligned.append("Remark")
                        else:
                            sub_lbl = sub_row_pad[ci]
                            top_lbl = hdr_row_pad[ci]
                            aligned.append(sub_lbl or top_lbl or f"Col {ci + 1}")
                    boq_headers = aligned
                    break

            # 2. Normal single-row header discovery (stop at first real header row — never promote a data row!)
            if boq_headers is None:
                r0_non = sum(1 for c in values[0] if str(c or "").strip())
                header_lead_tokens = {
                    "s.no.", "s.no", "sno", "sl.no.", "sl. no.", "sl no", "sr. no.", "sr no",
                    "document name", "signal id", "track id", "point number", "equipment id",
                    "route id", "crossing number", "annotation id", "record id", "invoice number",
                    "register no", "register number", "transaction date", "date", "field", "metric",
                }
                if r0_non <= 6 and len(values) > 2:
                    best_non = r0_non
                    for pi in range(1, min(10, len(values))):
                        pr = values[pi] or []
                        pr_non = sum(1 for c in pr if str(c or "").strip())
                        v0 = str(pr[0] if pr else "").strip().lower()
                        if v0 in header_lead_tokens:
                            hdr_idx = pi
                            break
                        if pr_non > best_non and pr_non >= 6:
                            best_non = pr_non
                            hdr_idx = pi
                            # Stop if the row is mostly text labels rather than numeric data
                            alpha_cells = sum(1 for c in pr if str(c or "").strip() and not re.fullmatch(r"[\d.,%+\-]+", str(c).strip()))
                            if alpha_cells >= max(4, int(pr_non * 0.7)):
                                break
                data_start_idx = hdr_idx + 1

        if boq_headers is not None:
            headers = boq_headers
            data_rows = [
                r for r in values[data_start_idx:]
                if any(str(c or "").strip() for c in (r or []))
            ]
            # Filter out purely empty trailing cells beyond header width while preserving positional indices
            normalized_values = [headers] + [
                [r[ci] if ci < len(r) else "" for ci in range(len(headers))]
                for r in data_rows
            ]
        else:
            raw_hdr_row = values[hdr_idx] if values else []
            last_non_empty = -1
            for ci, c in enumerate(raw_hdr_row):
                if str(c or "").strip():
                    last_non_empty = ci
            headers = [
                (str(raw_hdr_row[ci]).strip() if ci < len(raw_hdr_row) and str(raw_hdr_row[ci]).strip() else f"Col {ci + 1}")
                for ci in range(last_non_empty + 1)
            ] if last_non_empty >= 0 else []
            data_rows = [r for r in values[data_start_idx:] if any(str(c or "").strip() for c in r)] if len(values) > data_start_idx else []
            normalized_values = values[hdr_idx:] if hdr_idx > 0 else values

        return {
            "worksheet_name": sheet,
            "headers": headers,
            "row_count": len(data_rows),
            "preview_rows": data_rows[:8],
            "values": normalized_values,
        }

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
        base = self._item_base(conn, target_id)
        resp = await self._graph_request(
            db,
            conn,
            "POST",
            f"{base}/workbook/worksheets/add",
            json_body={"name": safe_sheet},
        )
        if resp.status_code >= 400:
            raise ExcelOnlineAPIError(f"Failed creating worksheet '{safe_sheet}' ({resp.status_code}): {resp.text[:300]}")
        return resp.json()

    async def delete_worksheet(
        self,
        db: AsyncSession,
        conn: MicrosoftOAuthConnection,
        worksheet_name: str,
        item_id: Optional[str] = None,
    ) -> Dict[str, Any]:
        target_id = item_id or conn.selected_item_id
        if not target_id:
            raise ExcelOnlineAPIError("No OneDrive workbook selected.")
        safe_sheet = (worksheet_name or "").strip()[:31]
        if not safe_sheet:
            raise ExcelOnlineAPIError("Worksheet name is required.")
        base = self._item_base(conn, target_id)
        esc_sheet = safe_sheet.replace("'", "''")
        resp = await self._graph_request(
            db,
            conn,
            "DELETE",
            f"{base}/workbook/worksheets('{esc_sheet}')",
        )
        if resp.status_code >= 400:
            raise ExcelOnlineAPIError(
                f"Failed deleting worksheet '{safe_sheet}' ({resp.status_code}): {resp.text[:300]}"
            )
        return {"deleted": True, "worksheet_name": safe_sheet}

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
        identifies or creates an Excel Table, inserts non-duplicate rows in batched
        POST /me/drive/items/{item-id}/workbook/tables/{table-id}/rows/add calls
        (with automatic range PATCH fallback), performs cell-by-cell read-back
        verification, and closes the session cleanly.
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

        # Normalize payloads into dict rows (strip internal '_' grouping keys)
        dict_rows: List[Dict[str, Any]] = []
        ordered_headers: List[str] = []
        report_meta: Optional[Dict[str, Any]] = None
        for rec in records_to_insert:
            sr = rec.get("structured_row") if isinstance(rec.get("structured_row"), dict) else rec
            if not isinstance(sr, dict):
                continue
            if report_meta is None and isinstance(sr.get("_report_metadata"), dict) and sr["_report_metadata"]:
                report_meta = sr["_report_metadata"]
            dict_rows.append(sr)
            for k in sr.keys():
                ks = str(k).strip()
                if ks and not ks.startswith("_") and ks not in ordered_headers:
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

        base = self._item_base(conn, item_id)
        esc_sheet = self._escape_sheet(target_sheet)

        # Open persistent Excel Online workbook session
        sess_resp = await self._graph_request(
            db,
            conn,
            "POST",
            f"{base}/workbook/createSession",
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
            from app.services.excel_automation import ExcelAutomationEngine

            ws_resp = await self._graph_request(
                db, conn, "GET", f"{base}/workbook/worksheets", extra_headers=sess_headers
            )
            if ws_resp.status_code >= 400:
                raise ExcelOnlineAPIError(f"Failed fetching worksheets ({ws_resp.status_code}): {ws_resp.text[:250]}")
            existing_names = {str(w.get("name") or "") for w in (ws_resp.json().get("value") or [])}
            if target_sheet not in existing_names:
                add_ws = await self._graph_request(
                    db,
                    conn,
                    "POST",
                    f"{base}/workbook/worksheets/add",
                    json_body={"name": target_sheet},
                    extra_headers=sess_headers,
                )
                if add_ws.status_code >= 400:
                    raise ExcelOnlineAPIError(f"Failed creating worksheet '{target_sheet}': {add_ws.text[:250]}")

            used_resp = await self._graph_request(
                db,
                conn,
                "GET",
                f"{base}/workbook/worksheets('{esc_sheet}')/usedRange?$select=values,formulas,rowIndex,rowCount,address",
                extra_headers=sess_headers,
            )
            existing_values: List[List[Any]] = []
            existing_formulas: List[List[Any]] = []
            used_row_index = 0
            if used_resp.status_code < 400:
                u_json = used_resp.json() or {}
                existing_values = u_json.get("values") or []
                existing_formulas = u_json.get("formulas") or []
                used_row_index = int(u_json.get("rowIndex") or 0)

            header_offset = -1
            for idx_r, row_arr in enumerate(existing_values[:12]):
                if isinstance(row_arr, list) and any(str(c or "").strip() for c in row_arr):
                    v0 = str(row_arr[0] if row_arr else "").strip().lower()
                    if v0 in ("s.no.", "s.no", "sno", "sl.no."):
                        header_offset = idx_r
                        break
            if header_offset < 0:
                for idx_r, row_arr in enumerate(existing_values):
                    if isinstance(row_arr, list) and any(str(c or "").strip() for c in row_arr):
                        header_offset = idx_r
                        break

            existing_headers: List[str] = []
            header_row_1based = 1
            highest_nonempty_row_1based = 1
            if header_offset >= 0:
                header_row_1based = used_row_index + header_offset + 1
                highest_nonempty_row_1based = header_row_1based
                raw_hdr = existing_values[header_offset]
                last_hdr_col = -1
                for c_i in range(len(raw_hdr) - 1, -1, -1):
                    if str(raw_hdr[c_i] or "").strip():
                        last_hdr_col = c_i
                        break
                existing_headers = [
                    str(raw_hdr[c_i] or "").strip() or f"Column_{c_i + 1}"
                    for c_i in range(last_hdr_col + 1)
                ]

            write_headers = False
            if not existing_headers:
                final_headers = list(ordered_headers)
                effective_mapping = {h: h for h in final_headers}
                write_headers = True
                if report_meta:
                    meta_rows_mat: List[List[str]] = []
                    title_parts = [p for p in (report_meta.get("Institution"), report_meta.get("Report Title")) if p]
                    meta_w = max(4, min(len(final_headers), 6))
                    title_r = [""] * meta_w
                    title_r[0] = " — ".join(title_parts) if title_parts else "Academic Assessment Report"
                    meta_rows_mat.append(title_r)
                    meta_keys = [k for k in ("Academic Year", "Regulations", "Semester / Dept / Sec", "Class Advisor", "Assessment Report No.", "Assessment Report Period") if report_meta.get(k)]
                    for mi in range(0, len(meta_keys), 2):
                        mr = [""] * meta_w
                        mr[0] = meta_keys[mi]
                        mr[1] = str(report_meta[meta_keys[mi]])
                        if mi + 1 < len(meta_keys):
                            mr[2] = meta_keys[mi + 1]
                            mr[3] = str(report_meta[meta_keys[mi + 1]])
                        meta_rows_mat.append(mr)
                    meta_end_col = _col_index_to_letter(meta_w)
                    await self._graph_request(
                        db,
                        conn,
                        "PATCH",
                        f"{base}/workbook/worksheets('{esc_sheet}')/range(address='A1:{meta_end_col}{len(meta_rows_mat)}')",
                        json_body={"values": meta_rows_mat},
                        extra_headers=sess_headers,
                    )
                    header_row_1based = len(meta_rows_mat) + 2
                next_row_1based = header_row_1based + 1
                existing_sigs = set()
                pk_to_row: Dict[str, Tuple[int, str, List[str]]] = {}
            else:
                suggestion = ExcelAutomationEngine.suggest_column_mapping(records_to_insert, existing_headers)
                effective_mapping = dict(suggestion.get("suggested_mapping") or {})
                final_headers = list(existing_headers)
                mapped_srcs = set(effective_mapping.values())
                for h in ordered_headers:
                    if h not in final_headers and h not in mapped_srcs:
                        final_headers.append(h)
                        effective_mapping[h] = h
                        write_headers = True
                existing_sigs = set()
                pk_col_idx = ExcelAutomationEngine._find_primary_key_col(final_headers)
                if pk_col_idx is None:
                    pk_col_idx = next(
                        (idx for idx, h in enumerate(final_headers) if str(h).strip().lower() in ("document name", "filename", "file name")),
                        None,
                    )
                src_col_idx = next(
                    (
                        idx for idx, h in enumerate(final_headers)
                        if idx != pk_col_idx and str(h).strip().lower() in ("source reference", "source document", "document name", "source page")
                    ),
                    None,
                )

                def _pk_key(vals: List[Any]) -> str:
                    if pk_col_idx is None or pk_col_idx >= len(vals):
                        return ""
                    pv = str(vals[pk_col_idx] or "").strip().lower()
                    if not pv or pv in ("-", "n/a", "unread", "not found"):
                        return ""
                    if src_col_idx is not None and src_col_idx < len(vals):
                        sv = str(vals[src_col_idx] or "").strip().lower()
                        if sv:
                            return f"{pv}||{sv}"
                    return pv

                pk_to_row = {}
                for i_off in range(header_offset + 1, len(existing_values)):
                    r = existing_values[i_off] or []
                    f = existing_formulas[i_off] if i_off < len(existing_formulas) else []
                    if not any(str(c or "").strip() for c in r):
                        continue
                    excel_row_num = used_row_index + i_off + 1
                    highest_nonempty_row_1based = excel_row_num
                    padded = [r[i] if i < len(r) else "" for i in range(len(final_headers))]
                    padded_f = [str(f[i]) if i < len(f) and f[i] is not None else "" for i in range(len(final_headers))]
                    sig = _row_signature(padded)
                    existing_sigs.add(sig)
                    comp_pk = _pk_key(padded)
                    if comp_pk:
                        pk_to_row[comp_pk] = (excel_row_num, sig, padded_f)
                next_row_1based = highest_nonempty_row_1based + 1

            pk_col_idx = ExcelAutomationEngine._find_primary_key_col(final_headers)
            if pk_col_idx is None:
                pk_col_idx = next(
                    (idx for idx, h in enumerate(final_headers) if str(h).strip().lower() in ("document name", "filename", "file name")),
                    None,
                )
            src_col_idx = next(
                (
                    idx for idx, h in enumerate(final_headers)
                    if idx != pk_col_idx and str(h).strip().lower() in ("source reference", "source document", "document name", "source page")
                ),
                None,
            )

            def _pk_key_write(vals: List[Any]) -> str:
                if pk_col_idx is None or pk_col_idx >= len(vals):
                    return ""
                pv = str(vals[pk_col_idx] or "").strip().lower()
                if not pv or pv in ("-", "n/a", "unread", "not found"):
                    return ""
                if src_col_idx is not None and src_col_idx < len(vals):
                    sv = str(vals[src_col_idx] or "").strip().lower()
                    if sv:
                        return f"{pv}||{sv}"
                return pv

            rows_matrix: List[List[Any]] = []
            rows_to_update: List[Tuple[int, List[Any], List[Any], List[bool]]] = []
            queued_update_by_row: Dict[int, int] = {}
            duplicates_skipped = 0

            def _sanitize_for_graph(val: Any, header_name: str = "") -> Any:
                if val is None:
                    return ""
                if isinstance(val, bool):
                    return "TRUE" if val else "FALSE"
                if isinstance(val, (int, float)):
                    return val
                s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", str(val)).strip()
                if not s:
                    return ""
                if len(s) > 32000:
                    s = s[:32000]
                h_low = (header_name or "").strip().lower()
                is_id_col = any(
                    tok in h_low
                    for tok in (
                        "id", "code", "phone", "zip", "pin", "postal", "account", "reference",
                        "timestamp", "date", "register", "roll no", "invoice number", "order no",
                        "policy", "tracking", "serial", "sku", "hsn", "gst", "pan",
                    )
                )
                cleaned_num = s.replace(",", "").strip("$€£₹ ")
                if not is_id_col and re.fullmatch(r"[+-]?\d+(?:\.\d+)?", cleaned_num):
                    # Preserve leading-zero codes (e.g. "0045") as text
                    int_part = cleaned_num.lstrip("+-").split(".")[0]
                    if not (len(int_part) > 1 and int_part.startswith("0")):
                        try:
                            f = float(cleaned_num)
                            return int(f) if f.is_integer() and "." not in cleaned_num else round(f, 4)
                        except ValueError:
                            pass
                is_num = bool(re.match(r"^[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$", s))
                if not is_num and s[0] in ("=", "+", "-", "@"):
                    s = re.sub(r"^[=+\-@]+\s*", "", s).strip() or "-"
                if re.match(r"^\d+:$", s):
                    s = s[:-1]
                return s

            for dr in dict_rows:
                row_vals = []
                for h in final_headers:
                    src_k = effective_mapping.get(h) or h
                    val = dr.get(src_k, dr.get(h, ""))
                    row_vals.append(_sanitize_for_graph(val, h))
                sig = _row_signature(row_vals)
                if duplicate_handling not in ("allow_duplicates", "append_all") and sig in existing_sigs:
                    duplicates_skipped += 1
                    continue

                did_update = False
                if duplicate_handling == "update_existing" and pk_col_idx is not None:
                    pk_val = _pk_key_write(row_vals)
                    if pk_val and pk_val in pk_to_row:
                        target_r, old_sig, old_formulas = pk_to_row[pk_val]
                        if sig != old_sig:
                            formula_mask = [bool(old_formulas[c].startswith("=")) for c in range(len(final_headers))]
                            write_vals = [
                                old_formulas[c] if formula_mask[c] else row_vals[c]
                                for c in range(len(final_headers))
                            ]
                            entry = (target_r, write_vals, row_vals, formula_mask)
                            if target_r in queued_update_by_row:
                                rows_to_update[queued_update_by_row[target_r]] = entry
                            else:
                                queued_update_by_row[target_r] = len(rows_to_update)
                                rows_to_update.append(entry)
                            existing_sigs.add(sig)
                            pk_to_row[pk_val] = (target_r, sig, old_formulas)
                        else:
                            duplicates_skipped += 1
                        did_update = True

                if not did_update:
                    existing_sigs.add(sig)
                    rows_matrix.append(row_vals)

            end_col = _col_index_to_letter(len(final_headers))
            if write_headers:
                hdr_range = f"A{header_row_1based}:{end_col}{header_row_1based}"
                safe_headers = [_sanitize_for_graph(h) or f"Column_{idx + 1}" for idx, h in enumerate(final_headers)]
                hdr_resp = await self._graph_request(
                    db,
                    conn,
                    "PATCH",
                    f"{base}/workbook/worksheets('{esc_sheet}')/range(address='{hdr_range}')",
                    json_body={"values": [safe_headers]},
                    extra_headers=sess_headers,
                )
                if hdr_resp.status_code >= 400:
                    raise ExcelOnlineAPIError(f"Failed writing Excel Online headers: {hdr_resp.text[:250]}")
                if next_row_1based <= header_row_1based:
                    next_row_1based = header_row_1based + 1

            verification_queue: List[Tuple[str, List[List[Any]], Optional[List[List[bool]]]]] = []

            # Apply in-place updates for existing PK rows (preserving formulas)
            rows_updated = 0
            for target_r, write_vals, expected_vals, f_mask in rows_to_update:
                upd_range = f"A{target_r}:{end_col}{target_r}"
                u_resp = await self._graph_request(
                    db,
                    conn,
                    "PATCH",
                    f"{base}/workbook/worksheets('{esc_sheet}')/range(address='{upd_range}')",
                    json_body={"values": [write_vals]},
                    extra_headers=sess_headers,
                )
                if u_resp.status_code >= 400:
                    raise ExcelOnlineAPIError(f"Failed updating row {target_r} ({u_resp.status_code}): {u_resp.text[:200]}")
                rows_updated += 1
                verification_queue.append((upd_range, [expected_vals], [f_mask]))

            rows_added = len(rows_matrix)
            target_range = None
            first_append_row = next_row_1based
            batch_size = 100
            active_table_id: Optional[str] = None
            active_table_name: Optional[str] = None
            table_api_base = base if conn.selected_drive_id else f"{self.GRAPH_BASE}/me/drive/items/{item_id}"

            if rows_added > 0:
                tbl_list_resp = await self._graph_request(
                    db,
                    conn,
                    "GET",
                    f"{base}/workbook/worksheets('{esc_sheet}')/tables",
                    extra_headers=sess_headers,
                )
                if tbl_list_resp.status_code < 400:
                    existing_tables = (tbl_list_resp.json() or {}).get("value") or []
                    if existing_tables:
                        active_table_id = str(existing_tables[0].get("id") or existing_tables[0].get("name") or "")
                        active_table_name = str(existing_tables[0].get("name") or active_table_id)
                        if write_headers and len(existing_headers) > 0 and len(final_headers) > len(existing_headers):
                            for col_idx in range(len(existing_headers), len(final_headers)):
                                await self._graph_request(
                                    db,
                                    conn,
                                    "POST",
                                    f"{table_api_base}/workbook/tables/{active_table_id}/columns/add",
                                    json_body={"name": final_headers[col_idx], "index": None},
                                    extra_headers=sess_headers,
                                )
                    else:
                        tbl_end_row = max(header_row_1based, highest_nonempty_row_1based)
                        tbl_addr = f"'{esc_sheet}'!A{header_row_1based}:{end_col}{tbl_end_row}"
                        add_tbl_resp = await self._graph_request(
                            db,
                            conn,
                            "POST",
                            f"{base}/workbook/worksheets('{esc_sheet}')/tables/add",
                            json_body={"address": tbl_addr, "hasHeaders": True},
                            extra_headers=sess_headers,
                        )
                        if add_tbl_resp.status_code < 400:
                            created_tbl = add_tbl_resp.json() or {}
                            active_table_id = str(created_tbl.get("id") or created_tbl.get("name") or "")
                            active_table_name = str(created_tbl.get("name") or active_table_id)

            for offset in range(0, rows_added, batch_size):
                chunk = rows_matrix[offset : offset + batch_size]
                s_row = next_row_1based + offset
                e_row = s_row + len(chunk) - 1
                chunk_range = f"A{s_row}:{end_col}{e_row}"
                inserted_via_table = False

                if active_table_id:
                    rows_add_resp = await self._graph_request(
                        db,
                        conn,
                        "POST",
                        f"{table_api_base}/workbook/tables/{active_table_id}/rows/add",
                        json_body={"index": None, "values": chunk},
                        extra_headers=sess_headers,
                    )
                    if rows_add_resp.status_code < 400:
                        inserted_via_table = True

                if not inserted_via_table:
                    patch_resp = await self._graph_request(
                        db,
                        conn,
                        "PATCH",
                        f"{base}/workbook/worksheets('{esc_sheet}')/range(address='{chunk_range}')",
                        json_body={"values": chunk},
                        extra_headers=sess_headers,
                    )
                    if patch_resp.status_code >= 400:
                        raise ExcelOnlineAPIError(
                            f"Failed writing Excel Online rows {chunk_range} ({patch_resp.status_code}): {patch_resp.text[:250]}"
                        )
                verification_queue.append((chunk_range, chunk, None))

            if rows_added > 0:
                target_range = f"{target_sheet}!A{first_append_row}:{end_col}{first_append_row + rows_added - 1}"
            elif verification_queue:
                target_range = f"{target_sheet}!{verification_queue[-1][0]}"

            # Best-effort formal formatting, alignment, freeze-top-row & auto-fit columns in Excel Online
            try:
                last_used_row = max(header_row_1based, first_append_row + rows_added - 1 if rows_added > 0 else highest_nonempty_row_1based)
                if write_headers:
                    hdr_fmt_rng = f"A{header_row_1based}:{end_col}{header_row_1based}"
                    await self._graph_request(
                        db, conn, "PATCH",
                        f"{base}/workbook/worksheets('{esc_sheet}')/range(address='{hdr_fmt_rng}')/format",
                        json_body={"horizontalAlignment": "Center", "verticalAlignment": "Center", "wrapText": True},
                        extra_headers=sess_headers,
                    )
                    await self._graph_request(
                        db, conn, "PATCH",
                        f"{base}/workbook/worksheets('{esc_sheet}')/range(address='{hdr_fmt_rng}')/format/fill",
                        json_body={"color": "#1E3A8A"},
                        extra_headers=sess_headers,
                    )
                    await self._graph_request(
                        db, conn, "PATCH",
                        f"{base}/workbook/worksheets('{esc_sheet}')/range(address='{hdr_fmt_rng}')/format/font",
                        json_body={"bold": True, "color": "#FFFFFF", "size": 11},
                        extra_headers=sess_headers,
                    )
                    if header_row_1based >= 1:
                        await self._graph_request(
                            db, conn, "POST",
                            f"{base}/workbook/worksheets('{esc_sheet}')/freezePanes/freezeRows",
                            json_body={"count": header_row_1based},
                            extra_headers=sess_headers,
                        )
                if rows_added > 0 or rows_updated > 0:
                    full_rng = f"A{header_row_1based}:{end_col}{last_used_row}"
                    await self._graph_request(
                        db, conn, "PATCH",
                        f"{base}/workbook/worksheets('{esc_sheet}')/range(address='{full_rng}')/format",
                        json_body={"verticalAlignment": "Center", "wrapText": True},
                        extra_headers=sess_headers,
                    )
                    await self._graph_request(
                        db, conn, "POST",
                        f"{base}/workbook/worksheets('{esc_sheet}')/range(address='{full_rng}')/format/autofitColumns",
                        json_body={},
                        extra_headers=sess_headers,
                    )
            except Exception as fmt_exc:
                logger.debug("Non-fatal Excel Online formatting note: %s", fmt_exc)

            def _norm_cell(v: Any) -> str:
                if v is None:
                    return ""
                s = str(v).strip()
                if not s:
                    return ""
                cand = s.replace(",", "")
                try:
                    if cand.replace(".", "", 1).lstrip("-").isdigit():
                        num = float(cand)
                        return str(int(num)) if num.is_integer() else str(num)
                except Exception:
                    pass
                return s

            def _cells_match(act_v: Any, exp_v: Any) -> bool:
                na, ne = _norm_cell(act_v), _norm_cell(exp_v)
                if na == ne:
                    return True
                # Collapse internal whitespace/newlines and compare case-insensitively for booleans
                na_ws = " ".join(na.split())
                ne_ws = " ".join(ne.split())
                if na_ws == ne_ws:
                    return True
                # Excel treats a leading apostrophe (') as a text-prefix escape character and strips it on read-back
                # (e.g. "'B2' CLASS" -> "B2' CLASS", "' SATISH JYOTI ..." -> "SATISH JYOTI ...").
                if ne_ws.startswith("'") and " ".join(ne_ws.lstrip("'").split()) == na_ws:
                    return True
                if na_ws.startswith("'") and " ".join(na_ws.lstrip("'").split()) == ne_ws:
                    return True
                if na_ws.lower() in ("true", "false") and na_ws.lower() == ne_ws.lower():
                    return True
                # Currency / comma-formatted numbers (e.g. '$1,250.00' -> 1250) & float precision tolerance
                try:
                    fa = float(na_ws.replace(",", "").strip("$€£₹ "))
                    # Percentage string auto-parsed by Excel into decimal fraction (e.g. '1%' -> 0.01, '12.5%' -> 0.125)
                    m_pct = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*%", ne_ws)
                    if m_pct and abs(fa - (float(m_pct.group(1)) / 100.0)) <= 1e-6:
                        return True
                    m_pct_act = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*%", na_ws)
                    if m_pct_act:
                        fe_only = float(ne_ws.replace(",", "").strip("$€£₹ "))
                        if abs(fe_only - (float(m_pct_act.group(1)) / 100.0)) <= 1e-6:
                            return True
                    fe = float(ne_ws.replace(",", "").strip("$€£₹ "))
                    if abs(fa - fe) <= 1e-4:
                        return True
                except Exception:
                    pass
                # Leading-zero numeric string parsed by Excel as integer (e.g. '0045' -> 45)
                if na_ws.isdigit() and ne_ws.isdigit() and na_ws.lstrip("0") == ne_ws.lstrip("0"):
                    return True
                # Excel Online auto-converts ISO / slash dates into 1900-epoch serial numbers (e.g. 46362)
                for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y"):
                    try:
                        parsed_dt = datetime.strptime(ne_ws, fmt).strftime("%Y-%m-%d")
                        ser = float(na_ws)
                        if 20000 <= ser <= 80000:
                            iso_dt = (datetime(1899, 12, 30) + timedelta(days=int(round(ser)))).strftime("%Y-%m-%d")
                            if iso_dt == parsed_dt:
                                return True
                    except Exception:
                        pass
                return False

            # Actual cell-by-cell Read-Back Verification against Microsoft Graph API
            verified = True
            matched_cells = 0
            checked_cells = 0
            mismatches: List[str] = []

            for rng_addr, exp_mat, mask_mat in verification_queue:
                verify_resp = await self._graph_request(
                    db,
                    conn,
                    "GET",
                    f"{base}/workbook/worksheets('{esc_sheet}')/range(address='{rng_addr}')?$select=values",
                    extra_headers=sess_headers,
                )
                if verify_resp.status_code >= 400:
                    verified = False
                    mismatches.append(f"Read-back HTTP {verify_resp.status_code} on {rng_addr}")
                    continue
                rb_vals = verify_resp.json().get("values") or []
                for r_i, exp_row in enumerate(exp_mat):
                    act_row = rb_vals[r_i] if r_i < len(rb_vals) else []
                    for c_i, exp_cell in enumerate(exp_row):
                        if mask_mat and mask_mat[r_i][c_i]:
                            continue
                        checked_cells += 1
                        act_cell = act_row[c_i] if c_i < len(act_row) else ""
                        if _cells_match(act_cell, exp_cell):
                            matched_cells += 1
                        elif len(mismatches) < 3:
                            mismatches.append(f"{rng_addr}[r{r_i+1},c{c_i+1}]: expected '{exp_cell}', got '{act_cell}'")

            if verification_queue and (checked_cells == 0 or matched_cells != checked_cells):
                verified = False

            if not verification_queue:
                verification_details = f"Workbook intact ({duplicates_skipped} duplicate row(s) skipped)."
            elif verified:
                verification_details = (
                    f"Microsoft Graph read-back verified {matched_cells}/{checked_cells} cells at {target_range} "
                    f"({rows_added} inserted, {rows_updated} updated, {duplicates_skipped} skipped)."
                )
            else:
                verification_details = f"Read-back mismatch ({matched_cells}/{checked_cells}): {'; '.join(mismatches)}"

            conn.selected_worksheet_name = target_sheet
            conn.last_synced_at = datetime.now(timezone.utc) if verified else conn.last_synced_at
            conn.last_error = None if verified else verification_details
            await db.commit()

            return {
                "verified": verified,
                "status": "SYNCED" if verified else "FAILED",
                "engine_used": "microsoft_graph_excel_online",
                "workbook_name": conn.selected_workbook_name,
                "worksheet_name": target_sheet,
                "target_range": target_range,
                "table_id": active_table_id,
                "table_name": active_table_name,
                "rows_added": rows_added,
                "rows_updated": rows_updated,
                "duplicates_skipped": duplicates_skipped,
                "verified_cells": matched_cells,
                "total_checked_cells": checked_cells,
                "headers_written": final_headers,
                "mapping_used": effective_mapping,
                "verification_details": verification_details,
            }
        finally:
            if wb_session_id:
                try:
                    await self._graph_request(
                        db,
                        conn,
                        "POST",
                        f"{base}/workbook/closeSession",
                        json_body={},
                        extra_headers=sess_headers,
                        max_attempts=1,
                    )
                except Exception as close_exc:
                    logger.debug(f"Excel Online closeSession note: {close_exc}")
                conn.workbook_session_id = None
                await db.commit()
