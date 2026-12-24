"""
Regression & Resilience Tests for Microsoft Excel Online Connection Stability:
  1. Concurrent rotating refresh token storm (6 simultaneous Graph calls with single-use refresh token)
  2. Transient 503 / timeout during token refresh NEVER marks conn.is_connected = False
  3. Permanent invalid_grant revocation cleanly marks is_connected = False
  4. Public-client AADSTS700025 fallback retries without client_secret automatically
  5. Expired workbook-session-id (404 InvalidSession) auto-recreates session and succeeds
"""

import asyncio
import json
import os
import sys
import tempfile
from datetime import datetime, timedelta, timezone
from pathlib import Path

import httpx

REPO_ROOT = Path(__file__).resolve().parent.parent
BACKEND_DIR = REPO_ROOT / "backend"
_TMP = tempfile.TemporaryDirectory(prefix="excelflow_online_stab_", ignore_cleanup_errors=True)
_TMP_ROOT = Path(_TMP.name)

os.environ["DATABASE_URL"] = f"sqlite+aiosqlite:///{(_TMP_ROOT / 'stab.db').as_posix()}"
os.environ["UPLOAD_DIR"] = str(_TMP_ROOT / "uploads")
os.environ["OUTPUT_DIR"] = str(_TMP_ROOT / "outputs")
os.environ["CHROMA_DIR"] = str(_TMP_ROOT / "chroma")
os.environ["MICROSOFT_CLIENT_ID"] = "test-client-id"
os.environ["MICROSOFT_CLIENT_SECRET"] = "test-client-secret"
os.environ["MICROSOFT_REDIRECT_URI"] = "http://127.0.0.1:8000/api/excel/online/callback"

sys.path.insert(0, str(BACKEND_DIR))

from app.core.config import get_settings
get_settings.cache_clear()
from app.core.database import async_session_factory, create_tables
from app.core.security import encrypt_secret, decrypt_secret
from app.models.database_models import MicrosoftOAuthConnection
from app.services.excel_online_service import (
    ExcelOnlineAPIError,
    ExcelOnlineAuthError,
    ExcelOnlineService,
)


async def test_concurrent_rotating_refresh():
    os.environ["MICROSOFT_CLIENT_SECRET"] = "test-client-secret"
    get_settings.cache_clear()
    refresh_calls = 0
    valid_refresh_tokens = {"rt_v1"}
    used_refresh_tokens = set()

    def handler(request: httpx.Request) -> httpx.Response:
        nonlocal refresh_calls
        url = str(request.url)
        if "/oauth2/v2.0/token" in url:
            refresh_calls += 1
            body = request.content.decode("utf-8")
            # Extract refresh_token= from form body
            rt = ""
            for part in body.split("&"):
                if part.startswith("refresh_token="):
                    rt = part.split("=", 1)[1]
            if rt in used_refresh_tokens or rt not in valid_refresh_tokens:
                return httpx.Response(400, json={"error": "invalid_grant", "error_description": "AADSTS70000: refresh token already redeemed"})
            used_refresh_tokens.add(rt)
            new_rt = f"rt_v{refresh_calls + 1}"
            valid_refresh_tokens.add(new_rt)
            return httpx.Response(200, json={
                "token_type": "Bearer",
                "expires_in": 3600,
                "access_token": f"access_v{refresh_calls + 1}",
                "refresh_token": new_rt,
            })
        if "/workbook/worksheets" in url:
            auth = request.headers.get("authorization", "")
            if "access_v2" not in auth:
                return httpx.Response(401, json={"error": {"code": "InvalidAuthenticationToken"}})
            return httpx.Response(200, json={"value": [{"id": "ws1", "name": "Sheet1", "position": 0}]})
        return httpx.Response(404)

    svc = ExcelOnlineService(transport=httpx.MockTransport(handler))
    async with async_session_factory() as db:
        conn = MicrosoftOAuthConnection(
            session_id="sess_concurrent_race",
            encrypted_access_token=encrypt_secret("expired_access_v1"),
            encrypted_refresh_token=encrypt_secret("rt_v1"),
            token_expires_at=datetime.now(timezone.utc) - timedelta(minutes=10),
            selected_item_id="item_1",
            is_connected=True,
        )
        db.add(conn)
        await db.commit()
        await db.refresh(conn)

        # Fire 6 simultaneous Graph calls using separate sessions just like concurrent FastAPI handlers
        async def worker_call():
            async with async_session_factory() as s_db:
                from sqlalchemy import select
                c_row = (
                    await s_db.execute(select(MicrosoftOAuthConnection).where(MicrosoftOAuthConnection.session_id == "sess_concurrent_race"))
                ).scalar_one()
                return await svc.list_worksheets(s_db, c_row)

        all_res = await asyncio.gather(*[worker_call() for _ in range(6)])
        assert len(all_res) == 6 and all(len(x) == 1 for x in all_res), f"Expected all 6 concurrent calls to succeed: {all_res}"
        assert refresh_calls == 1, f"Expected single serialized refresh call, got {refresh_calls}"
        await db.refresh(conn)
        assert conn.is_connected is True
        assert decrypt_secret(conn.encrypted_refresh_token) == "rt_v2"
    print("[PASS] Concurrent 6-way rotating refresh token storm -> 1 refresh, 6/6 succeeded, session stayed connected")


async def test_transient_refresh_failure_keeps_session():
    attempts = 0

    def handler(request: httpx.Request) -> httpx.Response:
        nonlocal attempts
        if "/oauth2/v2.0/token" in str(request.url):
            attempts += 1
            return httpx.Response(503, json={"error": "temporarily_unavailable"})
        return httpx.Response(200)

    svc = ExcelOnlineService(transport=httpx.MockTransport(handler))
    async with async_session_factory() as db:
        conn = MicrosoftOAuthConnection(
            session_id="sess_transient_503",
            encrypted_access_token=encrypt_secret("expired_tok"),
            encrypted_refresh_token=encrypt_secret("rt_keepalive"),
            token_expires_at=datetime.now(timezone.utc) - timedelta(minutes=5),
            is_connected=True,
        )
        db.add(conn)
        await db.commit()
        await db.refresh(conn)

        raised_api_err = False
        try:
            await svc.get_valid_access_token(db, conn)
        except ExcelOnlineAPIError:
            raised_api_err = True
        assert raised_api_err, "Expected ExcelOnlineAPIError on repeated 503, not silent success or AuthError"
        await db.refresh(conn)
        assert conn.is_connected is True, "Transient 503 MUST NOT disconnect user!"
        assert attempts >= 3
    print("[PASS] Transient 503 during refresh -> retried, kept is_connected=True (did not disconnect)")


async def test_aadsts700025_public_client_and_permanent_revocation():
    def pub_handler(request: httpx.Request) -> httpx.Response:
        body = request.content.decode("utf-8")
        if "client_secret=" in body:
            return httpx.Response(400, json={"error": "invalid_client", "error_description": "AADSTS700025: Client is public so neither client_assertion nor client_secret should be presented."})
        return httpx.Response(200, json={"token_type": "Bearer", "expires_in": 3600, "access_token": "pub_acc_new", "refresh_token": "pub_rt_new"})

    svc = ExcelOnlineService(transport=httpx.MockTransport(pub_handler))
    async with async_session_factory() as db:
        conn = MicrosoftOAuthConnection(
            session_id="sess_pub_retry",
            encrypted_access_token=encrypt_secret("old_acc"),
            encrypted_refresh_token=encrypt_secret("old_rt"),
            token_expires_at=datetime.now(timezone.utc) - timedelta(minutes=5),
            is_connected=True,
        )
        db.add(conn)
        await db.commit()
        await db.refresh(conn)
        tok = await svc.get_valid_access_token(db, conn)
        assert tok == "pub_acc_new"
        assert conn.is_connected is True
    print("[PASS] Public-client AADSTS700025 -> stripped client_secret automatically and refreshed")

    def rev_handler(request: httpx.Request) -> httpx.Response:
        return httpx.Response(400, json={"error": "invalid_grant", "error_description": "AADSTS70008: expired or revoked refresh token"})

    svc_rev = ExcelOnlineService(transport=httpx.MockTransport(rev_handler))
    async with async_session_factory() as db:
        conn = MicrosoftOAuthConnection(
            session_id="sess_perm_rev",
            encrypted_access_token=encrypt_secret("old_acc"),
            encrypted_refresh_token=encrypt_secret("revoked_rt"),
            token_expires_at=datetime.now(timezone.utc) - timedelta(minutes=5),
            is_connected=True,
        )
        db.add(conn)
        await db.commit()
        await db.refresh(conn)
        got_auth_err = False
        try:
            await svc_rev.get_valid_access_token(db, conn)
        except ExcelOnlineAuthError:
            got_auth_err = True
        assert got_auth_err
        await db.refresh(conn)
        assert conn.is_connected is False
    print("[PASS] Permanent AADSTS70008 invalid_grant -> cleanly raised ExcelOnlineAuthError & marked disconnected")


async def test_stale_workbook_session_recovery():
    ws_create_calls = 0

    def sess_handler(request: httpx.Request) -> httpx.Response:
        nonlocal ws_create_calls
        url = str(request.url)
        sess_hdr = request.headers.get("workbook-session-id", "")
        if "/workbook/createSession" in url:
            ws_create_calls += 1
            return httpx.Response(201, json={"id": f"wb_sess_{ws_create_calls}"})
        if "/workbook/worksheets" in url:
            if sess_hdr == "wb_sess_stale":
                return httpx.Response(404, json={"error": {"code": "InvalidSession", "message": "Workbook session has timed out."}})
            return httpx.Response(200, json={"value": [{"id": "1", "name": "Sheet1", "position": 0}]})
        return httpx.Response(404)

    svc = ExcelOnlineService(transport=httpx.MockTransport(sess_handler))
    async with async_session_factory() as db:
        conn = MicrosoftOAuthConnection(
            session_id="sess_stale_wb",
            encrypted_access_token=encrypt_secret("live_acc"),
            encrypted_refresh_token=encrypt_secret("live_rt"),
            token_expires_at=datetime.now(timezone.utc) + timedelta(minutes=30),
            selected_item_id="item_1",
            is_connected=True,
        )
        db.add(conn)
        await db.commit()
        await db.refresh(conn)
        resp = await svc._graph_request(
            db, conn, "GET", "/me/drive/items/item_1/workbook/worksheets",
            extra_headers={"workbook-session-id": "wb_sess_stale"},
        )
        assert resp.status_code == 200
        assert ws_create_calls == 1
        assert conn.workbook_session_id == "wb_sess_1"
    print("[PASS] Stale workbook-session-id 404 InvalidSession -> recreated session & recovered seamlessly")


async def test_leading_apostrophe_readback_verification():
    """Excel strips a leading apostrophe (text prefix escape) on read-back; verifier must match cleanly."""
    import json as _json

    def apostrophe_handler(request: httpx.Request) -> httpx.Response:
        url = str(request.url)
        if "/workbook/createSession" in url:
            return httpx.Response(201, json={"id": "wb_ap_1"})
        if "/workbook/closeSession" in url:
            return httpx.Response(204)
        if url.endswith("/workbook/worksheets"):
            return httpx.Response(200, json={"value": [{"id": "1", "name": "Level Crossing Information", "position": 0}]})
        if "/usedRange" in url:
            return httpx.Response(200, json={"values": [], "rowIndex": 0, "rowCount": 0})
        if "/tables" in url and request.method == "GET":
            return httpx.Response(200, json={"value": []})
        if "/tables/add" in url:
            return httpx.Response(404)
        if "/range(" in url and request.method == "PATCH":
            return httpx.Response(200, json={"values": _json.loads(request.content).get("values", [])})
        if "/range(" in url and request.method == "GET":
            # Simulate Excel stripping leading single quote (') from "'B2' CLASS" and "' SATISH JYOTI ..."
            return httpx.Response(200, json={"values": [["SK/247", "B2' CLASS", " SATISH JYOTI Digitally signed"]]})
        return httpx.Response(200, json={})

    svc = ExcelOnlineService(transport=httpx.MockTransport(apostrophe_handler))
    async with async_session_factory() as db:
        conn = MicrosoftOAuthConnection(
            session_id="sess_apostrophe",
            encrypted_access_token=encrypt_secret("live_acc"),
            encrypted_refresh_token=encrypt_secret("live_rt"),
            token_expires_at=datetime.now(timezone.utc) + timedelta(minutes=30),
            selected_drive_id="drv_ap",
            selected_item_id="item_ap",
            selected_workbook_name="Test.xlsx",
            selected_worksheet_name="Level Crossing Information",
            is_connected=True,
        )
        db.add(conn)
        await db.commit()
        await db.refresh(conn)
        res = await svc.sync_records_to_online_workbook(
            db=db,
            conn=conn,
            records_to_insert=[{
                "structured_row": {
                    "LC Number": "SK/247",
                    "Classification": "'B2' CLASS",
                    "Signatory": "' SATISH JYOTI  Digitally signed",
                }
            }],
            worksheet_name="Level Crossing Information",
            duplicate_handling="allow_all",
        )
        assert res["verified"] is True, res
        assert res["status"] == "SYNCED", res
    print("[PASS] Leading apostrophe read-back (e.g. \"'B2' CLASS\" -> \"B2' CLASS\") verified as SYNCED")


async def run_all():
    await create_tables()
    await test_concurrent_rotating_refresh()
    await test_transient_refresh_failure_keeps_session()
    await test_aadsts700025_public_client_and_permanent_revocation()
    await test_stale_workbook_session_recovery()
    await test_leading_apostrophe_readback_verification()
    print("ALL EXCEL ONLINE STABILITY TESTS PASSED!")


if __name__ == "__main__":
    asyncio.run(run_all())
