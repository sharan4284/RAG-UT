"""
Security, multi-user authentication, signed token issuance,
rate limiting, and workspace isolation helpers.
"""

from __future__ import annotations

import base64
import hashlib
import hmac
import json
import secrets
import threading
import time
from collections import defaultdict, deque
from typing import Any, Deque, Dict, Optional

from fastapi import HTTPException, Request, Response

from app.core.config import get_settings

SESSION_COOKIE_NAME = "excel_agent_sid"
ACCESS_COOKIE_NAME = "excelflow_access_token"


def hash_password(password: str) -> str:
    salt = secrets.token_bytes(16)
    digest = hashlib.scrypt(password.encode("utf-8"), salt=salt, n=16384, r=8, p=1)
    return f"scrypt${base64.urlsafe_b64encode(salt).decode()}${base64.urlsafe_b64encode(digest).decode()}"


def verify_password(password: str, stored_hash: str) -> bool:
    try:
        scheme, salt_b64, digest_b64 = stored_hash.split("$", 2)
        if scheme != "scrypt":
            return False
        salt = base64.urlsafe_b64decode(salt_b64.encode())
        expected = base64.urlsafe_b64decode(digest_b64.encode())
        derived = hashlib.scrypt(password.encode("utf-8"), salt=salt, n=16384, r=8, p=1)
        return hmac.compare_digest(derived, expected)
    except Exception:
        return False


def hash_agent_token(raw_token: str) -> str:
    return hashlib.sha256(raw_token.encode("utf-8")).hexdigest()


def _b64u_encode(data: bytes) -> str:
    return base64.urlsafe_b64encode(data).rstrip(b"=").decode("ascii")


def _b64u_decode(data: str) -> bytes:
    pad = "=" * (-len(data) % 4)
    return base64.urlsafe_b64decode(data + pad)


def create_signed_token(payload: Dict[str, Any], ttl_seconds: int) -> str:
    secret = get_settings().get_signing_secret().encode("utf-8")
    body = dict(payload)
    body["exp"] = int(time.time()) + ttl_seconds
    body["iat"] = int(time.time())
    body.setdefault("jti", secrets.token_hex(8))
    header_b64 = _b64u_encode(json.dumps({"alg": "HS256", "typ": "JWT"}, separators=(",", ":")).encode("utf-8"))
    payload_b64 = _b64u_encode(json.dumps(body, separators=(",", ":")).encode("utf-8"))
    sig = hmac.new(secret, f"{header_b64}.{payload_b64}".encode("ascii"), hashlib.sha256).digest()
    return f"{header_b64}.{payload_b64}.{_b64u_encode(sig)}"


def decode_signed_token(token: str) -> Optional[Dict[str, Any]]:
    if not token or token.count(".") != 2:
        return None
    try:
        header_b64, payload_b64, sig_b64 = token.split(".", 2)
        secret = get_settings().get_signing_secret().encode("utf-8")
        expected_sig = hmac.new(secret, f"{header_b64}.{payload_b64}".encode("ascii"), hashlib.sha256).digest()
        if not hmac.compare_digest(_b64u_decode(sig_b64), expected_sig):
            return None
        data = json.loads(_b64u_decode(payload_b64).decode("utf-8"))
        if int(data.get("exp", 0)) < int(time.time()):
            return None
        return data
    except Exception:
        return None


def extract_bearer_or_cookie_claims(request: Request) -> Optional[Dict[str, Any]]:
    auth = (request.headers.get("Authorization") or "").strip()
    token = ""
    if auth.lower().startswith("bearer "):
        token = auth[7:].strip()
    if not token:
        token = (request.cookies.get(ACCESS_COOKIE_NAME) or "").strip()
    if not token:
        return None
    claims = decode_signed_token(token)
    if claims and claims.get("typ") == "access":
        return claims
    return None


def get_session_id(request: Request, response: Optional[Response] = None) -> str:
    # 1. Authenticated account JWT takes precedence cleanly for multi-user isolation
    claims = extract_bearer_or_cookie_claims(request)
    if claims and claims.get("sid"):
        return str(claims["sid"])[:64]

    # 2. Explicit workspace header or isolated session cookie fallback
    header_sid = (request.headers.get("X-Workspace-Session") or "").strip()
    cookie_sid = (request.cookies.get(SESSION_COOKIE_NAME) or "").strip()
    sid = header_sid or cookie_sid
    if not sid or len(sid) < 8:
        sid = f"ws_{secrets.token_urlsafe(16)}"
        if response is not None:
            is_https = (request.headers.get("x-forwarded-proto") or request.url.scheme) == "https"
            response.set_cookie(
                key=SESSION_COOKIE_NAME,
                value=sid,
                httponly=True,
                samesite="none" if is_https else "lax",
                secure=is_https,
                max_age=30 * 24 * 3600,
                path="/",
            )
    return sid[:64]


class _SlidingRateLimiter:
    """In-memory per-IP/route sliding-window rate limiter."""

    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._hits: Dict[str, Deque[float]] = defaultdict(deque)

    def check(self, key: str, limit: int, window_seconds: int = 60) -> None:
        now = time.monotonic()
        cutoff = now - window_seconds
        with self._lock:
            dq = self._hits[key]
            while dq and dq[0] < cutoff:
                dq.popleft()
            if len(dq) >= limit:
                raise HTTPException(status_code=429, detail="Rate limit exceeded. Wait a moment and retry.")
            dq.append(now)


rate_limiter = _SlidingRateLimiter()
