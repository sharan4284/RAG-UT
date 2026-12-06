"""
Application configuration for PDF/Image-to-Microsoft-Excel Automation.
Restricts workbook access strictly to approved user/project directories.
"""

import os
import re
from pathlib import Path
from functools import lru_cache
from typing import List, Optional
from pydantic_settings import BaseSettings, SettingsConfigDict

BACKEND_DIR = Path(__file__).resolve().parents[2]
PROJECT_ROOT = Path(__file__).resolve().parents[3]


class Settings(BaseSettings):
    model_config = SettingsConfigDict(
        env_file=str(BACKEND_DIR / ".env"),
        env_file_encoding="utf-8",
        case_sensitive=False,
        extra="ignore",
    )

    upload_dir: str = str(BACKEND_DIR / "uploads")
    output_dir: str = str(BACKEND_DIR / "outputs")
    chroma_dir: str = str(BACKEND_DIR / "chroma_db")
    database_url: str = f"sqlite+aiosqlite:///{(BACKEND_DIR / 'app.db').as_posix()}"

    vision_provider: str = "local_cv_ocr"
    ocr_engine: str = "auto"
    embedding_model: str = "all-MiniLM-L6-v2"
    excel_agent_url: str = ""
    default_operating_mode: str = "auto"

    max_upload_size: int = 104_857_600
    app_title: str = "RAG UT — Document, Railway Signal & Excel Automation"
    app_description: str = "Local open-source RAG extraction, railway signal recognition, and automatic Microsoft Excel automation."
    app_version: str = "5.0.0"

    # Security, CORS & Multi-User Production Settings
    secret_key: str = os.environ.get("EXCELFLOW_SECRET_KEY", "")
    allowed_origins: str = os.environ.get("ALLOWED_ORIGINS", "")
    allowed_origin_regex: str = os.environ.get(
        "ALLOWED_ORIGIN_REGEX", r"^https://[a-zA-Z0-9-]+\.(vercel\.app|run\.app|tmp\.now)$"
    )
    public_api_url: str = os.environ.get("PUBLIC_API_URL", "")
    access_token_exp_minutes: int = 120
    refresh_token_exp_days: int = 7
    rate_limit_auth_per_min: int = 40
    rate_limit_upload_per_min: int = 60

    # PostgreSQL Connection Pooling (tuned to fit Free PostgreSQL max_connections cleanly)
    db_pool_size: int = int(os.environ.get("DB_POOL_SIZE", "5"))
    db_max_overflow: int = int(os.environ.get("DB_MAX_OVERFLOW", "10"))
    db_pool_timeout: int = int(os.environ.get("DB_POOL_TIMEOUT", "30"))
    db_pool_recycle: int = int(os.environ.get("DB_POOL_RECYCLE", "900"))

    # Persistent Background Queue / Worker & Optional Redis Broker
    redis_url: str = os.environ.get("REDIS_URL", "")
    worker_concurrency: int = int(os.environ.get("WORKER_CONCURRENCY", "1"))
    worker_poll_interval_sec: float = float(os.environ.get("WORKER_POLL_INTERVAL_SEC", "1.2"))
    worker_heartbeat_timeout_sec: int = int(os.environ.get("WORKER_HEARTBEAT_TIMEOUT_SEC", "90"))

    # Microsoft Graph API (Excel Online / OneDrive / SharePoint OAuth 2.0)
    microsoft_client_id: str = os.environ.get("MICROSOFT_CLIENT_ID", "")
    microsoft_client_secret: str = os.environ.get("MICROSOFT_CLIENT_SECRET", "")
    microsoft_tenant_id: str = os.environ.get("MICROSOFT_TENANT_ID", "common")
    microsoft_redirect_uri: str = os.environ.get("MICROSOFT_REDIRECT_URI", "")
    frontend_url: str = os.environ.get("FRONTEND_URL", "")

    def get_signing_secret(self) -> str:
        if self.secret_key and len(self.secret_key) >= 16:
            return self.secret_key
        # Prefer persistent storage parent (e.g. /var/data/excelflow) so encrypted OAuth tokens survive deploys
        candidate_files = []
        try:
            persist_base = self.output_path.parent
            if persist_base != BACKEND_DIR:
                candidate_files.append(persist_base / ".runtime_secret")
        except Exception:
            pass
        candidate_files.append(BACKEND_DIR / ".runtime_secret")

        for sf in candidate_files:
            try:
                if sf.exists():
                    val = sf.read_text(encoding="utf-8").strip()
                    if len(val) >= 16:
                        return val
            except Exception:
                pass
        import secrets
        val = secrets.token_urlsafe(48)
        for sf in candidate_files:
            try:
                sf.parent.mkdir(parents=True, exist_ok=True)
                sf.write_text(val, encoding="utf-8")
                break
            except Exception:
                pass
        return val

    def get_cors_origins(self) -> List[str]:
        defaults = [
            "http://localhost:5173",
            "http://127.0.0.1:5173",
            "http://localhost:4173",
            "http://127.0.0.1:4173",
            "http://localhost:8000",
            "http://127.0.0.1:8000",
        ]
        extra = [o.strip().rstrip("/") for o in (self.allowed_origins or "").split(",") if o.strip()]
        seen = set()
        merged: List[str] = []
        for origin in defaults + extra:
            if origin not in seen:
                seen.add(origin)
                merged.append(origin)
        return merged

    def _resolve_backend_path(self, raw_path: str) -> Path:
        p = Path(raw_path)
        if not p.is_absolute():
            p = BACKEND_DIR / p
        return p.resolve()

    @property
    def upload_path(self) -> Path:
        return self._resolve_backend_path(self.upload_dir)

    @property
    def output_path(self) -> Path:
        return self._resolve_backend_path(self.output_dir)

    @property
    def chroma_path(self) -> Path:
        return self._resolve_backend_path(self.chroma_dir)

    @property
    def allowed_local_roots(self) -> List[Path]:
        """Approved directories for Excel workbook access (blocks Windows/System directories)."""
        roots = [
            PROJECT_ROOT.resolve(),
            BACKEND_DIR.resolve(),
            Path.home().resolve() / "Documents",
            Path.home().resolve() / "Desktop",
            Path.home().resolve() / "Downloads",
            Path.home().resolve() / "OneDrive",
        ]
        tmp_dir = os.environ.get("TEMP") or os.environ.get("TMP")
        if tmp_dir:
            roots.append(Path(tmp_dir).resolve())
        try:
            out_dir = self.output_path
            if out_dir not in roots:
                roots.append(out_dir)
        except Exception:
            pass
        return roots


def resolve_local_workbook_path(
    raw_path: str,
    explicitly_approved_paths: Optional[List[str]] = None,
    enforce_scope: bool = True,
) -> Path:
    """
    Resolves a relative or absolute local Excel path (.xlsx / .xlsm).
    Restricts filesystem access to explicitly approved user workbooks or safe user directories.
    """
    cleaned = (raw_path or "").strip().strip('"').strip("'")
    if not cleaned:
        raise ValueError("Excel workbook path is empty.")

    p = Path(cleaned)
    if not p.is_absolute():
        p = (PROJECT_ROOT / p).resolve()
    else:
        p = p.resolve()

    if p.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError(f"Unsupported workbook format '{p.suffix}'. Only .xlsx and .xlsm are supported.")

    if enforce_scope:
        approved = {str(Path(ap).resolve()).lower() for ap in (explicitly_approved_paths or [])}
        if str(p).lower() in approved:
            return p
        settings = get_settings()
        in_scope = any(p == root or root in p.parents for root in settings.allowed_local_roots)
        if not in_scope:
            raise PermissionError(
                f"Access denied: '{p}' is outside permitted user/project directories. "
                "Select the workbook via the Browse Workbook dialog or place it under Documents/Desktop/Project."
            )
    return p


@lru_cache()
def get_settings() -> Settings:
    return Settings()


def get_session_auto_workbook_path(session_id: Optional[str] = None) -> Path:
    """Returns a tenant-isolated auto-provisioned Excel workbook path preserving basename ExcelFlow_Auto_Output.xlsx."""
    safe_sid = re.sub(r"[^A-Za-z0-9_-]", "_", (session_id or "default").strip())[:64] or "default"
    out_root = get_settings().output_path
    if safe_sid == "default":
        return (out_root / "ExcelFlow_Auto_Output.xlsx").resolve()
    return (out_root / "workspaces" / safe_sid / "ExcelFlow_Auto_Output.xlsx").resolve()
