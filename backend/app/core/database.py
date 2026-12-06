"""
Async SQLAlchemy engine, PostgreSQL/SQLite URL normalization, connection pooling,
declarative base, safe non-destructive migrations, and FastAPI DB dependency.
"""

import asyncio
import logging
from typing import Any, AsyncGenerator, Dict, List, Tuple

from sqlalchemy import event, text
from sqlalchemy.ext.asyncio import (
    AsyncSession,
    async_sessionmaker,
    create_async_engine,
)
from sqlalchemy.orm import DeclarativeBase

from app.core.config import get_settings

logger = logging.getLogger(__name__)
settings = get_settings()


from urllib.parse import parse_qsl, urlencode, urlparse, urlunparse


def normalize_async_database_url(raw_url: str) -> str:
    """
    Normalizes Render/Heroku/Neon PostgreSQL URLs (`postgres://` or `postgresql://`)
    to SQLAlchemy asyncpg (`postgresql+asyncpg://`) and strips libpq-only query params
    (`sslmode`, `channel_binding`) that asyncpg rejects in the URL string.
    """
    url = (raw_url or "").strip()
    if url.startswith("postgres://"):
        url = "postgresql+asyncpg://" + url[len("postgres://"):]
    elif url.startswith("postgresql://") and "+asyncpg" not in url and "+psycopg" not in url:
        url = "postgresql+asyncpg://" + url[len("postgresql://"):]
    if url.startswith("postgresql+asyncpg://") and "?" in url:
        parsed = urlparse(url)
        kept = [
            (k, v)
            for k, v in parse_qsl(parsed.query, keep_blank_values=True)
            if k.lower() not in ("sslmode", "channel_binding")
        ]
        url = urlunparse(parsed._replace(query=urlencode(kept)))
    return url


def _postgres_requires_ssl(raw_url: str) -> bool:
    low = (raw_url or "").lower()
    return any(tok in low for tok in ("sslmode=require", "sslmode=verify-full", "sslmode=verify-ca", "ssl=true"))


def attach_sqlite_pragmas(target_engine) -> None:
    """Enables SQLite WAL journal, NORMAL sync, memory temp store & busy timeout for fast concurrent writes."""
    if not str(target_engine.url).startswith("sqlite"):
        return

    @event.listens_for(target_engine.sync_engine, "connect")
    def _set_sqlite_pragmas(dbapi_conn, _connection_record):
        cursor = dbapi_conn.cursor()
        cursor.execute("PRAGMA journal_mode=WAL")
        cursor.execute("PRAGMA synchronous=NORMAL")
        cursor.execute("PRAGMA busy_timeout=5000")
        cursor.execute("PRAGMA temp_store=MEMORY")
        cursor.execute("PRAGMA cache_size=-16000")
        cursor.close()


DATABASE_URL = normalize_async_database_url(settings.database_url)
_is_sqlite = DATABASE_URL.startswith("sqlite")
_is_postgres = DATABASE_URL.startswith("postgresql")

_engine_kwargs: Dict[str, Any] = {
    "echo": False,
    "future": True,
    "pool_pre_ping": True,
    "pool_recycle": settings.db_pool_recycle,
}
if _is_sqlite:
    _engine_kwargs["connect_args"] = {"check_same_thread": False, "timeout": 30}
else:
    _engine_kwargs["pool_size"] = max(2, settings.db_pool_size)
    _engine_kwargs["max_overflow"] = max(2, settings.db_max_overflow)
    _engine_kwargs["pool_timeout"] = max(5, settings.db_pool_timeout)
    _pg_connect_args: Dict[str, Any] = {"timeout": 15, "command_timeout": 30}
    if _postgres_requires_ssl(settings.database_url):
        _pg_connect_args["ssl"] = "require"
    _engine_kwargs["connect_args"] = _pg_connect_args

# ── Engine ───────────────────────────────────────────────────────────────
engine = create_async_engine(DATABASE_URL, **_engine_kwargs)
attach_sqlite_pragmas(engine)


def is_postgres_backend() -> bool:
    return _is_postgres


def get_db_pool_stats() -> Dict[str, Any]:
    """Returns database backend type and live connection pool telemetry for health checks."""
    stats: Dict[str, Any] = {
        "backend": "postgresql" if _is_postgres else ("sqlite" if _is_sqlite else "other"),
        "pool_pre_ping": True,
    }
    try:
        pool = engine.sync_engine.pool
        if hasattr(pool, "size"):
            stats["pool_size"] = pool.size()
        if hasattr(pool, "checkedin"):
            stats["checked_in"] = pool.checkedin()
        if hasattr(pool, "checkedout"):
            stats["checked_out"] = pool.checkedout()
        if hasattr(pool, "overflow"):
            stats["overflow"] = pool.overflow()
    except Exception:
        pass
    return stats


async def ensure_db_connected(max_retries: int = 4) -> bool:
    """Verifies database connectivity with bounded exponential backoff recovery."""
    delay = 0.25
    for attempt in range(max_retries):
        try:
            async with async_session_factory() as db:
                await db.execute(text("SELECT 1"))
            return True
        except Exception as exc:
            logger.warning(f"DB health retry {attempt + 1}/{max_retries} failed: {exc}")
            if attempt + 1 < max_retries:
                await asyncio.sleep(delay)
                delay = min(delay * 2.0, 2.5)
    return False


# ── Session factory ──────────────────────────────────────────────────────
async_session_factory = async_sessionmaker(
    bind=engine,
    class_=AsyncSession,
    expire_on_commit=False,
)


# ── Declarative base ────────────────────────────────────────────────────
class Base(DeclarativeBase):
    """Base class for all ORM models."""
    pass


# ── Dependency ───────────────────────────────────────────────────────────
async def get_db() -> AsyncGenerator[AsyncSession, None]:
    """FastAPI dependency that yields an async database session."""
    async with async_session_factory() as session:
        try:
            yield session
            await session.commit()
        except Exception:
            await session.rollback()
            raise
        finally:
            await session.close()


# Expected additive columns on existing tables (non-destructive migration)
_ADDITIVE_MIGRATIONS: Dict[str, List[Tuple[str, str, str]]] = {
    # (column_name, sqlite_type, postgres_type)
    "documents": [
        ("session_id", "VARCHAR(64) DEFAULT 'default'", "VARCHAR(64) DEFAULT 'default'"),
        ("domain", "VARCHAR(128) DEFAULT 'general_technical'", "VARCHAR(128) DEFAULT 'general_technical'"),
        ("domain_confidence", "FLOAT DEFAULT 0.0", "DOUBLE PRECISION DEFAULT 0.0"),
        ("classification_summary", "TEXT", "TEXT"),
        ("full_text", "TEXT", "TEXT"),
        ("page_texts_json", "TEXT", "TEXT"),
        ("sync_status", "VARCHAR(48) DEFAULT 'pending'", "VARCHAR(48) DEFAULT 'pending'"),
        ("sync_error", "TEXT", "TEXT"),
        ("last_synced_at", "DATETIME", "TIMESTAMP"),
        ("content_hash", "VARCHAR(64)", "VARCHAR(64)"),
        ("duplicate_of_document_id", "INTEGER", "INTEGER"),
        ("rag_indexed", "BOOLEAN DEFAULT 0", "BOOLEAN DEFAULT FALSE"),
        ("rag_chunk_count", "INTEGER DEFAULT 0", "INTEGER DEFAULT 0"),
        ("failed_pages_json", "TEXT", "TEXT"),
    ],
    "excel_workbook_connections": [
        ("last_snapshot_json", "TEXT", "TEXT"),
    ],
    "microsoft_oauth_connections": [
        ("selected_workbook_url", "VARCHAR(1024)", "VARCHAR(1024)"),
    ],
    "extracted_data": [
        ("structured_json", "TEXT", "TEXT"),
        ("validation_status", "VARCHAR(32) DEFAULT 'valid'", "VARCHAR(32) DEFAULT 'valid'"),
        ("validation_note", "TEXT", "TEXT"),
        ("is_approved", "BOOLEAN DEFAULT 1", "BOOLEAN DEFAULT TRUE"),
        ("updated_at", "DATETIME", "TIMESTAMP"),
    ],
    "processing_jobs": [
        ("target_workbook_path", "VARCHAR(1024)", "VARCHAR(1024)"),
        ("target_worksheet_name", "VARCHAR(256)", "VARCHAR(256)"),
        ("operating_mode", "VARCHAR(32) DEFAULT 'auto'", "VARCHAR(32) DEFAULT 'auto'"),
        ("sync_status", "VARCHAR(48) DEFAULT 'pending'", "VARCHAR(48) DEFAULT 'pending'"),
        ("attempts", "INTEGER DEFAULT 0", "INTEGER DEFAULT 0"),
        ("max_attempts", "INTEGER DEFAULT 3", "INTEGER DEFAULT 3"),
        ("next_retry_at", "DATETIME", "TIMESTAMP"),
        ("worker_id", "VARCHAR(96)", "VARCHAR(96)"),
        ("heartbeat_at", "DATETIME", "TIMESTAMP"),
        ("options_json", "TEXT", "TEXT"),
    ],
    "processing_logs": [
        ("job_id", "VARCHAR(64)", "VARCHAR(64)"),
        ("metadata_json", "TEXT", "TEXT"),
    ],
    "user_settings": [
        ("operating_mode", "VARCHAR(32) DEFAULT 'auto'", "VARCHAR(32) DEFAULT 'auto'"),
        ("default_workbook_path", "VARCHAR(1024)", "VARCHAR(1024)"),
        ("default_workbook_name", "VARCHAR(256)", "VARCHAR(256)"),
        ("default_worksheet_name", "VARCHAR(128)", "VARCHAR(128)"),
        ("create_missing_columns", "BOOLEAN DEFAULT 1", "BOOLEAN DEFAULT TRUE"),
        ("use_excel_com_when_closed", "BOOLEAN DEFAULT 0", "BOOLEAN DEFAULT FALSE"),
        ("excel_disconnected", "BOOLEAN DEFAULT 0", "BOOLEAN DEFAULT FALSE"),
        ("auto_sync_desktop", "BOOLEAN DEFAULT 1", "BOOLEAN DEFAULT TRUE"),
        ("auto_sync_online", "BOOLEAN DEFAULT 1", "BOOLEAN DEFAULT TRUE"),
    ],
}

_LEGACY_GOOGLE_TABLES = (
    "google_oauth_tokens",
    "google_sheet_connections",
    "sheet_sync_audits",
)


def _rebuild_table_without_legacy_constraints(sync_conn, table_name: str, defaults: Dict[str, str]) -> None:
    """Rebuilds a SQLite table to match the current ORM schema while preserving shared rows."""
    table_obj = Base.metadata.tables.get(table_name)
    if table_obj is None:
        return

    res = sync_conn.execute(text(f"PRAGMA table_info({table_name})")).fetchall()
    if not res:
        return

    orm_cols = set(table_obj.columns.keys())
    legacy_blocking = [
        row[1]
        for row in res
        if row[1] not in orm_cols and row[3] == 1 and row[4] is None
    ]
    if not legacy_blocking:
        return

    logger.info(f"Migrating SQLite table '{table_name}' to drop legacy NOT NULL columns: {legacy_blocking}")
    existing_col_names = {row[1] for row in res}
    shared_cols = [c.name for c in table_obj.columns if c.name in existing_col_names]

    tmp_name = f"_mig_bak_{table_name}"
    sync_conn.execute(text(f"DROP TABLE IF EXISTS {tmp_name}"))
    sync_conn.execute(text(f"CREATE TABLE {tmp_name} AS SELECT * FROM {table_name}"))
    sync_conn.execute(text(f"DROP TABLE {table_name}"))
    table_obj.create(sync_conn)

    if shared_cols:
        col_list = ", ".join(shared_cols)
        select_exprs = [
            f"COALESCE({c}, {defaults[c]})" if c in defaults else c
            for c in shared_cols
        ]
        sync_conn.execute(
            text(f"INSERT INTO {table_name} ({col_list}) SELECT {', '.join(select_exprs)} FROM {tmp_name}")
        )
    sync_conn.execute(text(f"DROP TABLE {tmp_name}"))


def _apply_sqlite_migrations(sync_conn) -> None:
    """Safely adds newly introduced columns and drops legacy Google/NOT NULL constraints."""
    for legacy_tbl in _LEGACY_GOOGLE_TABLES:
        sync_conn.execute(text(f"DROP TABLE IF EXISTS {legacy_tbl}"))

    for table_name, columns in _ADDITIVE_MIGRATIONS.items():
        res = sync_conn.execute(text(f"PRAGMA table_info({table_name})"))
        existing_cols = {row[1] for row in res.fetchall()}
        if not existing_cols:
            continue
        for col_name, sqlite_type, _pg_type in columns:
            if col_name not in existing_cols:
                logger.info(f"Applying SQLite migration: ADD COLUMN {table_name}.{col_name}")
                sync_conn.execute(
                    text(f"ALTER TABLE {table_name} ADD COLUMN {col_name} {sqlite_type}")
                )

    _rebuild_table_without_legacy_constraints(
        sync_conn,
        "user_settings",
        {
            "operating_mode": "'auto'",
            "separate_worksheet_per_doc": "0",
            "duplicate_handling": "'update_existing'",
            "create_missing_columns": "1",
            "use_excel_com_when_closed": "0",
        },
    )
    _rebuild_table_without_legacy_constraints(
        sync_conn,
        "processing_jobs",
        {
            "operating_mode": "'auto'",
            "sync_status": "'pending'",
            "cancel_requested": "0",
        },
    )


def _apply_postgres_migrations(sync_conn) -> None:
    """Safely adds newly introduced columns on PostgreSQL without dropping existing rows."""
    for table_name, columns in _ADDITIVE_MIGRATIONS.items():
        res = sync_conn.execute(
            text(
                "SELECT column_name FROM information_schema.columns "
                "WHERE table_schema = 'public' AND table_name = :tbl"
            ),
            {"tbl": table_name},
        )
        existing_cols = {row[0] for row in res.fetchall()}
        if not existing_cols:
            continue
        for col_name, _sqlite_type, pg_type in columns:
            if col_name not in existing_cols:
                logger.info(f"Applying PostgreSQL migration: ADD COLUMN {table_name}.{col_name}")
                sync_conn.execute(
                    text(f"ALTER TABLE {table_name} ADD COLUMN IF NOT EXISTS {col_name} {pg_type}")
                )


# ── Table creation ───────────────────────────────────────────────────────
async def create_tables() -> None:
    """Create all tables and safely migrate existing SQLite or PostgreSQL columns."""
    import app.models.database_models  # noqa: F401

    async with engine.begin() as conn:
        await conn.run_sync(Base.metadata.create_all)
        if _is_sqlite:
            await conn.run_sync(_apply_sqlite_migrations)
        elif _is_postgres:
            await conn.run_sync(_apply_postgres_migrations)
