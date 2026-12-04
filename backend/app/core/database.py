"""
Async SQLAlchemy engine, session factory, declarative base,
safe schema migration helper, and FastAPI dependency for database access.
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


_is_sqlite = settings.database_url.startswith("sqlite")
_engine_kwargs: Dict[str, Any] = {
    "echo": False,
    "future": True,
    "pool_pre_ping": True,
    "pool_recycle": 1800,
}
if _is_sqlite:
    _engine_kwargs["connect_args"] = {"check_same_thread": False, "timeout": 30}
else:
    _engine_kwargs["pool_size"] = 5
    _engine_kwargs["max_overflow"] = 10

# ── Engine ───────────────────────────────────────────────────────────────
engine = create_async_engine(settings.database_url, **_engine_kwargs)
attach_sqlite_pragmas(engine)


async def ensure_db_connected(max_retries: int = 3) -> bool:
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
                delay = min(delay * 2.0, 2.0)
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
_SQLITE_MIGRATIONS: Dict[str, List[Tuple[str, str]]] = {
    "documents": [
        ("session_id", "VARCHAR(64) DEFAULT 'default'"),
        ("domain", "VARCHAR(128) DEFAULT 'general_technical'"),
        ("domain_confidence", "FLOAT DEFAULT 0.0"),
        ("classification_summary", "TEXT"),
        ("full_text", "TEXT"),
        ("page_texts_json", "TEXT"),
        ("sync_status", "VARCHAR(48) DEFAULT 'pending'"),
        ("sync_error", "TEXT"),
        ("last_synced_at", "DATETIME"),
        ("content_hash", "VARCHAR(64)"),
        ("duplicate_of_document_id", "INTEGER"),
        ("rag_indexed", "BOOLEAN DEFAULT 0"),
        ("rag_chunk_count", "INTEGER DEFAULT 0"),
        ("failed_pages_json", "TEXT"),
    ],
    "excel_workbook_connections": [
        ("last_snapshot_json", "TEXT"),
    ],
    "extracted_data": [
        ("structured_json", "TEXT"),
        ("validation_status", "VARCHAR(32) DEFAULT 'valid'"),
        ("validation_note", "TEXT"),
        ("is_approved", "BOOLEAN DEFAULT 1"),
        ("updated_at", "DATETIME"),
    ],
    "processing_jobs": [
        ("target_workbook_path", "VARCHAR(1024)"),
        ("target_worksheet_name", "VARCHAR(256)"),
        ("operating_mode", "VARCHAR(32) DEFAULT 'auto'"),
        ("sync_status", "VARCHAR(48) DEFAULT 'pending'"),
        ("attempts", "INTEGER DEFAULT 0"),
        ("max_attempts", "INTEGER DEFAULT 3"),
        ("next_retry_at", "DATETIME"),
        ("worker_id", "VARCHAR(96)"),
        ("heartbeat_at", "DATETIME"),
        ("options_json", "TEXT"),
    ],
    "processing_logs": [
        ("job_id", "VARCHAR(64)"),
        ("metadata_json", "TEXT"),
    ],
    "user_settings": [
        ("operating_mode", "VARCHAR(32) DEFAULT 'auto'"),
        ("default_workbook_path", "VARCHAR(1024)"),
        ("default_workbook_name", "VARCHAR(256)"),
        ("default_worksheet_name", "VARCHAR(128)"),
        ("create_missing_columns", "BOOLEAN DEFAULT 1"),
        ("use_excel_com_when_closed", "BOOLEAN DEFAULT 0"),
        ("excel_disconnected", "BOOLEAN DEFAULT 0"),
        ("auto_sync_desktop", "BOOLEAN DEFAULT 1"),
        ("auto_sync_online", "BOOLEAN DEFAULT 0"),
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

    for table_name, columns in _SQLITE_MIGRATIONS.items():
        res = sync_conn.execute(text(f"PRAGMA table_info({table_name})"))
        existing_cols = {row[1] for row in res.fetchall()}
        if not existing_cols:
            continue
        for col_name, col_type in columns:
            if col_name not in existing_cols:
                logger.info(f"Applying SQLite migration: ADD COLUMN {table_name}.{col_name}")
                sync_conn.execute(
                    text(f"ALTER TABLE {table_name} ADD COLUMN {col_name} {col_type}")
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


# ── Table creation ───────────────────────────────────────────────────────
async def create_tables() -> None:
    """Create all tables and safely migrate existing SQLite columns."""
    import app.models.database_models  # noqa: F401

    async with engine.begin() as conn:
        await conn.run_sync(Base.metadata.create_all)
        if settings.database_url.startswith("sqlite"):
            await conn.run_sync(_apply_sqlite_migrations)
