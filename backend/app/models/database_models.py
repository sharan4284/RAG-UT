"""
SQLAlchemy ORM models for PDF/Image-to-Microsoft-Excel Automation.
Zero Google dependencies; persists uploaded documents, OCR/Vision extractions,
2D tables, diagrams, processing jobs, local Excel workbook connections, sync audits, and settings.
"""

import datetime
from typing import Optional

from sqlalchemy import (
    Boolean,
    Column,
    DateTime,
    Float,
    ForeignKey,
    Integer,
    String,
    Text,
    func,
)
from sqlalchemy.orm import relationship

from app.core.database import Base


class Document(Base):
    __tablename__ = "documents"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    session_id: str = Column(String(64), nullable=False, default="default", index=True)
    filename: str = Column(String(512), nullable=False, index=True)
    file_path: str = Column(String(1024), nullable=False)
    file_type: str = Column(String(32), nullable=False)  # pdf | image
    file_size: int = Column(Integer, nullable=False)
    status: str = Column(String(32), nullable=False, default="uploaded")
    upload_time: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )
    processed_time: Optional[datetime.datetime] = Column(DateTime(timezone=True), nullable=True)
    page_count: Optional[int] = Column(Integer, nullable=True, default=0)
    text_content_summary: Optional[str] = Column(Text, nullable=True)

    domain: Optional[str] = Column(String(128), nullable=True, default="general_technical")
    domain_confidence: Optional[float] = Column(Float, nullable=True, default=0.0)
    classification_summary: Optional[str] = Column(Text, nullable=True)
    full_text: Optional[str] = Column(Text, nullable=True)
    page_texts_json: Optional[str] = Column(Text, nullable=True)

    # Document identification & RAG indexing status
    content_hash: Optional[str] = Column(String(64), nullable=True, index=True)
    duplicate_of_document_id: Optional[int] = Column(Integer, nullable=True)
    rag_indexed: bool = Column(Boolean, nullable=False, default=False)
    rag_chunk_count: int = Column(Integer, nullable=False, default=0)
    failed_pages_json: Optional[str] = Column(Text, nullable=True)

    # Actual Excel sync confirmation status
    sync_status: str = Column(String(48), nullable=False, default="pending")
    sync_error: Optional[str] = Column(Text, nullable=True)
    last_synced_at: Optional[datetime.datetime] = Column(DateTime(timezone=True), nullable=True)

    extracted_data = relationship(
        "ExtractedData", back_populates="document", cascade="all, delete-orphan", lazy="selectin"
    )
    extracted_tables = relationship(
        "ExtractedTable", back_populates="document", cascade="all, delete-orphan", lazy="selectin"
    )
    extracted_diagrams = relationship(
        "ExtractedDiagram", back_populates="document", cascade="all, delete-orphan", lazy="selectin"
    )
    document_chunks = relationship(
        "DocumentChunk", back_populates="document", cascade="all, delete-orphan", lazy="selectin"
    )
    rag_retrievals = relationship(
        "RagRetrievalLog", back_populates="document", cascade="all, delete-orphan", lazy="selectin"
    )
    processing_jobs = relationship(
        "ProcessingJob", back_populates="document", cascade="all, delete-orphan", lazy="selectin"
    )
    processing_logs = relationship(
        "ProcessingLog", back_populates="document", cascade="all, delete-orphan", lazy="selectin"
    )


class ExtractedData(Base):
    __tablename__ = "extracted_data"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    document_id: int = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=False, index=True
    )
    category: Optional[str] = Column(String(256), nullable=True)
    field_name: str = Column(String(512), nullable=False)
    value: Optional[str] = Column(Text, nullable=True)
    unit: Optional[str] = Column(String(128), nullable=True)
    confidence: float = Column(Float, nullable=False, default=0.0)
    page_number: Optional[int] = Column(Integer, nullable=True)
    source_type: Optional[str] = Column(String(64), nullable=True)
    structured_json: Optional[str] = Column(Text, nullable=True)
    validation_status: str = Column(String(32), nullable=False, default="valid")
    validation_note: Optional[str] = Column(Text, nullable=True)
    is_approved: bool = Column(Boolean, nullable=False, default=True)
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )
    updated_at: Optional[datetime.datetime] = Column(
        DateTime(timezone=True), onupdate=func.now(), nullable=True
    )

    document = relationship("Document", back_populates="extracted_data")


class ExtractedTable(Base):
    __tablename__ = "extracted_tables"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    document_id: int = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=False, index=True
    )
    page_number: int = Column(Integer, nullable=False, default=1)
    table_index: int = Column(Integer, nullable=False, default=1)
    title: Optional[str] = Column(String(256), nullable=True)
    category: Optional[str] = Column(String(128), nullable=True)
    headers_json: str = Column(Text, nullable=False)
    rows_json: str = Column(Text, nullable=False)
    row_count: int = Column(Integer, nullable=False, default=0)
    col_count: int = Column(Integer, nullable=False, default=0)
    confidence: float = Column(Float, nullable=False, default=0.9)
    extraction_method: str = Column(String(64), nullable=False, default="pdfplumber")
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )

    document = relationship("Document", back_populates="extracted_tables")


class ExtractedDiagram(Base):
    __tablename__ = "extracted_diagrams"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    document_id: int = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=False, index=True
    )
    page_number: int = Column(Integer, nullable=False, default=1)
    diagram_index: int = Column(Integer, nullable=False, default=1)
    filename: str = Column(String(512), nullable=False)
    image_path: str = Column(String(1024), nullable=False)
    image_url: str = Column(String(1024), nullable=False)
    diagram_type: str = Column(String(128), nullable=False, default="technical_diagram")
    provider: str = Column(String(64), nullable=False, default="local_cv_ocr")
    description: Optional[str] = Column(Text, nullable=True)
    components_json: Optional[str] = Column(Text, nullable=True)
    connections_json: Optional[str] = Column(Text, nullable=True)
    symbols_json: Optional[str] = Column(Text, nullable=True)
    labels_json: Optional[str] = Column(Text, nullable=True)
    measurements_json: Optional[str] = Column(Text, nullable=True)
    confidence: float = Column(Float, nullable=False, default=0.0)
    needs_review: bool = Column(Boolean, nullable=False, default=False)
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )

    document = relationship("Document", back_populates="extracted_diagrams")


class ProcessingJob(Base):
    __tablename__ = "processing_jobs"

    id: str = Column(String(64), primary_key=True, index=True)
    document_id: int = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=False, index=True
    )
    status: str = Column(String(48), nullable=False, default="queued")
    current_stage: str = Column(String(64), nullable=False, default="queued")
    progress_percent: int = Column(Integer, nullable=False, default=0)
    target_workbook_path: Optional[str] = Column(String(1024), nullable=True)
    target_worksheet_name: Optional[str] = Column(String(256), nullable=True)
    operating_mode: str = Column(String(32), nullable=False, default="auto")  # auto | review
    sync_status: str = Column(String(48), nullable=False, default="pending")
    error_message: Optional[str] = Column(Text, nullable=True)
    cancel_requested: bool = Column(Boolean, nullable=False, default=False)
    attempts: int = Column(Integer, nullable=False, default=0)
    max_attempts: int = Column(Integer, nullable=False, default=3)
    next_retry_at: Optional[datetime.datetime] = Column(DateTime(timezone=True), nullable=True)
    worker_id: Optional[str] = Column(String(96), nullable=True)
    heartbeat_at: Optional[datetime.datetime] = Column(DateTime(timezone=True), nullable=True)
    options_json: Optional[str] = Column(Text, nullable=True)
    started_at: Optional[datetime.datetime] = Column(DateTime(timezone=True), nullable=True)
    completed_at: Optional[datetime.datetime] = Column(DateTime(timezone=True), nullable=True)
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )

    document = relationship("Document", back_populates="processing_jobs")


class ProcessingLog(Base):
    __tablename__ = "processing_logs"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    document_id: int = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=False, index=True
    )
    job_id: Optional[str] = Column(String(64), nullable=True, index=True)
    stage: str = Column(String(128), nullable=False)
    status: str = Column(String(32), nullable=False, default="started")
    message: Optional[str] = Column(Text, nullable=True)
    metadata_json: Optional[str] = Column(Text, nullable=True)
    timestamp: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )

    document = relationship("Document", back_populates="processing_logs")


class ExtractionAuditLog(Base):
    __tablename__ = "extraction_audit_logs"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    extracted_record_id: int = Column(
        Integer, ForeignKey("extracted_data.id", ondelete="CASCADE"), nullable=False, index=True
    )
    document_id: int = Column(Integer, nullable=False, index=True)
    field_name: str = Column(String(512), nullable=False)
    old_value: Optional[str] = Column(Text, nullable=True)
    new_value: Optional[str] = Column(Text, nullable=True)
    old_status: Optional[str] = Column(String(32), nullable=True)
    new_status: Optional[str] = Column(String(32), nullable=True)
    changed_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )


class ExcelWorkbookConnection(Base):
    """Registered and explicitly approved local Microsoft Excel workbooks (.xlsx / .xlsm)."""

    __tablename__ = "excel_workbook_connections"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    session_id: str = Column(String(64), nullable=False, default="default", index=True)
    workbook_name: str = Column(String(256), nullable=False)
    file_path: str = Column(String(1024), nullable=False, index=True)
    default_worksheet: str = Column(String(128), nullable=False, default="Sheet1")
    operating_mode: str = Column(String(32), nullable=False, default="auto")  # auto | review
    separate_worksheet_per_doc: bool = Column(Boolean, nullable=False, default=True)
    duplicate_handling: str = Column(String(32), nullable=False, default="update_existing")
    create_missing_columns: bool = Column(Boolean, nullable=False, default=True)
    is_active: bool = Column(Boolean, nullable=False, default=True)
    sheets_json: Optional[str] = Column(Text, nullable=True)
    column_mappings_json: Optional[str] = Column(Text, nullable=True)
    last_snapshot_json: Optional[str] = Column(Text, nullable=True)
    total_rows_inserted: int = Column(Integer, nullable=False, default=0)
    last_saved_at: Optional[datetime.datetime] = Column(DateTime(timezone=True), nullable=True)
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )


class ExcelSyncAudit(Base):
    """Persistent verification audit for every Microsoft Excel write & save."""

    __tablename__ = "excel_sync_audits"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    session_id: str = Column(String(64), nullable=False, default="default", index=True)
    document_id: int = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=False, index=True
    )
    workbook_name: str = Column(String(256), nullable=False)
    file_path: str = Column(String(1024), nullable=False)
    worksheet_name: str = Column(String(128), nullable=False)
    engine_used: str = Column(String(64), nullable=False, default="openpyxl")  # xlwings_live | openpyxl
    operating_mode: str = Column(String(32), nullable=False, default="auto")
    rows_inserted: int = Column(Integer, nullable=False, default=0)
    rows_updated: int = Column(Integer, nullable=False, default=0)
    duplicates_skipped: int = Column(Integer, nullable=False, default=0)
    columns_added: int = Column(Integer, nullable=False, default=0)
    total_rows_after: int = Column(Integer, nullable=False, default=0)
    inserted_row_numbers_json: Optional[str] = Column(Text, nullable=True)
    column_mapping_json: Optional[str] = Column(Text, nullable=True)
    backup_path: Optional[str] = Column(String(1024), nullable=True)
    live_excel_updated: bool = Column(Boolean, nullable=False, default=False)
    verified: bool = Column(Boolean, nullable=False, default=False)
    verification_details: Optional[str] = Column(Text, nullable=True)
    status: str = Column(String(32), nullable=False, default="Synchronized")
    error_message: Optional[str] = Column(Text, nullable=True)
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )


class UserSettings(Base):
    """Persistent Excel automation settings per isolated workspace session."""

    __tablename__ = "user_settings"

    id: int = Column(Integer, primary_key=True, autoincrement=True)
    session_id: str = Column(String(64), nullable=False, unique=True, index=True)
    operating_mode: str = Column(String(32), nullable=False, default="auto")  # auto | review
    default_workbook_path: Optional[str] = Column(String(1024), nullable=True)
    default_workbook_name: Optional[str] = Column(String(256), nullable=True)
    default_worksheet_name: Optional[str] = Column(String(128), nullable=True)
    separate_worksheet_per_doc: bool = Column(Boolean, nullable=False, default=True)
    duplicate_handling: str = Column(String(32), nullable=False, default="update_existing")
    create_missing_columns: bool = Column(Boolean, nullable=False, default=True)
    use_excel_com_when_closed: bool = Column(Boolean, nullable=False, default=False)
    excel_disconnected: bool = Column(Boolean, nullable=False, default=False)
    auto_sync_desktop: bool = Column(Boolean, nullable=False, default=True)
    auto_sync_online: bool = Column(Boolean, nullable=False, default=True)
    updated_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), onupdate=func.now(), nullable=False
    )


class PendingExcelUpdate(Base):
    """Persistent retry queue when Excel is disconnected or workbook is locked."""

    __tablename__ = "pending_excel_updates"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    session_id: str = Column(String(64), nullable=False, default="default", index=True)
    document_id: int = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=False, index=True
    )
    target_file_path: Optional[str] = Column(String(1024), nullable=True)
    worksheet_name: Optional[str] = Column(String(128), nullable=True)
    payload_json: str = Column(Text, nullable=False)
    column_mapping_json: Optional[str] = Column(Text, nullable=True)
    duplicate_handling: str = Column(String(32), nullable=False, default="update_existing")
    status: str = Column(String(32), nullable=False, default="pending")  # pending | completed | failed
    attempts: int = Column(Integer, nullable=False, default=0)
    last_error: Optional[str] = Column(Text, nullable=True)
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )
    updated_at: Optional[datetime.datetime] = Column(
        DateTime(timezone=True), onupdate=func.now(), nullable=True
    )


class DocumentChunk(Base):
    """Persistent structure-aware RAG chunk and embedding reference stored in ChromaDB."""

    __tablename__ = "document_chunks"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    document_id: int = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=False, index=True
    )
    session_id: str = Column(String(64), nullable=False, default="default", index=True)
    chunk_index: int = Column(Integer, nullable=False, default=0)
    chunk_type: str = Column(String(48), nullable=False, default="text_section")  # text_section | table | diagram
    page_number: int = Column(Integer, nullable=False, default=1)
    section_heading: Optional[str] = Column(String(512), nullable=True)
    table_title: Optional[str] = Column(String(512), nullable=True)
    headers_json: Optional[str] = Column(Text, nullable=True)
    content: str = Column(Text, nullable=False)
    metadata_json: Optional[str] = Column(Text, nullable=True)
    token_count: int = Column(Integer, nullable=False, default=0)
    embedding_model: str = Column(String(128), nullable=False, default="all-MiniLM-L6-v2")
    embedding_dim: int = Column(Integer, nullable=False, default=384)
    vector_id: str = Column(String(128), nullable=False, index=True)
    embedding_json: Optional[str] = Column(Text, nullable=True)
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )

    document = relationship("Document", back_populates="document_chunks")


class RagRetrievalLog(Base):
    """Persistent log of semantic/hybrid retrieval queries and contextual RAG analysis."""

    __tablename__ = "rag_retrieval_logs"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    document_id: int = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=False, index=True
    )
    session_id: str = Column(String(64), nullable=False, default="default", index=True)
    query_text: str = Column(Text, nullable=False)
    retrieval_strategy: str = Column(String(64), nullable=False, default="hybrid_dense_bm25_rrf")
    retrieved_count: int = Column(Integer, nullable=False, default=0)
    retrieved_chunks_json: Optional[str] = Column(Text, nullable=True)
    context_summary: Optional[str] = Column(Text, nullable=True)
    analysis_provider: str = Column(String(64), nullable=False, default="grounded_local_rag")
    structured_findings_count: int = Column(Integer, nullable=False, default=0)
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )

    document = relationship("Document", back_populates="rag_retrievals")


class UserAccount(Base):
    """Multi-user account isolating documents, workbooks, sync audits, and paired Windows Excel agents."""

    __tablename__ = "user_accounts"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    username: str = Column(String(128), nullable=False, unique=True, index=True)
    email: str = Column(String(256), nullable=False, unique=True, index=True)
    password_hash: str = Column(String(512), nullable=False)
    role: str = Column(String(32), nullable=False, default="user")
    is_active: bool = Column(Boolean, nullable=False, default=True)
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )


class AgentPairingToken(Base):
    """Short-lived one-time pairing code binding a local Windows Excel Agent to an authenticated session."""

    __tablename__ = "agent_pairing_tokens"

    id: int = Column(Integer, primary_key=True, autoincrement=True)
    session_id: str = Column(String(64), nullable=False, index=True)
    user_id: Optional[int] = Column(Integer, nullable=True, index=True)
    pairing_code: str = Column(String(32), nullable=False, unique=True, index=True)
    claimed: bool = Column(Boolean, nullable=False, default=False)
    device_name: Optional[str] = Column(String(256), nullable=True)
    expires_at: datetime.datetime = Column(DateTime(timezone=True), nullable=False)
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )


class ExcelAgentDevice(Base):
    """Registered Windows Local Excel Agent paired to a specific user workspace."""

    __tablename__ = "excel_agent_devices"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    session_id: str = Column(String(64), nullable=False, index=True)
    user_id: Optional[int] = Column(Integer, nullable=True, index=True)
    device_name: str = Column(String(256), nullable=False)
    machine_id: str = Column(String(128), nullable=False)
    agent_token_hash: str = Column(String(128), nullable=False, unique=True, index=True)
    excel_installed: bool = Column(Boolean, nullable=False, default=False)
    excel_status: str = Column(String(64), nullable=False, default="OFFLINE")
    open_workbooks_json: Optional[str] = Column(Text, nullable=True)
    is_online: bool = Column(Boolean, nullable=False, default=False)
    last_seen_at: Optional[datetime.datetime] = Column(DateTime(timezone=True), nullable=True)
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )


class ExcelSyncConflict(Base):
    """Bidirectional edit conflict record when both Excel and Web App modify the same row."""

    __tablename__ = "excel_sync_conflicts"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    session_id: str = Column(String(64), nullable=False, index=True)
    document_id: Optional[int] = Column(Integer, nullable=True, index=True)
    workbook_connection_id: Optional[int] = Column(Integer, nullable=True, index=True)
    extracted_record_id: Optional[int] = Column(Integer, nullable=True)
    worksheet_name: str = Column(String(128), nullable=False)
    row_number: Optional[int] = Column(Integer, nullable=True)
    primary_key: Optional[str] = Column(String(256), nullable=True)
    column_name: str = Column(String(256), nullable=False)
    app_value: Optional[str] = Column(Text, nullable=True)
    excel_value: Optional[str] = Column(Text, nullable=True)
    status: str = Column(String(32), nullable=False, default="open")  # open | resolved_excel | resolved_app
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )
    resolved_at: Optional[datetime.datetime] = Column(DateTime(timezone=True), nullable=True)


class RailwaySignalRecord(Base):
    """Structured per-signal computer vision + multimodal analysis output (human-verified before ops)."""

    __tablename__ = "railway_signal_records"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    document_id: int = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=False, index=True
    )
    session_id: str = Column(String(64), nullable=False, default="default", index=True)
    image_filename: str = Column(String(512), nullable=False)
    signal_id: Optional[str] = Column(String(128), nullable=True)
    signal_type: Optional[str] = Column(String(128), nullable=True)
    signal_head_number: Optional[int] = Column(Integer, nullable=True)
    visible_light_color_json: str = Column(Text, nullable=False, default="[]")
    illumination_status: str = Column(String(48), nullable=False, default="UNKNOWN")
    light_positions_json: str = Column(Text, nullable=False, default="[]")
    visible_aspect_count: Optional[int] = Column(Integer, nullable=True)
    extracted_text_json: str = Column(Text, nullable=False, default="[]")
    confidence_score: Optional[float] = Column(Float, nullable=True)
    verification_status: str = Column(String(48), nullable=False, default="REVIEW_REQUIRED")
    image_reference: str = Column(String(1024), nullable=False)
    bbox_json: Optional[str] = Column(Text, nullable=True)
    analysis_notes: Optional[str] = Column(Text, nullable=True)
    extraction_timestamp: str = Column(String(64), nullable=False)
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )
    updated_at: Optional[datetime.datetime] = Column(
        DateTime(timezone=True), onupdate=func.now(), nullable=True
    )


class WorkerHeartbeat(Base):
    """Persistent worker heartbeat and resource telemetry for restart/crash recovery."""

    __tablename__ = "worker_heartbeats"

    worker_id: str = Column(String(96), primary_key=True)
    status: str = Column(String(32), nullable=False, default="starting")  # starting | running | idle | stopping | stopped
    active_job_id: Optional[str] = Column(String(64), nullable=True)
    jobs_processed: int = Column(Integer, nullable=False, default=0)
    memory_mb: Optional[float] = Column(Float, nullable=True)
    cpu_percent: Optional[float] = Column(Float, nullable=True)
    queue_backend: str = Column(String(32), nullable=False, default="database")  # database | redis+database
    last_heartbeat_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )


class MicrosoftOAuthConnection(Base):
    """Server-side encrypted Microsoft Graph OAuth 2.0 connection & selected OneDrive workbook."""

    __tablename__ = "microsoft_oauth_connections"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    session_id: str = Column(String(64), nullable=False, unique=True, index=True)
    user_id: Optional[int] = Column(Integer, nullable=True, index=True)
    microsoft_user_name: Optional[str] = Column(String(256), nullable=True)
    microsoft_user_email: Optional[str] = Column(String(256), nullable=True)
    drive_type: Optional[str] = Column(String(64), nullable=True)  # personal | business | sharepoint
    encrypted_access_token: str = Column(Text, nullable=False)
    encrypted_refresh_token: Optional[str] = Column(Text, nullable=True)
    token_expires_at: Optional[datetime.datetime] = Column(DateTime(timezone=True), nullable=True)
    scope: Optional[str] = Column(Text, nullable=True)
    selected_item_id: Optional[str] = Column(String(256), nullable=True)
    selected_drive_id: Optional[str] = Column(String(256), nullable=True)
    selected_workbook_name: Optional[str] = Column(String(256), nullable=True)
    selected_workbook_url: Optional[str] = Column(String(1024), nullable=True)
    selected_worksheet_name: Optional[str] = Column(String(128), nullable=True)
    workbook_session_id: Optional[str] = Column(String(512), nullable=True)
    is_connected: bool = Column(Boolean, nullable=False, default=True)
    last_error: Optional[str] = Column(Text, nullable=True)
    last_synced_at: Optional[datetime.datetime] = Column(DateTime(timezone=True), nullable=True)
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )
    updated_at: Optional[datetime.datetime] = Column(
        DateTime(timezone=True), onupdate=func.now(), nullable=True
    )


class SyncDestinationStatus(Base):
    """Independent synchronization state per document and destination (desktop | online)."""

    __tablename__ = "sync_destination_statuses"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    session_id: str = Column(String(64), nullable=False, default="default", index=True)
    document_id: int = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=False, index=True
    )
    destination: str = Column(String(32), nullable=False, index=True)  # desktop | online
    status: str = Column(String(32), nullable=False, default="PENDING")  # PENDING|PROCESSING|SYNCING|SYNCED|FAILED|RETRYING|REVIEW_REQUIRED
    target_workbook: Optional[str] = Column(String(512), nullable=True)
    target_worksheet: Optional[str] = Column(String(128), nullable=True)
    payload_hash: Optional[str] = Column(String(64), nullable=True)
    rows_synced: int = Column(Integer, nullable=False, default=0)
    rows_updated: int = Column(Integer, nullable=False, default=0)
    duplicates_skipped: int = Column(Integer, nullable=False, default=0)
    retry_count: int = Column(Integer, nullable=False, default=0)
    last_error: Optional[str] = Column(Text, nullable=True)
    last_synced_at: Optional[datetime.datetime] = Column(DateTime(timezone=True), nullable=True)
    updated_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), onupdate=func.now(), nullable=False
    )


class RailwayGraphArtifact(Base):
    """Persistent PostgreSQL/SQLite storage for Railway Graph JSON, verification reviews, and sign-offs.
    Survives ephemeral container restarts (/tmp wipes) on Render Free tier."""

    __tablename__ = "railway_graph_artifacts"

    document_id: int = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), primary_key=True, index=True
    )
    session_id: str = Column(String(64), nullable=False, default="default", index=True)
    graph_json: str = Column(Text, nullable=False)
    updated_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), onupdate=func.now(), nullable=False
    )
