"""
Pydantic schemas for PDF/Image-to-Microsoft-Excel API endpoints.
"""

from __future__ import annotations

import datetime
from typing import Any, Dict, List, Optional
from pydantic import BaseModel, ConfigDict, Field


class HealthCheck(BaseModel):
    status: str
    version: str


class MessageResponse(BaseModel):
    message: str
    detail: Optional[str] = None


class DocumentUpload(BaseModel):
    model_config = ConfigDict(from_attributes=True)

    id: int
    filename: str
    file_path: str
    file_type: str
    file_size: int
    status: str
    sync_status: str = "pending"
    upload_time: datetime.datetime
    page_count: Optional[int] = None
    domain: Optional[str] = None
    text_content_summary: Optional[str] = None


class DocumentDetail(BaseModel):
    model_config = ConfigDict(from_attributes=True)

    id: int
    filename: str
    file_path: str
    file_type: str
    file_size: int
    status: str
    sync_status: str = "pending"
    sync_error: Optional[str] = None
    last_synced_at: Optional[datetime.datetime] = None
    upload_time: datetime.datetime
    processed_time: Optional[datetime.datetime] = None
    page_count: Optional[int] = None
    domain: Optional[str] = None
    domain_confidence: Optional[float] = 0.0
    records_extracted: int = 0
    classification_summary: Optional[str] = None
    text_content_summary: Optional[str] = None
    extracted_records_count: int = 0
    extracted_tables_count: int = 0
    extracted_diagrams_count: int = 0
    content_hash: Optional[str] = None
    duplicate_of_document_id: Optional[int] = None
    rag_indexed: bool = False
    rag_chunk_count: int = 0
    rag_retrieval_count: int = 0
    failed_pages: List[Dict[str, Any]] = Field(default_factory=list)
    engineering_summary: Optional[Dict[str, Any]] = None


class RagQueryRequest(BaseModel):
    query: str
    top_k: int = 6
    chunk_type: Optional[str] = None
    page_number: Optional[int] = None
    cross_document: bool = False


class DocumentListItem(BaseModel):
    model_config = ConfigDict(from_attributes=True)

    id: int
    filename: str
    file_type: str
    file_size: int
    status: str
    sync_status: str = "pending"
    sync_error: Optional[str] = None
    last_synced_at: Optional[datetime.datetime] = None
    upload_time: datetime.datetime
    processed_time: Optional[datetime.datetime] = None
    page_count: Optional[int] = None
    domain: Optional[str] = None
    domain_confidence: Optional[float] = 0.0
    records_extracted: int = 0


class ProcessingStage(BaseModel):
    stage: str
    status: str
    message: Optional[str] = None
    job_id: Optional[str] = None
    timestamp: datetime.datetime


class ProcessingStatus(BaseModel):
    document_id: int
    job_id: Optional[str] = None
    overall_status: str
    sync_status: str = "pending"
    current_stage: Optional[str] = None
    progress_percent: int = 0
    stages: List[ProcessingStage] = Field(default_factory=list)


class ProcessingJobItem(BaseModel):
    model_config = ConfigDict(from_attributes=True)

    id: str
    document_id: int
    status: str
    current_stage: str
    progress_percent: int = 0
    target_workbook_path: Optional[str] = None
    target_worksheet_name: Optional[str] = None
    operating_mode: str = "auto"
    sync_status: str = "pending"
    error_message: Optional[str] = None
    cancel_requested: bool = False
    started_at: Optional[datetime.datetime] = None
    completed_at: Optional[datetime.datetime] = None
    created_at: datetime.datetime
    records_extracted: int = 0


class ExtractedRecord(BaseModel):
    model_config = ConfigDict(from_attributes=True)

    id: int
    document_id: int
    category: Optional[str] = None
    field_name: str
    value: Optional[str] = None
    unit: Optional[str] = None
    confidence: float
    page_number: Optional[int] = None
    source_type: Optional[str] = None
    structured_json: Optional[str] = None
    validation_status: str = "valid"
    validation_note: Optional[str] = None
    is_approved: bool = True
    created_at: datetime.datetime


class ExtractedRecordUpdate(BaseModel):
    field_name: Optional[str] = None
    value: Optional[str] = None
    unit: Optional[str] = None
    category: Optional[str] = None
    structured_json: Optional[str] = None
    validation_status: Optional[str] = None
    validation_note: Optional[str] = None
    is_approved: Optional[bool] = None


class ExtractedTableItem(BaseModel):
    id: int
    document_id: int
    page_number: int
    table_index: int
    title: Optional[str] = None
    category: Optional[str] = None
    headers: List[str]
    rows: List[List[str]]
    row_count: int
    col_count: int
    confidence: float
    extraction_method: str


# ── Local Microsoft Excel Schemas ──────────────────────────────────────────

class ExcelConnectRequest(BaseModel):
    file_path: str
    worksheet_name: Optional[str] = None
    operating_mode: str = "auto"
    separate_worksheet_per_doc: bool = False
    duplicate_handling: str = "update_existing"
    create_missing_columns: bool = True


class ExcelAutoConnectRequest(BaseModel):
    open_in_desktop: bool = False


class ExcelCreateWorkbookRequest(BaseModel):
    file_path: str
    worksheet_name: str = "Extracted_Data"
    headers: Optional[List[str]] = None
    operating_mode: str = "auto"


class ExcelCreateWorksheetRequest(BaseModel):
    file_path: str
    worksheet_name: str
    headers: Optional[List[str]] = None


class ExcelSuggestMappingRequest(BaseModel):
    document_id: int
    file_path: Optional[str] = None
    worksheet_name: Optional[str] = None


class ExcelUpdateRequest(BaseModel):
    document_id: int
    file_path: Optional[str] = None
    worksheet_name: Optional[str] = None
    column_mapping: Optional[Dict[str, str]] = None
    record_ids: Optional[List[int]] = None
    separate_worksheet_per_doc: Optional[bool] = None
    duplicate_handling: Optional[str] = None
    create_missing_columns: bool = True
    force_incompatible_columns: bool = False
    include_unapproved: bool = False


class ExcelWorkbookConnectionItem(BaseModel):
    model_config = ConfigDict(from_attributes=True)

    id: int
    workbook_name: str
    file_path: str
    default_worksheet: str
    operating_mode: str
    separate_worksheet_per_doc: bool
    duplicate_handling: str
    create_missing_columns: bool
    is_active: bool
    sheets_json: Optional[str] = None
    total_rows_inserted: int
    last_saved_at: Optional[datetime.datetime] = None


class ExcelSyncAuditItem(BaseModel):
    model_config = ConfigDict(from_attributes=True)

    id: int
    document_id: int
    workbook_name: str
    file_path: str
    worksheet_name: str
    engine_used: str
    operating_mode: str
    rows_inserted: int
    rows_updated: int
    duplicates_skipped: int
    columns_added: int
    total_rows_after: int
    inserted_row_numbers_json: Optional[str] = None
    verified: bool
    verification_details: Optional[str] = None
    status: str
    error_message: Optional[str] = None
    created_at: datetime.datetime


class UserSettingsUpdateRequest(BaseModel):
    operating_mode: Optional[str] = None
    default_workbook_path: Optional[str] = None
    default_worksheet_name: Optional[str] = None
    separate_worksheet_per_doc: Optional[bool] = None
    duplicate_handling: Optional[str] = None
    create_missing_columns: Optional[bool] = None
    use_excel_com_when_closed: Optional[bool] = None
    auto_sync_desktop: Optional[bool] = None
    auto_sync_online: Optional[bool] = None


# ── Authentication, Paired Windows Agent & Bidirectional Sync Schemas ──────

class UserRegisterRequest(BaseModel):
    username: str
    email: str
    password: str


class UserLoginRequest(BaseModel):
    username_or_email: str
    password: str


class AgentPairCodeRequest(BaseModel):
    device_name: Optional[str] = None


class AgentPairExchangeRequest(BaseModel):
    pairing_code: str
    device_name: str = "Windows-Desktop"
    machine_id: str = "win32-unknown"


class ConflictResolveRequest(BaseModel):
    resolution: str  # keep_excel | keep_app
