"""
Pydantic schemas for request / response validation and serialization.
"""

from __future__ import annotations

import datetime
from typing import List, Optional

from pydantic import BaseModel, ConfigDict, Field


# ═══════════════════════════════════════════════════════════════════════════
# Document
# ═══════════════════════════════════════════════════════════════════════════

class DocumentUpload(BaseModel):
    """Response returned after a successful file upload."""

    model_config = ConfigDict(from_attributes=True)

    id: int
    filename: str
    file_path: str
    file_type: str
    file_size: int
    status: str
    upload_time: datetime.datetime
    page_count: Optional[int] = None
    text_content_summary: Optional[str] = None


class DocumentDetail(BaseModel):
    """Full document detail including extracted data counts."""

    model_config = ConfigDict(from_attributes=True)

    id: int
    filename: str
    file_path: str
    file_type: str
    file_size: int
    status: str
    upload_time: datetime.datetime
    processed_time: Optional[datetime.datetime] = None
    page_count: Optional[int] = None
    text_content_summary: Optional[str] = None
    extracted_records_count: int = 0


class DocumentListItem(BaseModel):
    """Lightweight document representation for list views."""

    model_config = ConfigDict(from_attributes=True)

    id: int
    filename: str
    file_type: str
    file_size: int
    status: str
    upload_time: datetime.datetime
    processed_time: Optional[datetime.datetime] = None
    page_count: Optional[int] = None


# ═══════════════════════════════════════════════════════════════════════════
# Processing
# ═══════════════════════════════════════════════════════════════════════════

class ProcessingStage(BaseModel):
    """Single processing stage info."""

    stage: str
    status: str
    message: Optional[str] = None
    timestamp: datetime.datetime


class ProcessingStatus(BaseModel):
    """Aggregate processing state for a document."""

    document_id: int
    overall_status: str
    stages: List[ProcessingStage] = Field(default_factory=list)


class ProcessingHistory(BaseModel):
    """Historical processing record."""

    model_config = ConfigDict(from_attributes=True)

    id: int
    document_id: int
    stage: str
    status: str
    message: Optional[str] = None
    timestamp: datetime.datetime


# ═══════════════════════════════════════════════════════════════════════════
# Extracted Data
# ═══════════════════════════════════════════════════════════════════════════

class ExtractedRecord(BaseModel):
    """Single extracted data item from a document."""

    model_config = ConfigDict(from_attributes=True)

    id: int
    document_id: int
    category: Optional[str] = None
    field_name: str
    value: Optional[str] = None
    unit: Optional[str] = None
    confidence: float = 0.0
    page_number: Optional[int] = None
    source_type: Optional[str] = None


class ExtractedRecordUpdate(BaseModel):
    """Payload for updating an extracted record."""

    category: Optional[str] = None
    field_name: Optional[str] = None
    value: Optional[str] = None
    unit: Optional[str] = None
    confidence: Optional[float] = None
    page_number: Optional[int] = None
    source_type: Optional[str] = None


# ═══════════════════════════════════════════════════════════════════════════
# Excel Generation
# ═══════════════════════════════════════════════════════════════════════════

class ExcelGenerationRequest(BaseModel):
    """Optional filters / settings for Excel export."""

    categories: Optional[List[str]] = None
    include_low_confidence: bool = True
    sheet_per_category: bool = False


class ExcelGenerationResponse(BaseModel):
    """Response after Excel file has been generated."""

    document_id: int
    file_path: str
    record_count: int
    message: str = "Excel file generated successfully."


# ═══════════════════════════════════════════════════════════════════════════
# Chat / RAG
# ═══════════════════════════════════════════════════════════════════════════

class ChatMessage(BaseModel):
    """Incoming chat question."""

    question: str = Field(..., min_length=1, max_length=4096)
    document_ids: Optional[List[int]] = None


class ChatResponse(BaseModel):
    """RAG chatbot answer."""

    answer: str
    sources: List[str] = Field(default_factory=list)
    confidence: float = 0.0


# ═══════════════════════════════════════════════════════════════════════════
# Diagram Analysis
# ═══════════════════════════════════════════════════════════════════════════

class DiagramAnalysis(BaseModel):
    """Result of a diagram / figure analysis."""

    document_id: int
    page_number: int
    diagram_type: Optional[str] = None  # flowchart, graph, schematic, etc.
    description: Optional[str] = None
    extracted_labels: List[str] = Field(default_factory=list)
    confidence: float = 0.0


# ═══════════════════════════════════════════════════════════════════════════
# Dashboard
# ═══════════════════════════════════════════════════════════════════════════

class DashboardStats(BaseModel):
    """Aggregated dashboard statistics."""

    total_documents: int = 0
    processed_documents: int = 0
    total_records: int = 0
    total_diagrams: int = 0
    total_tables: int = 0


# ═══════════════════════════════════════════════════════════════════════════
# Generic
# ═══════════════════════════════════════════════════════════════════════════

class HealthCheck(BaseModel):
    status: str = "healthy"
    version: str = "1.0.0"


class MessageResponse(BaseModel):
    """Generic message envelope."""
    message: str
    detail: Optional[str] = None


# ═══════════════════════════════════════════════════════════════════════════
# Local Excel Automation Schemas
# ═══════════════════════════════════════════════════════════════════════════

class LocalExcelInspectRequest(BaseModel):
    file_path: str

class LocalExcelCreateRequest(BaseModel):
    file_path: str
    sheet_name: str = "Extracted_Data"
    headers: Optional[List[str]] = None

class LocalExcelUpdateRequest(BaseModel):
    document_id: int
    file_path: str
    sheet_name: str
    column_mapping: Optional[dict] = None
