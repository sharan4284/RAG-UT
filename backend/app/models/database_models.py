"""
SQLAlchemy ORM models for the application database.
"""

import datetime
from typing import Optional

from sqlalchemy import (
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
    """Uploaded document metadata."""

    __tablename__ = "documents"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    filename: str = Column(String(512), nullable=False, index=True)
    file_path: str = Column(String(1024), nullable=False)
    file_type: str = Column(String(32), nullable=False)  # pdf | image
    file_size: int = Column(Integer, nullable=False)
    status: str = Column(
        String(32), nullable=False, default="uploaded"
    )  # uploaded | processing | completed | failed
    upload_time: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )
    processed_time: Optional[datetime.datetime] = Column(
        DateTime(timezone=True), nullable=True
    )
    page_count: Optional[int] = Column(Integer, nullable=True, default=0)
    text_content_summary: Optional[str] = Column(Text, nullable=True)

    # ── Relationships ────────────────────────────────────────────────────
    extracted_data = relationship(
        "ExtractedData",
        back_populates="document",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    processing_logs = relationship(
        "ProcessingLog",
        back_populates="document",
        cascade="all, delete-orphan",
        lazy="selectin",
    )
    chat_history = relationship(
        "ChatHistory",
        back_populates="document",
        cascade="all, delete-orphan",
        lazy="selectin",
    )


class ExtractedData(Base):
    """Individual data record extracted from a document."""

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
    source_type: Optional[str] = Column(
        String(64), nullable=True
    )  # text | table | diagram | image
    created_at: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )

    document = relationship("Document", back_populates="extracted_data")


class ProcessingLog(Base):
    """Audit log for each processing stage of a document."""

    __tablename__ = "processing_logs"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    document_id: int = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=False, index=True
    )
    stage: str = Column(String(128), nullable=False)  # e.g. "text_extraction"
    status: str = Column(
        String(32), nullable=False, default="started"
    )  # started | completed | failed
    message: Optional[str] = Column(Text, nullable=True)
    timestamp: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )

    document = relationship("Document", back_populates="processing_logs")


class ChatHistory(Base):
    """Persisted RAG chat interactions."""

    __tablename__ = "chat_history"

    id: int = Column(Integer, primary_key=True, autoincrement=True, index=True)
    document_id: Optional[int] = Column(
        Integer, ForeignKey("documents.id", ondelete="CASCADE"), nullable=True, index=True
    )
    question: str = Column(Text, nullable=False)
    answer: str = Column(Text, nullable=False)
    sources: Optional[str] = Column(Text, nullable=True)  # JSON-encoded list
    timestamp: datetime.datetime = Column(
        DateTime(timezone=True), server_default=func.now(), nullable=False
    )

    document = relationship("Document", back_populates="chat_history")
