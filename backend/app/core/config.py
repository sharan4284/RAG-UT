"""
Application configuration loaded from environment variables / .env file.
Uses pydantic-settings for validated, typed configuration.
"""

from pathlib import Path
from functools import lru_cache

from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    """Central application settings sourced from environment / .env."""

    model_config = SettingsConfigDict(
        env_file=".env",
        env_file_encoding="utf-8",
        case_sensitive=False,
        extra="ignore",
    )

    # ── Directory paths ──────────────────────────────────────────────────
    upload_dir: str = "./uploads"
    output_dir: str = "./outputs"
    vector_db_dir: str = "./vector_db"

    # ── Database ─────────────────────────────────────────────────────────
    database_url: str = "sqlite+aiosqlite:///./app.db"

    # ── ML / Embedding ───────────────────────────────────────────────────
    embedding_model: str = "all-MiniLM-L6-v2"

    # ── Optional external AI key ─────────────────────────────────────────
    openai_api_key: str = "your-key-here"

    # ── Upload limits ────────────────────────────────────────────────────
    max_upload_size: int = 104_857_600  # 100 MB

    # ── Application metadata ─────────────────────────────────────────────
    app_title: str = "Intelligent Multimodal RAG Automation"
    app_description: str = (
        "Backend API for document ingestion, multimodal extraction, "
        "RAG-powered chat, and automated Excel report generation."
    )
    app_version: str = "1.0.0"

    # ── Derived helpers ──────────────────────────────────────────────────
    @property
    def upload_path(self) -> Path:
        return Path(self.upload_dir).resolve()

    @property
    def output_path(self) -> Path:
        return Path(self.output_dir).resolve()

    @property
    def vector_db_path(self) -> Path:
        return Path(self.vector_db_dir).resolve()


@lru_cache(maxsize=1)
def get_settings() -> Settings:
    """Return a cached singleton of the application settings."""
    return Settings()
