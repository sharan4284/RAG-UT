"""
FastAPI Main Application Entry Point.
Initializes middleware, database schemas, static asset mounts,
and registers REST API endpoints.
"""

import os
import logging
from contextlib import asynccontextmanager
from pathlib import Path

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles

from app.core.config import get_settings
from app.core.database import create_tables
from app.api.routes import router as api_router
from app.models.schemas import HealthCheck

# Configure structured logging
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s"
)
logger = logging.getLogger("rag_automation")
settings = get_settings()


@asynccontextmanager
async def lifespan(app: FastAPI):
    """Lifecycle hook for startup initialization and shutdown teardown."""
    logger.info("Initializing Intelligent Multimodal RAG Automation platform...")

    # Ensure required runtime storage directories exist
    upload_path = Path(settings.upload_dir).resolve()
    output_path = Path(settings.output_dir).resolve()
    vector_path = Path(settings.vector_db_dir).resolve()

    upload_path.mkdir(parents=True, exist_ok=True)
    output_path.mkdir(parents=True, exist_ok=True)
    vector_path.mkdir(parents=True, exist_ok=True)

    # Create relational tables
    await create_tables()
    logger.info("Database schemas verified and connected.")

    yield

    logger.info("Shutting down RAG Automation backend.")


app = FastAPI(
    title=settings.app_title,
    description=settings.app_description,
    version=settings.app_version,
    lifespan=lifespan
)

# Cross-Origin Resource Sharing (CORS)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Mount outputs and uploads as static assets for previews and downloads
output_dir = Path(settings.output_dir).resolve()
output_dir.mkdir(parents=True, exist_ok=True)
app.mount("/outputs", StaticFiles(directory=str(output_dir)), name="outputs")

upload_dir = Path(settings.upload_dir).resolve()
upload_dir.mkdir(parents=True, exist_ok=True)
app.mount("/uploads", StaticFiles(directory=str(upload_dir)), name="uploads")

# Include main API router
app.include_router(api_router)


@app.get("/api/health", response_model=HealthCheck, tags=["System"])
async def health_check():
    """System health check endpoint."""
    return HealthCheck(status="healthy", version=settings.app_version)


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app.main:app", host="0.0.0.0", port=8000, reload=True)
