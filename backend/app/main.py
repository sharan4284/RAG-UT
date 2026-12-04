"""
FastAPI Main Application Entry Point for PDF/Image-to-Microsoft-Excel Automation.
Binds strictly to localhost (127.0.0.1) in standalone runs.
"""

import asyncio
import logging
import os
from contextlib import asynccontextmanager

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles

from app.core.config import get_settings
from app.core.database import create_tables
from app.api.routes import router as api_router
from app.api.cloud_agent_routes import cloud_router
from app.models.schemas import HealthCheck

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
logger = logging.getLogger("doc_to_excel")
settings = get_settings()


async def _warmup_ai_engines() -> None:
    """Pre-warms RapidOCR ONNX and dense ONNX MiniLM embedder in background threads."""
    try:
        from app.services.ocr_service import OCRService
        from app.services.rag_engine import EmbeddingProvider

        await asyncio.to_thread(EmbeddingProvider.warm_up, settings.embedding_model)
        if os.environ.get("EXCELFLOW_SKIP_OCR_WARMUP") != "1":
            await asyncio.to_thread(OCRService._get_rapidocr)
        import gc
        gc.collect()
        logger.info("AI runtime warmup completed (ONNX Embeddings ready).")
    except asyncio.CancelledError:
        pass
    except Exception as exc:
        logger.debug(f"Background AI warmup note: {exc}")


@asynccontextmanager
async def lifespan(app: FastAPI):
    logger.info("Initializing Document-to-Excel Automation backend...")
    settings.upload_path.mkdir(parents=True, exist_ok=True)
    settings.output_path.mkdir(parents=True, exist_ok=True)
    await create_tables()
    logger.info("Database schemas and storage directories verified.")
    warmup_task = None
    if os.environ.get("EXCELFLOW_SKIP_WARMUP") != "1":
        warmup_task = asyncio.create_task(_warmup_ai_engines())
    try:
        yield
    finally:
        if warmup_task is not None and not warmup_task.done():
            warmup_task.cancel()
        logger.info("Shutting down Document-to-Excel backend.")


app = FastAPI(
    title=settings.app_title,
    description=settings.app_description,
    version=settings.app_version,
    lifespan=lifespan,
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=settings.get_cors_origins(),
    allow_origin_regex=settings.allowed_origin_regex or None,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
    expose_headers=["Content-Disposition", "X-ExcelFlow-Sync-Stats"],
)

output_dir = settings.output_path
output_dir.mkdir(parents=True, exist_ok=True)
app.mount("/outputs", StaticFiles(directory=str(output_dir)), name="outputs")

upload_dir = settings.upload_path
upload_dir.mkdir(parents=True, exist_ok=True)
app.mount("/uploads", StaticFiles(directory=str(upload_dir)), name="uploads")

app.include_router(api_router)
app.include_router(cloud_router)


@app.get("/health", tags=["System"])
async def root_health_check():
    """Production root health endpoint verifying database and RAG engine readiness."""
    status_info = await readiness_check()
    return {
        **status_info,
        "status": "ok" if status_info.get("ready") else "degraded",
    }


@app.get("/api/health", response_model=HealthCheck, tags=["System"])
async def health_check():
    return HealthCheck(status="healthy", version=settings.app_version)


@app.get("/api/ready", tags=["System"])
async def readiness_check():
    from sqlalchemy import text as _text
    from app.core.database import async_session_factory
    from app.services.rag_engine import RagDocumentEngine

    db_ok = False
    try:
        async with async_session_factory() as db:
            await db.execute(_text("SELECT 1"))
        db_ok = True
    except Exception:
        db_ok = False
    rag = RagDocumentEngine.get_health()
    ready = db_ok and rag.get("status") == "READY"
    return {
        "ready": ready,
        "status": "ready" if ready else "degraded",
        "database": "CONNECTED" if db_ok else "ERROR",
        "rag_engine": rag.get("status"),
        "version": settings.app_version,
    }


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app.main:app", host="127.0.0.1", port=8000, reload=True)
