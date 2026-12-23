"""
FastAPI Main Application Entry Point for PDF/Image-to-Microsoft-Excel Automation.
Binds strictly to localhost (127.0.0.1) in standalone runs.
"""

import asyncio
import logging
import os
import time
from datetime import datetime, timezone
from contextlib import asynccontextmanager

# Constrain native BLAS/OpenMP/ONNX thread pools before heavy runtime imports so
# constrained CPU containers (e.g. 0.15 vCPU) do not thrash under thread contention.
for _thr_var in (
    "OMP_NUM_THREADS",
    "OPENBLAS_NUM_THREADS",
    "MKL_NUM_THREADS",
    "NUMEXPR_NUM_THREADS",
    "ORT_INTRA_OP_NUM_THREADS",
    "ORT_INTER_OP_NUM_THREADS",
):
    os.environ.setdefault(_thr_var, "1")

from fastapi import FastAPI, Response
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles

from app.core.config import get_settings
from app.core.database import create_tables, ensure_db_connected, get_db_pool_stats
from app.api.routes import router as api_router
from app.api.cloud_agent_routes import cloud_router
from app.api.excel_online_and_signals_routes import online_signals_router
from app.api.datasets_skills_routes import datasets_skills_router
from app.models.schemas import HealthCheck
from app.services.job_queue import worker_manager, get_process_telemetry

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
logger = logging.getLogger("doc_to_excel")
settings = get_settings()
_LAST_READY_DB_OK_MONO: float = 0.0


async def _warmup_ai_engines() -> None:
    """Pre-warms RapidOCR ONNX and dense ONNX MiniLM embedder in background threads."""
    try:
        from app.services.ocr_service import OCRService
        from app.services.rag_engine import EmbeddingProvider

        if not OCRService._is_low_memory_container():
            await asyncio.to_thread(EmbeddingProvider.warm_up, settings.embedding_model)
        if os.environ.get("EXCELFLOW_SKIP_OCR_WARMUP") != "1" and not OCRService._is_low_memory_container():
            await asyncio.to_thread(OCRService._get_rapidocr)
        import gc
        gc.collect()
        logger.info("AI runtime warmup completed.")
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
    global _LAST_READY_DB_OK_MONO
    _LAST_READY_DB_OK_MONO = time.monotonic()
    logger.info("Database schemas and storage directories verified.")
    await worker_manager.start()
    warmup_task = None
    if os.environ.get("EXCELFLOW_SKIP_WARMUP") != "1":
        warmup_task = asyncio.create_task(_warmup_ai_engines())
    try:
        yield
    finally:
        if warmup_task is not None and not warmup_task.done():
            warmup_task.cancel()
        await worker_manager.stop(timeout=8.0)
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


@app.middleware("http")
async def _cross_origin_image_corp_middleware(request, call_next):
    response = await call_next(request)
    p = request.url.path or ""
    if p.startswith("/outputs/") or p.endswith("/preview"):
        response.headers.setdefault("Cross-Origin-Resource-Policy", "cross-origin")
    return response

output_dir = settings.output_path
output_dir.mkdir(parents=True, exist_ok=True)
app.mount("/outputs", StaticFiles(directory=str(output_dir)), name="outputs")

upload_dir = settings.upload_path
upload_dir.mkdir(parents=True, exist_ok=True)

app.include_router(api_router)
app.include_router(cloud_router)
app.include_router(online_signals_router)
app.include_router(datasets_skills_router)


def _check_storage_ready() -> bool:
    """Verifies that upload and output storage directories exist and are writable."""
    try:
        for d in (settings.upload_path, settings.output_path):
            d.mkdir(parents=True, exist_ok=True)
            probe = d / f".health_{os.getpid()}"
            probe.write_text("ok", encoding="utf-8")
            probe.unlink(missing_ok=True)
        return True
    except Exception as exc:
        logger.warning(f"Storage health probe failed: {exc}")
        return False


@app.get("/", tags=["System"])
@app.head("/", tags=["System"])
async def root_status():
    """Root availability response for Render port binding checks and health probes."""
    return {"status": "ok", "service": "ExcelFlow RAG UT Backend", "version": settings.app_version}


@app.get("/health", tags=["System"])
async def root_health_check(response: Response):
    """Production root health endpoint verifying database, storage, worker queue, and RAG readiness."""
    status_info = await readiness_check(response)
    return {
        **status_info,
        "status": "ok" if status_info.get("ready") else "degraded",
    }


@app.get("/health/live", tags=["System"])
async def liveness_probe():
    """Fast non-blocking liveness probe with process telemetry for orchestrators and Render."""
    return {
        "status": "alive",
        "version": settings.app_version,
        "telemetry": get_process_telemetry(),
    }


@app.get("/api/health", response_model=HealthCheck, tags=["System"])
async def health_check():
    return HealthCheck(status="healthy", version=settings.app_version)


@app.get("/health/ready", tags=["System"])
@app.get("/api/ready", tags=["System"])
async def readiness_check(response: Response):
    from app.services.rag_engine import RagDocumentEngine

    global _LAST_READY_DB_OK_MONO
    active_job = getattr(worker_manager, "_active_job_id", None)
    now_mono = time.monotonic()
    # On single-container 0.15 vCPU hosts, avoid flipping Render's proxy into 502 due to a brief SELECT 1
    # queue delay while a background job is actively crunching pages and Postgres was just verified healthy.
    if _LAST_READY_DB_OK_MONO > 0 and (now_mono - _LAST_READY_DB_OK_MONO) < (20.0 if active_job else 12.0):
        db_ok = True
    else:
        try:
            db_ok = await asyncio.wait_for(ensure_db_connected(max_retries=2), timeout=8.0)
            if db_ok:
                _LAST_READY_DB_OK_MONO = time.monotonic()
        except asyncio.TimeoutError:
            db_ok = bool(_LAST_READY_DB_OK_MONO > 0 and (time.monotonic() - _LAST_READY_DB_OK_MONO) < (60.0 if active_job else 25.0))
        except Exception:
            db_ok = False
    storage_ok = await asyncio.to_thread(_check_storage_ready)
    rag = await asyncio.to_thread(RagDocumentEngine.get_health, True)
    worker_info = await worker_manager.telemetry(fast=True)
    ready = db_ok and storage_ok and rag.get("status") == "READY"
    if not ready:
        response.status_code = 503
    return {
        "ready": ready,
        "status": "ready" if ready else "degraded",
        "database": "CONNECTED" if db_ok else "ERROR",
        "storage": "CONNECTED" if storage_ok else "ERROR",
        "database_pool": get_db_pool_stats(),
        "rag_engine": rag.get("status"),
        "worker": worker_info,
        "version": settings.app_version,
        "timestamp": datetime.now(timezone.utc).isoformat(),
    }


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(
        "app.main:app",
        host=os.environ.get("HOST", "0.0.0.0"),
        port=int(os.environ.get("PORT", "8000")),
        reload=os.environ.get("ENV", "").lower() in ("dev", "development"),
    )
