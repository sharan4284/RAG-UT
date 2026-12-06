"""
Persistent Database-Backed Job Queue, Worker Heartbeat Telemetry, Crash Recovery & Graceful Shutdown.

Supports:
1. Immediate durable job persistence in SQLite/PostgreSQL before HTTP 200 returns.
2. Startup crash recovery: unfinished 'running'/'processing' jobs interrupted by Render restarts
   are automatically reset to 'queued' and resumed by the background worker.
3. Exponential-backoff retries on transient errors and memory trimming after every job.
4. Optional Redis notification/broker hook when REDIS_URL is set cleanly in environment.
5. Standalone worker mode: `python -m app.services.job_queue` (for dedicated worker containers).
"""

from __future__ import annotations

import asyncio
import ctypes
import gc
import json
import logging
import os
import sys
import time
import uuid
from datetime import datetime, timedelta
from typing import Any, Dict, List, Optional

from sqlalchemy import func, select

from app.core.config import get_settings
from app.core import database as _db_mod
from app.models.database_models import Document, ProcessingJob, WorkerHeartbeat

logger = logging.getLogger(__name__)
_PROCESS_START_MONOTONIC = time.monotonic()


def get_process_telemetry() -> Dict[str, Optional[float]]:
    """Returns real current process RSS memory (MB), CPU %, and uptime_seconds without raising."""
    mem_mb: Optional[float] = None
    cpu_pct: Optional[float] = None
    uptime_s = round(max(0.0, time.monotonic() - _PROCESS_START_MONOTONIC), 1)
    try:
        import psutil
        proc = psutil.Process(os.getpid())
        mem_mb = round(proc.memory_info().rss / (1024 * 1024), 1)
        cpu_pct = round(proc.cpu_percent(interval=None), 1)
    except Exception:
        try:
            import resource
            usage = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
            # Linux ru_maxrss is KiB
            mem_mb = round(usage / 1024.0, 1)
        except Exception:
            pass
    return {"memory_mb": mem_mb, "cpu_percent": cpu_pct, "uptime_seconds": uptime_s}


def release_process_memory() -> None:
    """Reclaims Python objects and trims Linux glibc heap arenas cleanly."""
    gc.collect()
    if sys.platform.startswith("linux"):
        try:
            ctypes.CDLL("libc.so.6").malloc_trim(0)
        except Exception:
            pass


class PersistentWorkerManager:
    """Single-worker async queue consumer keeping Render 512MB RSS bounded & jobs durable."""

    def __init__(self) -> None:
        self.worker_id: str = f"wkr-{os.getpid()}-{uuid.uuid4().hex[:6]}"
        self._wakeup = asyncio.Event()
        self._stop_event = asyncio.Event()
        self._task: Optional[asyncio.Task] = None
        self._hb_task: Optional[asyncio.Task] = None
        self._active_job_id: Optional[str] = None
        self._jobs_processed: int = 0
        self._recovered_on_boot: int = 0
        self._transient_passwords: Dict[str, str] = {}
        self._queue_backend: str = "database"
        self._redis = None
        self._process_semaphore = asyncio.Semaphore(1)

    def set_transient_password(self, job_id: str, password: Optional[str]) -> None:
        if password:
            self._transient_passwords[job_id] = password

    def pop_transient_password(self, job_id: str) -> Optional[str]:
        return self._transient_passwords.pop(job_id, None)

    def notify(self, job_id: Optional[str] = None) -> None:
        if job_id and self._redis is not None:
            try:
                asyncio.create_task(self._push_redis_hint(job_id))
            except Exception:
                pass
        self._wakeup.set()

    async def _push_redis_hint(self, job_id: str) -> None:
        try:
            await self._redis.lpush("excelflow:jobs", job_id)
        except Exception:
            pass

    async def start(self) -> None:
        settings = get_settings()
        if settings.redis_url:
            try:
                import redis.asyncio as aioredis
                client = aioredis.from_url(settings.redis_url, decode_responses=True)
                await client.ping()
                self._redis = client
                self._queue_backend = "redis+database"
                logger.info("Connected optional Redis job broker successfully.")
            except Exception as exc:
                logger.warning(f"REDIS_URL configured but unreachable ({exc}); using database queue.")
                self._redis = None
                self._queue_backend = "database"

        self._stop_event = asyncio.Event()
        self._wakeup = asyncio.Event()
        self._process_semaphore = asyncio.Semaphore(1)
        self._recovered_on_boot = await self.recover_unfinished_jobs()
        await self._write_heartbeat("idle")
        self._task = asyncio.create_task(self._worker_loop(), name=f"worker-{self.worker_id}")
        self._hb_task = asyncio.create_task(self._heartbeat_loop(), name=f"hb-{self.worker_id}")
        logger.info(
            f"PersistentWorkerManager '{self.worker_id}' started ({self._queue_backend}), "
            f"recovered {self._recovered_on_boot} unfinished job(s)."
        )

    async def stop(self, timeout: float = 8.0) -> None:
        self._stop_event.set()
        self._wakeup.set()
        if self._hb_task and not self._hb_task.done():
            self._hb_task.cancel()
        if self._task and not self._task.done():
            try:
                await asyncio.wait_for(self._task, timeout=timeout)
            except asyncio.TimeoutError:
                self._task.cancel()
            except Exception:
                pass
        await self._write_heartbeat("stopped")
        if self._redis is not None:
            try:
                await self._redis.aclose()
            except Exception:
                pass
        logger.info(f"PersistentWorkerManager '{self.worker_id}' stopped cleanly.")

    async def recover_unfinished_jobs(self) -> int:
        """Resets any jobs left mid-flight from a prior process crash/restart back to queued."""
        recovered = 0
        try:
            async with _db_mod.async_session_factory() as db:
                stuck = (
                    await db.execute(
                        select(ProcessingJob).where(ProcessingJob.status.in_(["running", "processing"]))
                    )
                ).scalars().all()
                now = datetime.now()
                for job in stuck:
                    doc = (
                        await db.execute(select(Document).where(Document.id == job.document_id))
                    ).scalar_one_or_none()
                    if (job.attempts or 0) >= (job.max_attempts or 3):
                        job.status = "failed"
                        job.current_stage = "failed"
                        job.error_message = "Exceeded max recovery attempts after unexpected worker restart."
                        if doc:
                            doc.status = "failed"
                    else:
                        job.status = "queued"
                        job.current_stage = "queued_recovered"
                        job.attempts = (job.attempts or 0) + 1
                        job.next_retry_at = now
                        job.error_message = "Recovered automatically after worker restart; resuming pipeline."
                        if doc:
                            doc.status = "queued"
                        recovered += 1
                await db.commit()
        except Exception as exc:
            logger.warning(f"Job recovery check note: {exc}")
        return recovered

    async def _write_heartbeat(self, status_val: str) -> None:
        tel = get_process_telemetry()
        try:
            async with _db_mod.async_session_factory() as db:
                hb = (
                    await db.execute(
                        select(WorkerHeartbeat).where(WorkerHeartbeat.worker_id == self.worker_id)
                    )
                ).scalar_one_or_none()
                now = datetime.now()
                if hb is None:
                    hb = WorkerHeartbeat(
                        worker_id=self.worker_id,
                        status=status_val,
                        active_job_id=self._active_job_id,
                        jobs_processed=self._jobs_processed,
                        memory_mb=tel["memory_mb"],
                        cpu_percent=tel["cpu_percent"],
                        queue_backend=self._queue_backend,
                        last_heartbeat_at=now,
                    )
                    db.add(hb)
                else:
                    hb.status = status_val
                    hb.active_job_id = self._active_job_id
                    hb.jobs_processed = self._jobs_processed
                    hb.memory_mb = tel["memory_mb"]
                    hb.cpu_percent = tel["cpu_percent"]
                    hb.queue_backend = self._queue_backend
                    hb.last_heartbeat_at = now
                await db.commit()
        except Exception:
            pass

    async def recover_stale_heartbeats(self) -> int:
        """Recovers jobs whose worker heartbeat went stale (crashed/OOM-killed Render worker)."""
        settings = get_settings()
        stale_cutoff = datetime.now() - timedelta(seconds=max(30, int(settings.worker_heartbeat_timeout_sec or 90)))
        recovered = 0
        try:
            async with _db_mod.async_session_factory() as db:
                stale_jobs = (
                    await db.execute(
                        select(ProcessingJob).where(
                            ProcessingJob.status.in_(["running", "processing"]),
                            ProcessingJob.worker_id != self.worker_id,
                            ProcessingJob.heartbeat_at.is_not(None),
                            ProcessingJob.heartbeat_at < stale_cutoff,
                        )
                    )
                ).scalars().all()
                now = datetime.now()
                for job in stale_jobs:
                    doc = (await db.execute(select(Document).where(Document.id == job.document_id))).scalar_one_or_none()
                    if (job.attempts or 0) >= (job.max_attempts or 3):
                        job.status = "failed"
                        job.current_stage = "failed"
                        job.error_message = "Worker heartbeat timed out after max retries."
                        if doc:
                            doc.status = "failed"
                    else:
                        job.status = "retrying"
                        job.current_stage = "queued_recovered"
                        job.next_retry_at = now
                        job.error_message = "Recovered automatically after stale worker heartbeat."
                        if doc:
                            doc.status = "queued"
                        recovered += 1
                if stale_jobs:
                    await db.commit()
        except Exception as exc:
            logger.debug(f"Stale heartbeat sweep note: {exc}")
        return recovered

    async def keepalive_online_tokens(self) -> None:
        """Proactively refreshes connected Microsoft Graph tokens nearing expiry without blocking jobs."""
        try:
            from app.models.database_models import MicrosoftOAuthConnection
            from app.services.excel_online_service import ExcelOnlineService
            from datetime import timezone
            svc = ExcelOnlineService()
            cutoff = datetime.now(timezone.utc) + timedelta(minutes=15)
            async with _db_mod.async_session_factory() as db:
                conns = (
                    await db.execute(
                        select(MicrosoftOAuthConnection).where(
                            MicrosoftOAuthConnection.is_connected.is_(True),
                            MicrosoftOAuthConnection.encrypted_refresh_token.is_not(None),
                        )
                    )
                ).scalars().all()
                for c in conns:
                    if str(c.session_id or "").startswith("test_"):
                        continue
                    exp = c.token_expires_at
                    if exp is not None and exp.tzinfo is None:
                        exp = exp.replace(tzinfo=timezone.utc)
                    if exp is None or exp <= cutoff:
                        await svc.ensure_fresh_session(db, c, min_ttl_seconds=900)
        except Exception as exc:
            logger.debug(f"Background OAuth keepalive note: {exc}")

    async def _heartbeat_loop(self) -> None:
        sweep_tick = 0
        while not self._stop_event.is_set():
            try:
                await asyncio.sleep(10.0)
                await self._write_heartbeat("running" if self._active_job_id else "idle")
                if self._active_job_id:
                    async with _db_mod.async_session_factory() as db:
                        active = (
                            await db.execute(select(ProcessingJob).where(ProcessingJob.id == self._active_job_id))
                        ).scalar_one_or_none()
                        if active and active.status in ("running", "processing"):
                            active.heartbeat_at = datetime.now()
                            await db.commit()
                sweep_tick += 1
                if sweep_tick % 3 == 0:
                    await self.recover_stale_heartbeats()
                if sweep_tick % 60 == 0:
                    await self.keepalive_online_tokens()
            except asyncio.CancelledError:
                break
            except Exception:
                pass

    async def _claim_next_job(self) -> Optional[ProcessingJob]:
        now = datetime.now()
        try:
            async with _db_mod.async_session_factory() as db:
                stmt = (
                    select(ProcessingJob)
                    .where(
                        ProcessingJob.status.in_(["queued", "retrying"]),
                        ProcessingJob.cancel_requested.is_(False),
                    )
                    .order_by(ProcessingJob.created_at.asc())
                    .limit(5)
                )
                # Use atomic row locking on PostgreSQL so multi-worker Render deployments never double-claim
                if _db_mod.is_postgres_backend():
                    stmt = stmt.with_for_update(skip_locked=True)
                candidates = (await db.execute(stmt)).scalars().all()
                for job in candidates:
                    if job.next_retry_at and job.next_retry_at.replace(tzinfo=None) > now:
                        continue
                    job.status = "processing"
                    job.worker_id = self.worker_id
                    job.heartbeat_at = now
                    job.attempts = (job.attempts or 0) + 1
                    await db.commit()
                    await db.refresh(job)
                    return job
        except Exception as exc:
            logger.debug(f"Worker claim check note: {exc}")
        return None

    async def _worker_loop(self) -> None:
        settings = get_settings()
        poll_sec = max(0.5, float(settings.worker_poll_interval_sec or 1.5))
        while not self._stop_event.is_set():
            job = await self._claim_next_job()
            if job is None:
                self._wakeup.clear()
                try:
                    await asyncio.wait_for(self._wakeup.wait(), timeout=poll_sec)
                except asyncio.TimeoutError:
                    pass
                continue

            try:
                await self._execute_job(job)
            except Exception as loop_exc:
                logger.error(f"Worker loop isolated error for job {job.id}: {loop_exc}", exc_info=True)

    async def _execute_job(self, job: ProcessingJob) -> None:
        from app.services.diagram_analyzer import DiagramAnalyzer
        from app.services.extraction import InformationExtractor
        from app.services.processing import DocumentProcessor
        from app.services.vision_service import VisionService

        self._active_job_id = job.id
        await self._write_heartbeat("running")
        opts: Dict[str, Any] = {}
        if job.options_json:
            try:
                opts = json.loads(job.options_json) or {}
            except Exception:
                opts = {}
        pwd = self.pop_transient_password(job.id)

        try:
            settings = get_settings()
            vision_service = VisionService(preferred_provider="local_cv_ocr")
            diagram_analyzer = DiagramAnalyzer(preferred_ocr_engine=settings.ocr_engine)
            extractor = InformationExtractor()
            processor = DocumentProcessor(
                diagram_analyzer=diagram_analyzer,
                extractor=extractor,
                vision_service=vision_service,
            )
            async with self._process_semaphore:
                async with _db_mod.async_session_factory() as session:
                    await processor.process_document(
                        document_id=job.document_id,
                        db_session=session,
                        job_id=job.id,
                        workbook_path=job.target_workbook_path,
                        worksheet_name=job.target_worksheet_name,
                        operating_mode=job.operating_mode,
                        pdf_password=pwd,
                        target_fields=opts.get("target_fields"),
                        re_raise_transient=True,
                    )
                    self._jobs_processed += 1
        except Exception as exc:
            logger.error(f"Worker failed job {job.id} (doc {job.document_id}, attempt {job.attempts}): {exc}", exc_info=True)
            is_transient = not any(
                msg in str(exc).lower()
                for msg in ("password", "unsupported", "corrupted", "not found", "cancelled")
            )
            async with _db_mod.async_session_factory() as err_db:
                j_row = (await err_db.execute(select(ProcessingJob).where(ProcessingJob.id == job.id))).scalar_one_or_none()
                doc_row = (await err_db.execute(select(Document).where(Document.id == job.document_id))).scalar_one_or_none()
                if j_row is not None:
                    if is_transient and (j_row.attempts or 1) < (j_row.max_attempts or 3):
                        backoff = min(30, 2 ** (j_row.attempts or 1))
                        j_row.status = "retrying"
                        j_row.current_stage = "retrying"
                        j_row.next_retry_at = datetime.now() + timedelta(seconds=backoff)
                        j_row.error_message = f"Transient error (retry in {backoff}s): {exc}"
                        if doc_row:
                            doc_row.status = "queued"
                    else:
                        j_row.status = "failed"
                        j_row.current_stage = "failed"
                        j_row.error_message = str(exc)
                        if doc_row:
                            doc_row.status = "failed"
                    await err_db.commit()
        finally:
            self._active_job_id = None
            release_process_memory()
            await self._write_heartbeat("idle")

    async def telemetry(self, fast: bool = False) -> Dict[str, Any]:
        queued_cnt = 0
        running_cnt = 1 if self._active_job_id else 0
        if not fast:
            try:
                async with _db_mod.async_session_factory() as db:
                    queued_cnt = (
                        await db.execute(
                            select(func.count(ProcessingJob.id)).where(ProcessingJob.status.in_(["queued", "retrying"]))
                        )
                    ).scalar() or 0
                    running_cnt = (
                        await db.execute(
                            select(func.count(ProcessingJob.id)).where(ProcessingJob.status.in_(["running", "processing"]))
                        )
                    ).scalar() or 0
            except Exception:
                pass
        return {
            "worker_id": self.worker_id,
            "worker_status": "running" if self._active_job_id else ("idle" if (self._task and not self._task.done()) else "stopped"),
            "active_job_id": self._active_job_id,
            "jobs_processed": self._jobs_processed,
            "recovered_on_boot": self._recovered_on_boot,
            "queued_jobs": queued_cnt,
            "running_jobs": running_cnt,
            "queue_backend": self._queue_backend,
            **get_process_telemetry(),
        }


worker_manager = PersistentWorkerManager()


async def _run_standalone_worker() -> None:
    """Dedicated background worker entrypoint (`python -m app.services.job_queue`)."""
    from app.core.database import create_tables
    await _db_mod.ensure_db_connected()
    await create_tables()
    await worker_manager.start()
    try:
        while True:
            await asyncio.sleep(5)
    except (KeyboardInterrupt, asyncio.CancelledError):
        pass
    finally:
        await worker_manager.stop()


if __name__ == "__main__":
    asyncio.run(_run_standalone_worker())
