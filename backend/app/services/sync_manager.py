"""
Unified Dual-Destination Excel Synchronization Manager (Phase 9).
Coordinates independent sync lifecycles for:
  1. desktop -> Local Microsoft Excel Desktop / COM / Companion Agent / OpenPyXL
  2. online  -> Microsoft Graph API Excel Online (OneDrive / SharePoint)

Guarantees partial-failure isolation, idempotent payload hashing, honest status
tracking (never falsely marking SYNCED), and independent per-destination retries.
"""

import hashlib
import json
import logging
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional

from sqlalchemy import select
from sqlalchemy.ext.asyncio import AsyncSession

from app.core.config import get_settings, get_session_auto_workbook_path
from app.services.agent_relay import agent_relay
from app.models.database_models import (
    Document,
    ExcelSyncAudit,
    ExcelWorkbookConnection,
    ExtractedData,
    MicrosoftOAuthConnection,
    ProcessingJob,
    SyncDestinationStatus,
    UserSettings,
)
from app.services.bidirectional_sync import excel_dispatch
from app.services.excel_automation import ExcelAutomationEngine
from app.services.excel_online_service import ExcelOnlineService

logger = logging.getLogger(__name__)


def compute_payload_hash(payload: List[Dict[str, Any]]) -> str:
    canonical = json.dumps(payload, sort_keys=True, ensure_ascii=False, default=str)
    return hashlib.sha256(canonical.encode("utf-8")).hexdigest()[:32]


class UnifiedSyncManager:
    """Orchestrates Desktop and Excel Online destinations with full isolation."""

    def __init__(self, online_service: Optional[ExcelOnlineService] = None):
        self.online_service = online_service or ExcelOnlineService()

    @staticmethod
    def build_document_payload(doc: Document, rows: List[ExtractedData]) -> List[Dict[str, Any]]:
        payload: List[Dict[str, Any]] = []
        _railway_structured_kinds = {
            "engineering_level_crossings",
            "engineering_aspect_chart",
            "engineering_approvals",
            "railway_signals",
            "railway_tracks",
            "railway_routes",
            "railway_points",
            "railway_curves",
            "railway_platforms",
            "railway_tc",
        }
        for r in rows:
            parsed_struct: Optional[Dict[str, Any]] = None
            if r.structured_json:
                try:
                    tmp = json.loads(r.structured_json)
                    if isinstance(tmp, dict):
                        parsed_struct = tmp
                except Exception:
                    parsed_struct = None
            sheet_kind = str((parsed_struct or {}).get("_sheet_kind") or "")
            is_railway_structured = bool(
                doc.domain == "railway_signalling"
                and parsed_struct
                and sheet_kind in _railway_structured_kinds
            )
            has_structured_audit_flag = bool(
                parsed_struct and float(r.confidence or 0.0) >= 0.85 and (
                    doc.domain == "academic_attendance" or (r.source_type == "table")
                )
            )
            if (
                r.validation_status == "needs_review"
                and r.source_type != "railway_signal_cv"
                and not has_structured_audit_flag
                and not is_railway_structured
            ):
                continue
            item: Dict[str, Any] = {
                "category": r.category,
                "field_name": r.field_name,
                "value": r.value,
                "unit": r.unit,
                "confidence": r.confidence,
                "page_number": r.page_number,
                "document_name": doc.filename,
                "validation_status": r.validation_status,
            }
            if parsed_struct is not None:
                if is_railway_structured and r.validation_status == "needs_review":
                    parsed_struct = dict(parsed_struct)
                    parsed_struct["Verification Status"] = "NEEDS VERIFICATION"
                item["structured_row"] = parsed_struct
            payload.append(item)
        struct_rows = [p for p in payload if "structured_row" in p]
        return struct_rows if struct_rows else payload

    @staticmethod
    async def _upsert_status(
        db: AsyncSession,
        session_id: str,
        document_id: int,
        destination: str,
        **fields: Any,
    ) -> SyncDestinationStatus:
        row = (
            await db.execute(
                select(SyncDestinationStatus).where(
                    SyncDestinationStatus.session_id == session_id,
                    SyncDestinationStatus.document_id == document_id,
                    SyncDestinationStatus.destination == destination,
                )
            )
        ).scalar_one_or_none()
        if row is None:
            row = SyncDestinationStatus(
                session_id=session_id,
                document_id=document_id,
                destination=destination,
            )
            db.add(row)
        for k, v in fields.items():
            setattr(row, k, v)
        await db.commit()
        await db.refresh(row)
        return row

    async def sync_document(
        self,
        db: AsyncSession,
        document_id: int,
        session_id: str,
        destinations: Optional[List[str]] = None,
        force: bool = False,
        target_worksheet: Optional[str] = None,
    ) -> Dict[str, Any]:
        doc = (
            await db.execute(
                select(Document).where(Document.id == document_id, Document.session_id == session_id)
            )
        ).scalar_one_or_none()
        if not doc:
            raise FileNotFoundError(f"Document #{document_id} not found for session.")

        rows = (
            await db.execute(select(ExtractedData).where(ExtractedData.document_id == document_id))
        ).scalars().all()
        payload = self.build_document_payload(doc, rows)
        if not payload:
            return {
                "document_id": document_id,
                "status": "NO_SYNCABLE_RECORDS",
                "destinations": {},
            }
        payload_hash = compute_payload_hash(payload)

        cfg = (
            await db.execute(select(UserSettings).where(UserSettings.session_id == session_id))
        ).scalar_one_or_none()
        dup_mode = (cfg.duplicate_handling if cfg else None) or "update_existing"
        create_cols = bool(cfg.create_missing_columns if cfg else True)

        if destinations is None:
            destinations = []
            if not cfg or cfg.auto_sync_desktop:
                destinations.append("desktop")
            if cfg and cfg.auto_sync_online:
                destinations.append("online")
            if not destinations:
                destinations = ["desktop"]

        results: Dict[str, Any] = {}

        # Destination 1: Desktop Excel / OpenPyXL / Windows Agent
        if "desktop" in destinations:
            results["desktop"] = await self._sync_desktop_destination(
                db=db,
                session_id=session_id,
                doc=doc,
                payload=payload,
                payload_hash=payload_hash,
                dup_mode=dup_mode,
                create_cols=create_cols,
                force=force,
                target_worksheet=target_worksheet,
                user_cfg=cfg,
            )

        # Destination 2: Microsoft Graph Excel Online
        if "online" in destinations:
            results["online"] = await self._sync_online_destination(
                db=db,
                session_id=session_id,
                doc=doc,
                payload=payload,
                payload_hash=payload_hash,
                dup_mode=dup_mode,
                force=force,
                target_worksheet=target_worksheet,
                user_cfg=cfg,
            )

        # Keep Document.sync_status / sync_error AND latest ProcessingJob.sync_status consistent
        online_res = results.get("online")
        desktop_res = results.get("desktop")
        new_doc_sync = None
        new_doc_err = None
        if online_res and online_res.get("status") == "SYNCED" and online_res.get("verified"):
            new_doc_sync = "synchronized"
            new_doc_err = None
        elif online_res and online_res.get("status") == "FAILED":
            new_doc_sync = "failed"
            new_doc_err = online_res.get("error") or "Microsoft Excel Online synchronization failed."
        elif desktop_res and desktop_res.get("status") == "SYNCED" and desktop_res.get("verified") and not online_res:
            new_doc_sync = "synchronized"
            new_doc_err = None

        if new_doc_sync is not None:
            doc.sync_status = new_doc_sync
            doc.sync_error = new_doc_err
            if new_doc_sync == "synchronized":
                doc.last_synced_at = datetime.now(timezone.utc)
            latest_job = (
                await db.execute(
                    select(ProcessingJob)
                    .where(ProcessingJob.document_id == document_id)
                    .order_by(ProcessingJob.created_at.desc())
                    .limit(1)
                )
            ).scalar_one_or_none()
            if latest_job is not None:
                latest_job.sync_status = new_doc_sync
            await db.commit()

        return {
            "document_id": document_id,
            "payload_hash": payload_hash,
            "destinations": results,
        }

    async def _sync_desktop_destination(
        self,
        db: AsyncSession,
        session_id: str,
        doc: Document,
        payload: List[Dict[str, Any]],
        payload_hash: str,
        dup_mode: str,
        create_cols: bool,
        force: bool,
        target_worksheet: Optional[str],
        user_cfg: Optional[UserSettings] = None,
    ) -> Dict[str, Any]:
        existing = (
            await db.execute(
                select(SyncDestinationStatus).where(
                    SyncDestinationStatus.session_id == session_id,
                    SyncDestinationStatus.document_id == doc.id,
                    SyncDestinationStatus.destination == "desktop",
                )
            )
        ).scalar_one_or_none()

        if not force and existing and existing.status == "SYNCED" and existing.payload_hash == payload_hash:
            return {
                "destination": "desktop",
                "status": "SYNCED",
                "idempotent_skip": True,
                "verified": True,
                "rows_synced": existing.rows_synced,
                "target_workbook": existing.target_workbook,
                "target_worksheet": existing.target_worksheet,
            }

        active_wb = (
            await db.execute(
                select(ExcelWorkbookConnection).where(
                    ExcelWorkbookConnection.session_id == session_id,
                    ExcelWorkbookConnection.is_active.is_(True),
                ).limit(1)
            )
        ).scalar_one_or_none()

        dest_path = active_wb.file_path if active_wb else str(get_session_auto_workbook_path(session_id))
        per_doc = bool(user_cfg.separate_worksheet_per_doc) if user_cfg else True
        dest_tab = (
            target_worksheet
            or (existing.target_worksheet if existing and existing.target_worksheet and "," not in existing.target_worksheet else None)
            or (ExcelAutomationEngine.make_document_worksheet_name(doc.filename, doc.id) if per_doc else None)
            or (active_wb.default_worksheet if active_wb else None)
            or "Extracted_Data"
        )[:31]
        approved_paths = [
            c.file_path
            for c in (
                await db.execute(
                    select(ExcelWorkbookConnection).where(ExcelWorkbookConnection.session_id == session_id)
                )
            ).scalars().all()
        ]
        if dest_path not in approved_paths:
            approved_paths.append(dest_path)

        await self._upsert_status(
            db,
            session_id,
            doc.id,
            "desktop",
            status="SYNCING",
            target_workbook=Path(dest_path).name,
            target_worksheet=dest_tab,
            last_error=None,
        )

        try:
            if Path(dest_path).name == "ExcelFlow_Auto_Output.xlsx" and not Path(dest_path).exists() and not agent_relay.has_online_agent(session_id):
                dest_path = str(get_session_auto_workbook_path(session_id))
                if dest_path not in approved_paths:
                    approved_paths.append(dest_path)
                await excel_dispatch(
                    session_id,
                    "create_workbook",
                    {
                        "file_path": dest_path,
                        "worksheet_name": dest_tab,
                        "headers": None,
                        "approved_paths": approved_paths,
                    },
                    ExcelAutomationEngine.create_new_workbook,
                    dest_path,
                    dest_tab,
                    None,
                    approved_paths,
                )
                if active_wb is not None:
                    active_wb.file_path = dest_path
            res = await excel_dispatch(
                session_id,
                "update_workbook",
                {
                    "file_path": dest_path,
                    "worksheet_name": dest_tab,
                    "records": payload,
                    "column_mapping": None,
                    "duplicate_handling": dup_mode,
                    "create_missing_columns": create_cols,
                    "force_incompatible_columns": False,
                    "approved_paths": approved_paths,
                },
                ExcelAutomationEngine.update_workbook_records,
                file_path_str=dest_path,
                worksheet_name=dest_tab,
                records_to_insert=payload,
                column_mapping=None,
                duplicate_handling=dup_mode,
                create_missing_columns=create_cols,
                force_incompatible_columns=False,
                approved_paths=approved_paths,
            )
            verified = bool(res.get("verified"))
            added = int(res.get("rows_added", 0))
            updated = int(res.get("rows_updated", 0))
            skipped = int(res.get("duplicates_skipped", 0))
            final_status = "SYNCED" if verified else "FAILED"
            now = datetime.now(timezone.utc) if verified else None

            await self._upsert_status(
                db,
                session_id,
                doc.id,
                "desktop",
                status=final_status,
                target_workbook=Path(dest_path).name,
                target_worksheet=dest_tab,
                payload_hash=payload_hash if verified else None,
                rows_synced=added,
                rows_updated=updated,
                duplicates_skipped=skipped,
                last_error=None if verified else "Write could not be verified by Excel engine.",
                last_synced_at=now,
            )
            db.add(ExcelSyncAudit(
                session_id=session_id,
                document_id=doc.id,
                workbook_name=Path(dest_path).name,
                file_path=dest_path,
                worksheet_name=dest_tab,
                engine_used=str(res.get("engine_used") or "openpyxl"),
                operating_mode="auto",
                rows_inserted=added,
                rows_updated=updated,
                duplicates_skipped=skipped,
                verified=verified,
                status="Synchronized" if verified else "Failed",
            ))
            await db.commit()
            return {
                "destination": "desktop",
                "status": final_status,
                "verified": verified,
                "engine_used": res.get("engine_used"),
                "rows_synced": added,
                "rows_updated": updated,
                "duplicates_skipped": skipped,
                "target_workbook": Path(dest_path).name,
                "target_worksheet": dest_tab,
            }
        except Exception as exc:
            logger.warning(f"Desktop sync failed for doc #{doc.id}: {exc}")
            prev_retries = existing.retry_count if existing else 0
            await self._upsert_status(
                db,
                session_id,
                doc.id,
                "desktop",
                status="FAILED",
                target_workbook=Path(dest_path).name,
                target_worksheet=dest_tab,
                retry_count=prev_retries + 1,
                last_error=str(exc),
            )
            return {
                "destination": "desktop",
                "status": "FAILED",
                "verified": False,
                "error": str(exc),
                "target_workbook": Path(dest_path).name,
                "target_worksheet": dest_tab,
            }

    async def _sync_online_destination(
        self,
        db: AsyncSession,
        session_id: str,
        doc: Document,
        payload: List[Dict[str, Any]],
        payload_hash: str,
        dup_mode: str,
        force: bool,
        target_worksheet: Optional[str],
        user_cfg: Optional[UserSettings] = None,
    ) -> Dict[str, Any]:
        existing = (
            await db.execute(
                select(SyncDestinationStatus).where(
                    SyncDestinationStatus.session_id == session_id,
                    SyncDestinationStatus.document_id == doc.id,
                    SyncDestinationStatus.destination == "online",
                )
            )
        ).scalar_one_or_none()

        if not force and existing and existing.status == "SYNCED" and existing.payload_hash == payload_hash:
            return {
                "destination": "online",
                "status": "SYNCED",
                "idempotent_skip": True,
                "rows_synced": existing.rows_synced,
                "target_workbook": existing.target_workbook,
                "target_worksheet": existing.target_worksheet,
            }

        conn = (
            await db.execute(
                select(MicrosoftOAuthConnection).where(
                    MicrosoftOAuthConnection.session_id == session_id,
                    MicrosoftOAuthConnection.is_connected.is_(True),
                )
            )
        ).scalar_one_or_none()

        if not conn or not conn.selected_item_id:
            err_msg = (
                "Microsoft Excel Online account not connected."
                if not conn
                else "Connected to Microsoft account, but no OneDrive workbook is selected."
            )
            await self._upsert_status(
                db,
                session_id,
                doc.id,
                "online",
                status="FAILED",
                target_workbook=conn.selected_workbook_name if conn else None,
                target_worksheet=target_worksheet or (conn.selected_worksheet_name if conn else None),
                last_error=err_msg,
            )
            return {
                "destination": "online",
                "status": "FAILED",
                "verified": False,
                "error": err_msg,
            }

        per_doc_sheet = bool(getattr(user_cfg, "separate_worksheet_per_doc", True)) if user_cfg else True
        default_tab_name = (
            target_worksheet
            or (
                ExcelAutomationEngine.make_document_worksheet_name(doc.filename, doc.id)
                if per_doc_sheet
                else conn.selected_worksheet_name
            )
            or "Extracted_Data"
        )[:31]

        # Group multi-section reports (e.g. academic attendance sections + companion RAG sheet) cleanly
        has_ws_hints = any(
            isinstance(item.get("structured_row"), dict) and str(item["structured_row"].get("_worksheet") or "").strip()
            for item in payload
        )
        sheet_buckets: Dict[str, List[Dict[str, Any]]] = {}
        if has_ws_hints:
            for item in payload:
                sr = item.get("structured_row") if isinstance(item.get("structured_row"), dict) else {}
                ws_hint = str(sr.get("_worksheet") or "").strip() if sr else ""
                target_b = ws_hint[:31] if ws_hint else default_tab_name[:31]
                sheet_buckets.setdefault(target_b, []).append(item)

        is_multi_sheet = len(sheet_buckets) > 1
        primary_tab_label = (list(sheet_buckets.keys())[0] if sheet_buckets else default_tab_name)[:31]
        tab_name = (
            ", ".join(list(sheet_buckets.keys())[:3])[:120]
            if is_multi_sheet
            else primary_tab_label
        )

        await self._upsert_status(
            db,
            session_id,
            doc.id,
            "online",
            status="SYNCING",
            target_workbook=conn.selected_workbook_name,
            target_worksheet=tab_name,
            last_error=None,
        )

        try:
            if len(sheet_buckets) >= 1 and not target_worksheet:
                work_items = list(sheet_buckets.items())
            elif len(sheet_buckets) > 1:
                work_items = list(sheet_buckets.items())
            else:
                work_items = [(default_tab_name, payload)]

            added = 0
            updated = 0
            skipped = 0
            verified = True
            details_list: List[str] = []
            last_range = None
            synced_tabs: List[str] = []

            for w_tab, w_records in work_items:
                res = await self.online_service.sync_records_to_online_workbook(
                    db=db,
                    conn=conn,
                    records_to_insert=w_records,
                    worksheet_name=w_tab,
                    duplicate_handling=dup_mode,
                )
                synced_tabs.append(w_tab)
                added += int(res.get("rows_added", 0))
                updated += int(res.get("rows_updated", 0))
                skipped += int(res.get("duplicates_skipped", 0))
                if not res.get("verified"):
                    verified = False
                if res.get("verification_details"):
                    details_list.append(f"[{w_tab}] {res['verification_details']}")
                if res.get("target_range"):
                    last_range = res.get("target_range")

            if len(synced_tabs) == 1:
                tab_name = synced_tabs[0]
            elif len(synced_tabs) > 1:
                tab_name = f"{len(synced_tabs)} sheets ({synced_tabs[0]}...)"[:120]
            combined_details = " | ".join(details_list)[:1000] if details_list else ""
            res = {
                "verified": verified,
                "rows_added": added,
                "rows_updated": updated,
                "duplicates_skipped": skipped,
                "target_range": last_range,
                "verification_details": combined_details,
            }
            final_status = "SYNCED" if verified else "FAILED"
            now = datetime.now(timezone.utc) if verified else None

            await self._upsert_status(
                db,
                session_id,
                doc.id,
                "online",
                status=final_status,
                target_workbook=conn.selected_workbook_name,
                target_worksheet=tab_name,
                payload_hash=payload_hash if verified else None,
                rows_synced=added,
                rows_updated=updated,
                duplicates_skipped=skipped,
                last_error=None if verified else (res.get("verification_details") or "Excel Online sync did not confirm commit."),
                last_synced_at=now,
            )
            db.add(ExcelSyncAudit(
                session_id=session_id,
                document_id=doc.id,
                workbook_name=conn.selected_workbook_name or "OneDrive Workbook",
                file_path=f"graph://onedrive/{conn.selected_item_id}",
                worksheet_name=tab_name,
                engine_used="microsoft_graph_excel_online",
                operating_mode="auto",
                rows_inserted=added,
                rows_updated=updated,
                duplicates_skipped=skipped,
                verified=verified,
                verification_details=res.get("verification_details", ""),
                status="Synchronized" if verified else "Failed",
                error_message=None if verified else (res.get("verification_details") or "Excel Online sync did not confirm commit."),
            ))
            await db.commit()
            return {
                "destination": "online",
                "status": final_status,
                "verified": verified,
                "engine_used": "microsoft_graph_excel_online",
                "rows_synced": added,
                "rows_updated": updated,
                "duplicates_skipped": skipped,
                "target_workbook": conn.selected_workbook_name,
                "target_worksheet": tab_name,
                "target_range": res.get("target_range"),
                "verification_details": res.get("verification_details"),
                "error": None if verified else (res.get("verification_details") or "Excel Online sync did not confirm commit."),
            }
        except Exception as exc:
            logger.warning(f"Excel Online sync failed for doc #{doc.id}: {exc}")
            prev_retries = existing.retry_count if existing else 0
            conn.last_error = str(exc)
            await self._upsert_status(
                db,
                session_id,
                doc.id,
                "online",
                status="FAILED",
                target_workbook=conn.selected_workbook_name,
                target_worksheet=tab_name,
                retry_count=prev_retries + 1,
                last_error=str(exc),
            )
            return {
                "destination": "online",
                "status": "FAILED",
                "verified": False,
                "error": str(exc),
                "target_workbook": conn.selected_workbook_name,
                "target_worksheet": tab_name,
            }

    @staticmethod
    async def get_sync_statuses(
        db: AsyncSession, session_id: str, document_id: Optional[int] = None
    ) -> List[Dict[str, Any]]:
        stmt = select(SyncDestinationStatus).where(SyncDestinationStatus.session_id == session_id)
        if document_id is not None:
            stmt = stmt.where(SyncDestinationStatus.document_id == document_id)
        stmt = stmt.order_by(SyncDestinationStatus.updated_at.desc())
        rows = (await db.execute(stmt)).scalars().all()
        return [
            {
                "id": r.id,
                "document_id": r.document_id,
                "destination": r.destination,
                "status": r.status,
                "verified": bool(r.status == "SYNCED" and not r.last_error),
                "verification_details": (
                    f"Verified {r.rows_synced or 0} inserted, {r.rows_updated or 0} updated, {r.duplicates_skipped or 0} skipped in {r.target_worksheet or r.target_workbook}."
                    if (r.status == "SYNCED" and not r.last_error)
                    else r.last_error
                ),
                "target_workbook": r.target_workbook,
                "target_worksheet": r.target_worksheet,
                "rows_synced": r.rows_synced,
                "rows_updated": r.rows_updated,
                "duplicates_skipped": r.duplicates_skipped,
                "retry_count": r.retry_count,
                "last_error": r.last_error,
                "last_synced_at": r.last_synced_at.isoformat() if r.last_synced_at else None,
                "updated_at": r.updated_at.isoformat() if r.updated_at else None,
            }
            for r in rows
        ]
