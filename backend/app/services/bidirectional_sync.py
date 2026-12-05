"""
Excel Dispatch Router (Paired Windows Agent WS <-> Local COM/openpyxl)
& Bidirectional Excel <-> Web App Synchronization with Conflict Detection.
"""

from __future__ import annotations

import asyncio
import json
import logging
from datetime import datetime
from typing import Any, Callable, Dict, List, Optional

from sqlalchemy import select
from sqlalchemy.ext.asyncio import AsyncSession

from app.models.database_models import (
    Document,
    ExcelSyncAudit,
    ExcelSyncConflict,
    ExcelWorkbookConnection,
    ExtractedData,
    ExtractionAuditLog,
)
from app.services.agent_relay import agent_relay
from app.services.excel_automation import ExcelAutomationEngine

logger = logging.getLogger(__name__)


async def excel_dispatch(
    sid: str,
    action: str,
    agent_payload: Optional[Dict[str, Any]],
    local_fn: Callable[..., Any],
    *args: Any,
    **kwargs: Any,
) -> Any:
    """
    Routes Excel desktop/file operations to the user's connected remote Windows Excel Agent
    when online; falls back transparently to local Windows COM / openpyxl execution.
    """
    if agent_relay.has_online_agent(sid):
        res = await agent_relay.call_agent(sid, action, agent_payload or {})
        if res is not None:
            return res
    return await asyncio.to_thread(local_fn, *args, **kwargs)


async def capture_workbook_snapshot(
    db: AsyncSession,
    sid: str,
    conn: ExcelWorkbookConnection,
    approved_paths: List[str],
    commit: bool = False,
) -> Optional[Dict[str, Any]]:
    try:
        snap = await excel_dispatch(
            sid,
            "read_snapshot",
            {
                "file_path": conn.file_path,
                "worksheet_name": conn.default_worksheet,
                "approved_paths": approved_paths,
            },
            ExcelAutomationEngine.read_worksheet_snapshot,
            conn.file_path,
            conn.default_worksheet,
            approved_paths,
        )
        conn.last_snapshot_json = json.dumps({
            "worksheet_name": snap.get("worksheet_name"),
            "primary_key_column": snap.get("primary_key_column"),
            "snapshot": snap.get("snapshot", {}),
            "captured_at": datetime.now().isoformat(),
        }, default=str)
        if commit:
            await db.commit()
        return snap
    except Exception as exc:
        logger.debug(f"Snapshot capture note for {conn.workbook_name}: {exc}")
        return None


def _norm(val: Any) -> str:
    return " ".join(str(val or "").split()).strip()


async def sync_from_snapshot_to_app(
    db: AsyncSession,
    sid: str,
    snap_res: Dict[str, Any],
    conn: Optional[ExcelWorkbookConnection] = None,
    approved_paths: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """
    Diffs a worksheet snapshot (disk, COM live, Paired Agent, or Browser FS Access bytes)
    against baseline snapshot + App ExtractedData, syncing changes & flagging edit conflicts.
    """
    prev_snap_map: Dict[str, Any] = {}
    if conn and conn.last_snapshot_json:
        try:
            prev_snap_map = json.loads(conn.last_snapshot_json).get("snapshot", {}) or {}
        except Exception:
            prev_snap_map = {}

    curr_snap_map: Dict[str, Dict[str, Any]] = snap_res.get("snapshot", {}) or {}
    pk_header = snap_res.get("primary_key_column")
    ws_name = snap_res.get("worksheet_name") or (conn.default_worksheet if conn else "Extracted_Data")

    sess_records = (
        await db.execute(
            select(ExtractedData)
            .join(Document, ExtractedData.document_id == Document.id)
            .where(Document.session_id == sid)
            .order_by(ExtractedData.id.desc())
        )
    ).scalars().all()

    pk_to_rec: Dict[str, ExtractedData] = {}
    for rec in sess_records:
        if not rec.structured_json:
            continue
        try:
            srow = json.loads(rec.structured_json)
        except Exception:
            continue
        if pk_header:
            matched_k = next((k for k in srow if k.lower() == pk_header.lower()), None)
            if not matched_k:
                for grp in ExcelAutomationEngine.SYNONYM_GROUPS:
                    if ExcelAutomationEngine._norm_name(pk_header) in grp:
                        matched_k = next((k for k in srow if ExcelAutomationEngine._norm_name(k) in grp), None)
                        if matched_k:
                            break
            if matched_k and _norm(srow[matched_k]):
                pk_to_rec.setdefault(_norm(srow[matched_k]), rec)

    meta_norm_cols = {"source document", "page", "page number", "page reference", "confidence"}
    records_updated = 0
    conflicts_created = 0
    changed_rows = 0

    for row_key, curr_entry in curr_snap_map.items():
        curr_cells: Dict[str, str] = curr_entry.get("cells") or {}
        prev_cells: Dict[str, str] = (prev_snap_map.get(row_key) or {}).get("cells") or {}
        if prev_cells and curr_cells == prev_cells:
            continue

        rec = pk_to_rec.get(_norm(row_key))
        if rec is None:
            continue

        try:
            srow = json.loads(rec.structured_json or "{}")
        except Exception:
            srow = {}

        if prev_cells:
            diffs = {
                col: val
                for col, val in curr_cells.items()
                if _norm(val) != _norm(prev_cells.get(col, ""))
            }
        else:
            # First-time pull without prior server snapshot (e.g., Browser FS Access file):
            # compare non-metadata columns directly against matching App structured_json fields.
            diffs = {}
            for col, val in curr_cells.items():
                if ExcelAutomationEngine._norm_name(col) in meta_norm_cols:
                    continue
                app_k = next(
                    (k for k in srow if ExcelAutomationEngine._norm_name(k) == ExcelAutomationEngine._norm_name(col)),
                    None,
                )
                if app_k and _norm(val) != _norm(srow.get(app_k, "")):
                    diffs[col] = val

        if not diffs:
            continue
        changed_rows += 1

        app_edited_recently = bool(
            conn
            and rec.updated_at
            and conn.last_saved_at
            and rec.updated_at.replace(tzinfo=None) > conn.last_saved_at.replace(tzinfo=None)
        )

        row_mutated = False
        for excel_col, new_excel_val in diffs.items():
            app_key = next((k for k in srow if ExcelAutomationEngine._norm_name(k) == ExcelAutomationEngine._norm_name(excel_col)), None)
            if not app_key:
                for grp in ExcelAutomationEngine.SYNONYM_GROUPS:
                    if ExcelAutomationEngine._norm_name(excel_col) in grp:
                        app_key = next((k for k in srow if ExcelAutomationEngine._norm_name(k) in grp), None)
                        if app_key:
                            break
            if not app_key:
                app_key = excel_col

            cur_app_val = _norm(srow.get(app_key, ""))
            prev_base_val = _norm(prev_cells.get(excel_col, "")) if prev_cells else cur_app_val
            if cur_app_val == _norm(new_excel_val):
                continue

            if app_edited_recently and prev_cells and cur_app_val != prev_base_val:
                db.add(ExcelSyncConflict(
                    session_id=sid,
                    document_id=rec.document_id,
                    workbook_connection_id=conn.id if conn else None,
                    extracted_record_id=rec.id,
                    worksheet_name=ws_name,
                    row_number=curr_entry.get("row_number"),
                    primary_key=row_key,
                    column_name=excel_col,
                    app_value=cur_app_val,
                    excel_value=_norm(new_excel_val),
                    status="open",
                ))
                conflicts_created += 1
            else:
                old_summary = rec.value
                srow[app_key] = new_excel_val
                rec.structured_json = json.dumps(srow, ensure_ascii=False)
                rec.value = " | ".join(f"{k}: {v}" for k, v in srow.items() if str(v).strip())
                rec.confidence = 1.0
                row_mutated = True
                db.add(ExtractionAuditLog(
                    extracted_record_id=rec.id,
                    document_id=rec.document_id,
                    field_name=f"{rec.field_name} [{excel_col}]",
                    old_value=old_summary,
                    new_value=new_excel_val,
                    old_status=rec.validation_status,
                    new_status="synced_from_excel",
                ))

        if row_mutated:
            records_updated += 1

    if conn is not None:
        if approved_paths is not None:
            try:
                info = await excel_dispatch(
                    sid,
                    "inspect",
                    {"file_path": conn.file_path, "approved_paths": approved_paths},
                    ExcelAutomationEngine.inspect_workbook,
                    conn.file_path,
                    approved_paths,
                )
                conn.sheets_json = json.dumps(info.get("sheets", []), default=str)
            except Exception:
                pass
        conn.last_snapshot_json = json.dumps({
            "worksheet_name": ws_name,
            "primary_key_column": pk_header,
            "snapshot": curr_snap_map,
            "captured_at": datetime.now().isoformat(),
        }, default=str)

    await db.commit()

    open_conflicts = (
        await db.execute(
            select(ExcelSyncConflict)
            .where(ExcelSyncConflict.session_id == sid, ExcelSyncConflict.status == "open")
            .order_by(ExcelSyncConflict.created_at.desc())
        )
    ).scalars().all()

    return {
        "status": "ConflictDetected" if conflicts_created > 0 else "Synchronized",
        "worksheet_name": ws_name,
        "engine_used": snap_res.get("engine_used", "openpyxl"),
        "rows_scanned": len(curr_snap_map),
        "changed_rows_in_excel": changed_rows,
        "records_updated_in_app": records_updated,
        "conflicts_created": conflicts_created,
        "open_conflicts_count": len(open_conflicts),
    }


async def sync_from_workbook_to_app(
    db: AsyncSession,
    sid: str,
    conn: ExcelWorkbookConnection,
    approved_paths: List[str],
) -> Dict[str, Any]:
    """
    Reads the active worksheet from Excel, detects edits made directly inside Microsoft Excel,
    syncs non-conflicting updates back to ExtractedData, and logs simultaneous Edit Conflicts.
    """
    snap_res = await excel_dispatch(
        sid,
        "read_snapshot",
        {
            "file_path": conn.file_path,
            "worksheet_name": conn.default_worksheet,
            "approved_paths": approved_paths,
        },
        ExcelAutomationEngine.read_worksheet_snapshot,
        conn.file_path,
        conn.default_worksheet,
        approved_paths,
    )
    return await sync_from_snapshot_to_app(db, sid, snap_res, conn=conn, approved_paths=approved_paths)


async def resolve_sync_conflict(
    db: AsyncSession,
    sid: str,
    conflict: ExcelSyncConflict,
    resolution: str,
    approved_paths: List[str],
) -> Dict[str, Any]:
    if resolution not in ("keep_excel", "keep_app"):
        raise ValueError("Resolution must be 'keep_excel' or 'keep_app'.")

    rec = None
    if conflict.extracted_record_id:
        rec = (
            await db.execute(select(ExtractedData).where(ExtractedData.id == conflict.extracted_record_id))
        ).scalar_one_or_none()
    conn = None
    if conflict.workbook_connection_id:
        conn = (
            await db.execute(select(ExcelWorkbookConnection).where(ExcelWorkbookConnection.id == conflict.workbook_connection_id))
        ).scalar_one_or_none()

    if resolution == "keep_excel":
        if rec is not None and rec.structured_json:
            srow = json.loads(rec.structured_json)
            k_match = next(
                (k for k in srow if ExcelAutomationEngine._norm_name(k) == ExcelAutomationEngine._norm_name(conflict.column_name)),
                conflict.column_name,
            )
            srow[k_match] = conflict.excel_value or ""
            rec.structured_json = json.dumps(srow, ensure_ascii=False)
            rec.value = " | ".join(f"{k}: {v}" for k, v in srow.items() if str(v).strip())
            rec.confidence = 1.0
        conflict.status = "resolved_excel"
        conflict.resolved_at = datetime.now()
        if conn:
            await capture_workbook_snapshot(db, sid, conn, approved_paths, commit=False)
        await db.commit()
        return {"resolved": True, "resolution": "keep_excel", "conflict_id": conflict.id}

    # resolution == "keep_app" -> push App record row back to Excel
    if rec is not None and conn is not None:
        doc = (await db.execute(select(Document).where(Document.id == rec.document_id))).scalar_one_or_none()
        srow = json.loads(rec.structured_json or "{}") if rec.structured_json else {conflict.column_name: conflict.app_value or ""}
        payload_item = {
            "id": rec.id,
            "category": rec.category,
            "field_name": rec.field_name,
            "value": rec.value,
            "unit": rec.unit,
            "confidence": 1.0,
            "page_number": rec.page_number or 1,
            "document_name": doc.filename if doc else "Document",
            "validation_status": "approved",
            "structured_row": srow,
        }
        res = await excel_dispatch(
            sid,
            "update_workbook",
            {
                "file_path": conn.file_path,
                "worksheet_name": conflict.worksheet_name,
                "records": [payload_item],
                "duplicate_handling": "update_existing",
                "create_missing_columns": True,
                "force_incompatible_columns": True,
                "approved_paths": approved_paths,
            },
            ExcelAutomationEngine.update_workbook_records,
            file_path_str=conn.file_path,
            worksheet_name=conflict.worksheet_name,
            records_to_insert=[payload_item],
            duplicate_handling="update_existing",
            create_missing_columns=True,
            force_incompatible_columns=True,
            approved_paths=approved_paths,
        )
        conn.last_saved_at = datetime.now()
        if rec.document_id:
            db.add(ExcelSyncAudit(
                session_id=sid,
                document_id=rec.document_id,
                workbook_name=res.get("workbook_name", conn.workbook_name),
                file_path=conn.file_path,
                worksheet_name=conflict.worksheet_name,
                engine_used=res.get("engine_used", "openpyxl"),
                operating_mode="conflict_resolution",
                rows_inserted=res.get("rows_added", 0),
                rows_updated=res.get("rows_updated", 0),
                duplicates_skipped=res.get("duplicates_skipped", 0),
                columns_added=res.get("columns_added", 0),
                total_rows_after=res.get("total_rows", 0),
                verified=bool(res.get("verified")),
                verification_details=res.get("verification_details", ""),
                status="Synchronized" if res.get("verified") else "Failed",
            ))
        await capture_workbook_snapshot(db, sid, conn, approved_paths, commit=False)

    conflict.status = "resolved_app"
    conflict.resolved_at = datetime.now()
    await db.commit()
    return {"resolved": True, "resolution": "keep_app", "conflict_id": conflict.id}
