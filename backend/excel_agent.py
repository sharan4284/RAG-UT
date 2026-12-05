"""
Standalone Windows Desktop Microsoft Excel COM Agent.

Runs inside the interactive Windows user session (default 127.0.0.1:8765) so that
even if the main FastAPI/RAG backend runs in a container or separate service, direct
xlwings / pywin32 COM automation still controls the user's live Microsoft Excel Desktop.
"""

from pathlib import Path
import sys
from typing import Any, Dict, List, Optional

from fastapi import FastAPI, HTTPException
from pydantic import BaseModel

BACKEND_DIR = Path(__file__).resolve().parent
if str(BACKEND_DIR) not in sys.path:
    sys.path.insert(0, str(BACKEND_DIR))

from app.services.excel_automation import ExcelAutomationEngine  # noqa: E402

agent_app = FastAPI(title="ExcelFlow Windows Desktop Excel COM Agent", version="1.0.0")


class AgentPathReq(BaseModel):
    file_path: str
    approved_paths: Optional[List[str]] = None


class AgentCreateSheetReq(BaseModel):
    file_path: str
    worksheet_name: str
    headers: Optional[List[str]] = None
    approved_paths: Optional[List[str]] = None


class AgentUpdateReq(BaseModel):
    file_path: str
    worksheet_name: Optional[str] = None
    records: List[Dict[str, Any]]
    column_mapping: Optional[Dict[str, str]] = None
    duplicate_handling: str = "update_existing"
    create_missing_columns: bool = True
    force_incompatible_columns: bool = False
    approved_paths: Optional[List[str]] = None


@agent_app.get("/health")
def agent_health():
    env = ExcelAutomationEngine.detect_excel_installation()
    return {"agent_status": "READY", "mode": "windows_interactive_com", **env}


@agent_app.post("/browse-dialog")
def agent_browse_dialog():
    chosen = ExcelAutomationEngine.open_native_file_dialog()
    if not chosen:
        return {"cancelled": True}
    return {"cancelled": False, "file_path": chosen}


@agent_app.post("/inspect")
def agent_inspect(req: AgentPathReq):
    try:
        return ExcelAutomationEngine.inspect_workbook(req.file_path, approved_paths=req.approved_paths)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc))


@agent_app.post("/open-desktop")
def agent_open_desktop(req: AgentPathReq):
    try:
        return ExcelAutomationEngine.open_workbook_in_desktop_excel(req.file_path, approved_paths=req.approved_paths)
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
    except PermissionError as exc:
        raise HTTPException(status_code=403, detail=str(exc))


@agent_app.post("/create-worksheet")
def agent_create_worksheet(req: AgentCreateSheetReq):
    try:
        return ExcelAutomationEngine.create_worksheet(
            req.file_path, req.worksheet_name, req.headers, approved_paths=req.approved_paths
        )
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc))


@agent_app.post("/update")
def agent_update(req: AgentUpdateReq):
    try:
        return ExcelAutomationEngine.update_workbook_records(
            file_path_str=req.file_path,
            worksheet_name=req.worksheet_name,
            records_to_insert=req.records,
            column_mapping=req.column_mapping,
            duplicate_handling=req.duplicate_handling,
            create_missing_columns=req.create_missing_columns,
            force_incompatible_columns=req.force_incompatible_columns,
            approved_paths=req.approved_paths,
        )
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail=str(exc))
    except PermissionError as exc:
        raise HTTPException(status_code=423, detail=str(exc))
    except Exception as exc:
        raise HTTPException(status_code=500, detail=str(exc))


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("excel_agent:agent_app", host="127.0.0.1", port=8765, reload=False)
