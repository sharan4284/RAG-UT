"""
Microsoft Excel Desktop & File-Level Automation Engine.
Integrates xlwings (live COM connection to open Microsoft Excel on Windows) and
openpyxl (atomic file-level engine preserving .xlsm VBA macros, ListObject tables,
trailing aggregate formulas, native dates, currency formatting, filters & freeze panes).

Strict Safety Rule:
- Never modifies an actively open Microsoft Excel workbook with openpyxl.
  Updates open workbooks live through xlwings COM and verifies written cell values via Excel Range readback.
- Uses openpyxl atomically for closed workbooks, then re-opens read-only to verify saved cells on disk.
"""

import ctypes
import os
import re
import shutil
import subprocess
import sys
import threading
import time
import logging
import zipfile
from contextlib import contextmanager
from datetime import datetime, date
from difflib import SequenceMatcher
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import unquote, urlparse

import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo

from app.core.config import get_settings, resolve_local_workbook_path

if sys.platform == "win32":
    try:
        import xlwings as xw
        HAS_XLWINGS = True
    except Exception:
        xw = None
        HAS_XLWINGS = False

    try:
        import pythoncom
        HAS_PYTHONCOM = True
    except Exception:
        pythoncom = None
        HAS_PYTHONCOM = False
else:
    xw = None
    HAS_XLWINGS = False
    pythoncom = None
    HAS_PYTHONCOM = False

# Interactive desktop COM (xw.apps) is only supported on Windows in ExcelFlow;
# Linux containers (e.g. Render) never import xlwings or touch COM.
CAN_USE_XLWINGS_COM = bool(HAS_XLWINGS and sys.platform == "win32")

logger = logging.getLogger(__name__)


class ExcelAutomationEngine:
    """Unified Microsoft Excel Desktop (xlwings) + Atomic File (openpyxl) Engine."""

    _env_cache_lock = threading.Lock()
    _env_cache: Optional[Dict[str, Any]] = None
    _env_cache_ts: float = 0.0
    _ENV_CACHE_TTL_SEC: float = 3.0
    _file_locks_guard = threading.Lock()
    _file_locks: Dict[str, threading.RLock] = {}

    @classmethod
    @contextmanager
    def _file_lock(cls, path: Path):
        key = str(Path(path).resolve())
        with cls._file_locks_guard:
            lock = cls._file_locks.setdefault(key, threading.RLock())
        lock.acquire()
        try:
            yield
        finally:
            lock.release()

    @classmethod
    def invalidate_env_cache(cls) -> None:
        with cls._env_cache_lock:
            cls._env_cache = None
            cls._env_cache_ts = 0.0

    HEADER_FILL = PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid")
    HEADER_FONT = Font(color="FFFFFF", bold=True, size=10.5, name="Calibri")
    REVIEW_FILL = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    ALT_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    THIN_BORDER = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    SYNONYM_GROUPS = [
        {"date", "transaction date", "posting date", "posted date", "allocation date", "value date"},
        {"reference number", "reference / cheque no", "transaction id", "ref", "ref no", "reference", "cheque no", "txn id"},
        {"description", "details", "particulars", "narration", "memo", "title", "equipment name"},
        {"debit", "debit amount", "withdrawal", "dr", "paid out"},
        {"credit", "credit amount", "deposit", "cr", "paid in"},
        {"amount", "value", "extracted value", "total amount", "cost", "price", "unit price", "fee"},
        {"balance", "running balance", "closing balance"},
        {"signal id", "signal_id", "signal / gear id", "signal number", "signal no", "gear id", "gear no", "sig id", "signal"},
        {"signal type", "equipment type", "type", "category"},
        {"signal head number", "head number", "head no"},
        {"visible light color", "light color", "aspect color", "signal color"},
        {"illumination status", "lamp status", "lit status"},
        {"light position", "aspect position", "lens position"},
        {"number of visible aspects", "visible aspects", "aspect count"},
        {"verification status", "review status"},
        {"image filename", "image file"},
        {"image reference", "image url", "image path"},
        {"extraction timestamp", "timestamp", "extracted at"},
        {"extracted text", "ocr text", "mast text"},
        {"location", "station", "zone", "site", "area"},
        {"indication", "aspect", "status", "state", "route / aspect"},
        {"equipment id", "item no", "item code", "part sku", "sku", "id", "code", "component id"},
        {"quantity", "qty", "count", "units", "credits"},
        {"remarks", "notes", "comment", "comments", "observation", "validation status"},
        {"unit", "uom"},
        {"confidence", "score"},
        {"source document", "document", "document name", "filename", "source"},
        {"page", "page number", "page reference", "page ref"},
        {"field name", "field", "parameter", "attribute"},
    ]

    PRIMARY_KEY_CANDIDATES = {
        "signal id", "signal / gear id", "signal number", "signal no", "equipment id", "component id",
        "part sku", "item no", "item code", "reference / cheque no", "reference number",
        "transaction id", "waybill id", "invoice number", "invoice no", "id", "code", "course code",
    }

    DATE_COL_HINTS = {"date", "transaction date", "posting date", "posted date", "value date", "allocation date"}
    CURRENCY_COL_HINTS = {"debit", "debit amount", "credit", "credit amount", "amount", "balance", "closing balance", "running balance", "fee", "price", "unit price", "total amount", "cost"}

    @staticmethod
    @contextmanager
    def _com_context():
        """Initializes COM apartment safely for the current thread and balances only if succeeded."""
        should_uninit = False
        if os.name == "nt":
            try:
                ole32 = ctypes.windll.ole32
                hr = ole32.CoInitializeEx(None, 0x2)  # COINIT_APARTMENTTHREADED
                # 0 = S_OK, 1 = S_FALSE (both require matching CoUninitialize per MSDN)
                if hr in (0, 1):
                    should_uninit = True
            except Exception:
                pass
        try:
            yield
        finally:
            if should_uninit:
                try:
                    ctypes.windll.ole32.CoUninitialize()
                except Exception:
                    pass

    @staticmethod
    def _agent_request(endpoint: str, payload: Optional[Dict[str, Any]] = None) -> Optional[Dict[str, Any]]:
        """Optionally forwards desktop Excel COM calls to standalone windows excel_agent.py when EXCEL_AGENT_URL is set."""
        base = (get_settings().excel_agent_url or "").strip().rstrip("/")
        if not base:
            return None
        import httpx
        with httpx.Client(timeout=30.0) as client:
            if payload is None:
                resp = client.get(f"{base}{endpoint}")
            else:
                resp = client.post(f"{base}{endpoint}", json=payload)
            if resp.status_code >= 400:
                detail = resp.json().get("detail", resp.text) if resp.text else str(resp.status_code)
                if resp.status_code == 404:
                    raise FileNotFoundError(detail)
                if resp.status_code in (403, 423):
                    raise PermissionError(detail)
                raise RuntimeError(detail)
            return resp.json()

    @classmethod
    def detect_excel_installation(cls, force_refresh: bool = False) -> Dict[str, Any]:
        delegated = cls._agent_request("/health")
        if delegated is not None:
            return delegated

        now = time.monotonic()
        if not force_refresh:
            with cls._env_cache_lock:
                if cls._env_cache is not None and (now - cls._env_cache_ts) < cls._ENV_CACHE_TTL_SEC:
                    return dict(cls._env_cache)

        candidates = [
            r"C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE",
            r"C:\Program Files (x86)\Microsoft Office\root\Office16\EXCEL.EXE",
            r"C:\Program Files\Microsoft Office\Office16\EXCEL.EXE",
            r"C:\Program Files\Microsoft Office\Office15\EXCEL.EXE",
        ]
        found_exe = next((p for p in candidates if Path(p).exists()), shutil.which("excel"))
        open_books = cls.list_open_workbooks()
        payload = {
            "excel_installed": bool(found_exe),
            "excel_executable": found_exe,
            "xlwings_available": CAN_USE_XLWINGS_COM,
            "openpyxl_available": True,
            "open_workbooks_count": len(open_books),
            "open_workbooks": open_books,
            "execution_mode": "local_interactive_session",
            "status": "EXCEL_OPEN" if open_books else ("EXCEL_INSTALLED" if found_exe else "FILE_MODE_ONLY"),
        }
        with cls._env_cache_lock:
            cls._env_cache = dict(payload)
            cls._env_cache_ts = time.monotonic()
        return payload

    @classmethod
    def _candidate_onedrive_roots(cls) -> List[Path]:
        roots: List[Path] = []
        for env_key in ("OneDrive", "OneDriveConsumer", "OneDriveCommercial"):
            val = os.environ.get(env_key)
            if val and Path(val).exists():
                roots.append(Path(val).resolve())
        for fallback in (
            Path.home() / "OneDrive",
            Path.home() / "Documents",
            Path.home() / "Desktop",
            Path.home() / "Downloads",
            get_settings().output_path,
        ):
            if fallback.exists() and fallback.resolve() not in roots:
                roots.append(fallback.resolve())
        roots.extend(get_settings().allowed_local_roots)
        dedup: List[Path] = []
        seen = set()
        for r in roots:
            key = str(r).lower()
            if key not in seen and r.exists():
                seen.add(key)
                dedup.append(r)
        return dedup

    @classmethod
    def _resolve_com_book_local_path(cls, bk) -> Optional[Path]:
        """Resolves a COM Workbook object's path to a real local Path, translating OneDrive/SharePoint https URLs."""
        try:
            full = (getattr(bk, "fullname", "") or "").strip()
        except Exception:
            full = ""
        try:
            bk_name = (getattr(bk, "name", "") or "").strip()
        except Exception:
            bk_name = ""

        if not full:
            return None

        # Standard local filesystem path
        if not full.lower().startswith(("http://", "https://", "file://")):
            p = Path(full)
            if p.suffix.lower() in (".xlsx", ".xlsm") and p.exists():
                return p.resolve()
            return None

        # file:// URI
        if full.lower().startswith("file://"):
            parsed = urlparse(full)
            local_str = unquote(parsed.path).lstrip("/")
            p = Path(local_str)
            if p.suffix.lower() in (".xlsx", ".xlsm") and p.exists():
                return p.resolve()

        # OneDrive / SharePoint https://d.docs.live.net/<cid>/... URL returned by Excel COM
        parsed = urlparse(full)
        rel_parts = [unquote(seg) for seg in parsed.path.split("/") if seg]
        if rel_parts:
            roots = cls._candidate_onedrive_roots()
            for root in roots:
                for start_idx in range(len(rel_parts)):
                    candidate = root.joinpath(*rel_parts[start_idx:])
                    if candidate.suffix.lower() in (".xlsx", ".xlsm") and candidate.exists():
                        return candidate.resolve()
            # Direct filename fallback inside root directories if URL path layout differs
            fname = rel_parts[-1] if rel_parts else bk_name
            if fname and Path(fname).suffix.lower() in (".xlsx", ".xlsm"):
                for root in roots:
                    direct = root / fname
                    if direct.exists():
                        return direct.resolve()
        return None

    @classmethod
    def list_open_workbooks(cls) -> List[Dict[str, Any]]:
        """Lists workbooks currently open inside running Microsoft Excel instances."""
        if not CAN_USE_XLWINGS_COM:
            return []
        result: List[Dict[str, Any]] = []
        seen_paths = set()
        with cls._com_context():
            try:
                for app in list(xw.apps):
                    try:
                        for bk in list(app.books):
                            resolved_p = cls._resolve_com_book_local_path(bk)
                            if resolved_p is None:
                                continue
                            key = str(resolved_p).lower()
                            if key in seen_paths:
                                continue
                            seen_paths.add(key)
                            sheets = [s.name for s in bk.sheets]
                            active_sheet = bk.sheets.active.name if sheets else "Sheet1"
                            result.append({
                                "name": bk.name,
                                "file_path": str(resolved_p),
                                "sheets": sheets,
                                "active_sheet": active_sheet,
                            })
                    except Exception:
                        continue
            except Exception:
                pass
        return result

    @classmethod
    def _find_open_xlwings_book(cls, target_path: Path):
        """Must be called with COM initialized inside the caller thread."""
        if not CAN_USE_XLWINGS_COM:
            return None
        resolved_target = str(target_path.resolve()).lower()
        target_name = target_path.name.lower()
        try:
            apps_list = list(xw.apps)
        except Exception:
            return None
        for app in apps_list:
            try:
                for bk in list(app.books):
                    resolved_com = cls._resolve_com_book_local_path(bk)
                    if resolved_com is not None and str(resolved_com).lower() == resolved_target:
                        return bk
                    # Secondary match by workbook name + matching parent folder only if fullname was a OneDrive cloud URL
                    full = (getattr(bk, "fullname", "") or "").strip()
                    if full.lower().startswith("https://") and (getattr(bk, "name", "") or "").lower() == target_name:
                        parent_hint = target_path.parent.name.lower()
                        if resolved_com is None and parent_hint and parent_hint in unquote(full).lower():
                            return bk
            except Exception:
                continue
        return None

    @staticmethod
    def _read_xlwings_sheet_matrix(ws) -> List[List[Any]]:
        """Reads an open xlwings worksheet anchored at A1 cleanly as a 2D list (fixes 1-cell/1-col str/1D bug)."""
        used = ws.used_range
        if not used:
            return []
        last_r = max(int(used.last_cell.row or 1), 1)
        last_c = max(int(used.last_cell.column or 1), 1)
        vals = ws.range((1, 1), (last_r, last_c)).options(ndim=2).value
        if not vals:
            return []
        return [list(r) for r in vals]

    @classmethod
    def open_native_file_dialog(cls, initial_dir: Optional[str] = None) -> Optional[str]:
        """Opens a native Windows Explorer file dialog in an isolated main-thread GUI subprocess."""
        start_dir = initial_dir
        if not start_dir:
            docs_dir = Path.home() / "Documents"
            out_dir = get_settings().output_path
            start_dir = str(docs_dir if docs_dir.exists() else out_dir)

        tk_script = (
            "import sys, tkinter as tk\n"
            "from tkinter import filedialog\n"
            "root = tk.Tk()\n"
            "root.withdraw()\n"
            "try:\n"
            "    root.attributes('-topmost', True)\n"
            "    root.update()\n"
            "except Exception:\n"
            "    pass\n"
            "sel = filedialog.askopenfilename(\n"
            "    parent=root,\n"
            "    title='Select Microsoft Excel Workbook (.xlsx or .xlsm)',\n"
            "    initialdir=sys.argv[1],\n"
            "    filetypes=[('Microsoft Excel Workbooks', '*.xlsx *.xlsm'), ('Excel Workbook', '*.xlsx'), ('Macro-Enabled Workbook', '*.xlsm')]\n"
            ")\n"
            "try:\n"
            "    root.destroy()\n"
            "except Exception:\n"
            "    pass\n"
            "print(sel or '')\n"
        )
        try:
            proc = subprocess.run(
                [sys.executable, "-c", tk_script, start_dir],
                capture_output=True,
                text=True,
                timeout=120,
            )
            chosen = (proc.stdout or "").strip()
            return chosen or None
        except Exception as exc:
            logger.warning(f"Native OS file dialog unavailable ({exc})")
            return None

    @classmethod
    def browse_filesystem(cls, dir_path: Optional[str] = None) -> Dict[str, Any]:
        """Lists permitted local folders and .xlsx/.xlsm workbooks for instant in-app browsing."""
        settings = get_settings()
        allowed_roots = settings.allowed_local_roots

        quick_places: List[Dict[str, str]] = []
        candidates = [
            ("Outputs Folder", settings.output_path),
            ("Project Root", settings.output_path.parent.parent),
            ("OneDrive", Path.home() / "OneDrive"),
            ("Documents", Path.home() / "Documents"),
            ("Desktop", Path.home() / "Desktop"),
            ("Downloads", Path.home() / "Downloads"),
        ]
        seen_q = set()
        for label, p in candidates:
            if p.exists():
                rp = str(p.resolve())
                if rp.lower() not in seen_q:
                    seen_q.add(rp.lower())
                    quick_places.append({"label": label, "path": rp})

        if dir_path:
            target = Path(dir_path.strip()).resolve()
        else:
            target = settings.output_path.resolve() if settings.output_path.exists() else Path.home().resolve()

        in_scope = any(target == r or r in target.parents for r in allowed_roots)
        if not in_scope:
            raise PermissionError("Requested folder is outside permitted user/project directories.")
        if not target.exists() or not target.is_dir():
            raise FileNotFoundError(f"Directory not found: {target}")

        parent = target.parent
        parent_in_scope = parent != target and any(parent == r or r in parent.parents for r in allowed_roots)

        skip_dirs = {"node_modules", ".git", "__pycache__", ".venv", "venv", ".excel_backups", "chroma_db"}
        directories: List[Dict[str, str]] = []
        workbooks: List[Dict[str, Any]] = []
        for entry in sorted(target.iterdir(), key=lambda x: (not x.is_dir(), x.name.lower())):
            if entry.name.startswith("~$"):
                continue
            try:
                if entry.is_dir():
                    if entry.name in skip_dirs or entry.name.startswith("."):
                        continue
                    directories.append({"name": entry.name, "path": str(entry.resolve())})
                elif entry.is_file() and entry.suffix.lower() in (".xlsx", ".xlsm"):
                    st = entry.stat()
                    workbooks.append({
                        "name": entry.name,
                        "file_path": str(entry.resolve()),
                        "size_kb": round(st.st_size / 1024, 1),
                        "modified_at": datetime.fromtimestamp(st.st_mtime).isoformat(),
                    })
            except PermissionError:
                continue

        return {
            "current_dir": str(target),
            "parent_dir": str(parent) if parent_in_scope else None,
            "quick_places": quick_places,
            "directories": directories,
            "workbooks": workbooks,
        }

    @classmethod
    def open_workbook_in_desktop_excel(cls, file_path_str: str, approved_paths: Optional[List[str]] = None) -> Dict[str, Any]:
        cls.invalidate_env_cache()
        p = resolve_local_workbook_path(file_path_str, explicitly_approved_paths=approved_paths)
        if not p.exists():
            raise FileNotFoundError(f"Workbook not found: {p}")

        # Repair any stale ListObject table autoFilter mismatch from older runs before Excel Desktop opens it
        try:
            cls._repair_openpyxl_table_filters(p)
        except Exception as repair_exc:
            logger.debug(f"Table metadata pre-open check note: {repair_exc}")

        if not CAN_USE_XLWINGS_COM:
            if os.name == "nt":
                os.startfile(str(p))
            return {"opened": True, "method": "os_startfile", "file_path": str(p)}

        with cls._com_context():
            try:
                bk = cls._find_open_xlwings_book(p)
                if bk is not None:
                    try:
                        bk.app.visible = True
                        bk.activate()
                    except Exception:
                        pass
                    return {
                        "opened": True,
                        "method": "xlwings_com",
                        "file_path": str(p),
                        "sheets": [s.name for s in bk.sheets],
                    }
                # If Excel Desktop is already open, attach directly via COM; otherwise launch via Shell (os.startfile)
                if list(xw.apps):
                    bk = xw.apps.active.books.open(str(p))
                    try:
                        bk.app.visible = True
                    except Exception:
                        pass
                    return {
                        "opened": True,
                        "method": "xlwings_com",
                        "file_path": str(p),
                        "sheets": [s.name for s in bk.sheets],
                    }
            except Exception as com_exc:
                logger.warning(f"Excel COM open fallback to OS shell for '{p.name}': {com_exc}")

        os.startfile(str(p))
        return {"opened": True, "method": "os_startfile", "file_path": str(p)}

    @classmethod
    def inspect_workbook(
        cls, file_path_str: str, approved_paths: Optional[List[str]] = None
    ) -> Dict[str, Any]:
        """Reads worksheets, Row 1 headers, row counts, and live Excel status safely."""
        cls.invalidate_env_cache()
        p = resolve_local_workbook_path(file_path_str, explicitly_approved_paths=approved_paths)
        if not p.exists():
            # Convenience fallback: resolve bare filenames (e.g. "ExcelFlow_Auto_Output.xlsx") inside backend/outputs/
            raw_clean = (file_path_str or "").strip().strip('"').strip("'")
            if raw_clean and not Path(raw_clean).is_absolute() and Path(raw_clean).parent == Path("."):
                alt = (get_settings().output_path / raw_clean).resolve()
                if alt.exists():
                    p = alt
        if not p.exists():
            raise FileNotFoundError(f"Excel workbook not found: {p}")

        if CAN_USE_XLWINGS_COM:
            with cls._com_context():
                try:
                    open_bk = cls._find_open_xlwings_book(p)
                    if open_bk is not None:
                        sheets_meta: List[Dict[str, Any]] = []
                        for ws in open_bk.sheets:
                            vals = cls._read_xlwings_sheet_matrix(ws)
                            headers = [str(c).strip() for c in vals[0] if c is not None and str(c).strip()] if vals else []
                            data_rows = []
                            for r in vals[1:9]:
                                if any(c is not None and str(c).strip() != "" for c in r):
                                    data_rows.append(["" if c is None else str(c) for c in r[:len(headers) or len(r)]])
                            non_empty_rows = sum(
                                1 for r in vals[1:]
                                if any(c is not None and str(c).strip() != "" for c in r)
                            ) if len(vals) > 1 else 0
                            sheets_meta.append({
                                "sheet_name": ws.name,
                                "headers": headers,
                                "column_types": cls._infer_column_types(headers, data_rows),
                                "row_count": non_empty_rows,
                                "has_formulas": any(isinstance(c, str) and c.startswith("=") for r in vals[1:] for c in r if c is not None),
                                "preview_rows": data_rows,
                            })
                        return {
                            "workbook_name": p.name,
                            "file_path": str(p),
                            "is_open_in_excel": True,
                            "is_macro_enabled": p.suffix.lower() == ".xlsm",
                            "sheets": sheets_meta,
                        }
                except Exception as e:
                    logger.debug(f"Live Excel inspect fallback to openpyxl: {e}")

        # Closed workbook -> read cleanly via openpyxl read_only under file lock
        with cls._file_lock(p):
            wb = openpyxl.load_workbook(str(p), data_only=False, read_only=True)
            sheets_meta = []
            try:
                for sname in wb.sheetnames:
                    ws = wb[sname]
                    rows_iter = ws.iter_rows(values_only=True)
                    all_rows = []
                    for r_idx, r in enumerate(rows_iter):
                        if r_idx > 2500:
                            break
                        all_rows.append(r)

                    headers: List[str] = []
                    if all_rows:
                        headers = [str(c).strip() for c in all_rows[0] if c is not None and str(c).strip()]

                    preview_rows: List[List[str]] = []
                    non_empty_data = 0
                    has_formulas = False
                    for row in all_rows[1:]:
                        if any(c is not None and str(c).strip() != "" for c in row):
                            non_empty_data += 1
                            if any(isinstance(c, str) and c.strip().startswith("=") for c in row):
                                has_formulas = True
                            if len(preview_rows) < 8:
                                col_lim = len(headers) or len(row)
                                preview_rows.append(["" if c is None else str(c) for c in row[:col_lim]])

                    col_types = cls._infer_column_types(headers, preview_rows)
                    sheets_meta.append({
                        "sheet_name": sname,
                        "headers": headers,
                        "column_types": col_types,
                        "row_count": non_empty_data,
                        "has_formulas": has_formulas,
                        "preview_rows": preview_rows,
                    })
            finally:
                wb.close()

        return {
            "workbook_name": p.name,
            "file_path": str(p),
            "is_open_in_excel": False,
            "is_macro_enabled": p.suffix.lower() == ".xlsm",
            "sheets": sheets_meta,
        }

    @classmethod
    def create_new_workbook(
        cls,
        file_path_str: str,
        worksheet_name: str = "Extracted_Data",
        headers: Optional[List[str]] = None,
        approved_paths: Optional[List[str]] = None,
    ) -> Dict[str, Any]:
        p = resolve_local_workbook_path(file_path_str, explicitly_approved_paths=approved_paths)
        if p.suffix.lower() == ".xlsm":
            raise ValueError("Creating brand-new macro-enabled .xlsm templates from scratch is unsupported; select an existing .xlsm or create .xlsx.")
        p.parent.mkdir(parents=True, exist_ok=True)
        clean_tab = cls.sanitize_sheet_name(worksheet_name or "Extracted_Data")

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = clean_tab
        ws.views.sheetView[0].showGridLines = True

        if headers:
            cls._write_styled_headers_openpyxl(ws, headers)
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
            cls._autofit_columns(ws)

        cls._atomic_save_openpyxl(wb, p)
        return cls.inspect_workbook(str(p), approved_paths=approved_paths)

    @classmethod
    def create_worksheet(
        cls,
        file_path_str: str,
        worksheet_name: str,
        headers: Optional[List[str]] = None,
        approved_paths: Optional[List[str]] = None,
    ) -> Dict[str, Any]:
        p = resolve_local_workbook_path(file_path_str, explicitly_approved_paths=approved_paths)
        if not p.exists():
            raise FileNotFoundError(f"Workbook not found: {p}")
        clean_tab = cls.sanitize_sheet_name(worksheet_name)

        if CAN_USE_XLWINGS_COM:
            with cls._com_context():
                open_bk = cls._find_open_xlwings_book(p)
                if open_bk is not None:
                    if clean_tab not in [s.name for s in open_bk.sheets]:
                        ws = open_bk.sheets.add(name=clean_tab, after=open_bk.sheets[-1])
                        if headers:
                            ws.range("A1").value = [headers]
                            cls._style_headers_xlwings(ws, len(headers))
                    open_bk.save()
                    return cls.inspect_workbook(str(p), approved_paths=approved_paths)

        keep_vba = p.suffix.lower() == ".xlsm"
        wb = openpyxl.load_workbook(str(p), keep_vba=keep_vba)
        if clean_tab not in wb.sheetnames:
            ws = wb.create_sheet(title=clean_tab)
            ws.views.sheetView[0].showGridLines = True
            if headers:
                cls._write_styled_headers_openpyxl(ws, headers)
                ws.freeze_panes = "A2"
                ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
                cls._autofit_columns(ws)
        cls._atomic_save_openpyxl(wb, p)
        return cls.inspect_workbook(str(p), approved_paths=approved_paths)

    @classmethod
    def suggest_column_mapping(
        cls, records: List[Dict[str, Any]], target_headers: Optional[List[str]] = None
    ) -> Dict[str, Any]:
        source_fields = cls._collect_source_fields(records)
        if not target_headers:
            proposed = list(source_fields) or ["Category", "Field Name", "Extracted Value"]
            mapping = {h: h for h in proposed}
            return {
                "target_headers": proposed,
                "source_fields": source_fields,
                "suggested_mapping": mapping,
                "ambiguous_fields": [],
                "unmapped_source_fields": [],
                "incompatible_columns": False,
                "requires_user_approval": False,
                "is_new_schema": True,
                "preview_rows": cls._preview_rows(records, proposed, mapping),
            }

        # Global pairwise scoring for highest-accuracy mapping (Transaction Date -> Date, Reference Number -> Transaction ID, etc.)
        pairs: List[Tuple[float, str, str]] = []
        for tgt in target_headers:
            for src in source_fields:
                sc = cls._similarity(tgt, src)
                if sc >= 0.52:
                    pairs.append((sc, tgt, src))
        pairs.sort(key=lambda x: x[0], reverse=True)

        mapping: Dict[str, str] = {}
        used_sources = set()
        ambiguous: List[Dict[str, Any]] = []
        for sc, tgt, src in pairs:
            if tgt in mapping or src in used_sources:
                continue
            mapping[tgt] = src
            used_sources.add(src)
            if sc < 0.78:
                ambiguous.append({
                    "target_column": tgt,
                    "suggested_source": src,
                    "confidence": round(sc, 2),
                })

        unmapped_sources = [s for s in source_fields if s not in used_sources]
        non_meta_mapped = [
            k for k in mapping.keys()
            if cls._norm_name(k) not in ("source document", "page", "page number", "page reference", "confidence")
        ]
        incompatible = (len(non_meta_mapped) == 0 and len(source_fields) > 0)
        return {
            "target_headers": list(target_headers),
            "source_fields": source_fields,
            "suggested_mapping": mapping,
            "ambiguous_fields": ambiguous,
            "unmapped_source_fields": unmapped_sources,
            "incompatible_columns": incompatible,
            "requires_user_approval": incompatible or bool(ambiguous),
            "is_new_schema": False,
            "preview_rows": cls._preview_rows(records, list(target_headers), mapping),
        }

    @classmethod
    def update_workbook_records(
        cls,
        file_path_str: str,
        worksheet_name: Optional[str],
        records_to_insert: List[Dict[str, Any]],
        column_mapping: Optional[Dict[str, str]] = None,
        duplicate_handling: str = "update_existing",
        create_missing_columns: bool = True,
        force_incompatible_columns: bool = False,
        approved_paths: Optional[List[str]] = None,
    ) -> Dict[str, Any]:
        """
        Automatically chooses:
        - Live Microsoft Excel Desktop COM update (xlwings) when workbook is currently open in Excel.
        - Atomic openpyxl file update (preserving .xlsm macros, tables & formulas) when workbook is closed.
        Saves the workbook cleanly and verifies written cells afterwards.
        """
        p = resolve_local_workbook_path(file_path_str, explicitly_approved_paths=approved_paths)
        if not p.exists():
            raise FileNotFoundError(f"Target workbook does not exist: {p}")

        clean_tab = cls.sanitize_sheet_name(worksheet_name or "Extracted_Data")
        if not records_to_insert:
            return {
                "status": "Synchronized",
                "workbook_name": p.name,
                "file_path": str(p),
                "worksheet_name": clean_tab,
                "engine_used": "none",
                "live_excel_updated": False,
                "rows_added": 0,
                "rows_updated": 0,
                "duplicates_skipped": 0,
                "columns_added": 0,
                "total_rows": 0,
                "inserted_row_numbers": [],
                "mapping_used": {},
                "backup_created": "",
                "verified": True,
                "verification_details": "No candidate rows to insert.",
            }

        delegated = cls._agent_request("/update", {
            "file_path": str(p),
            "worksheet_name": clean_tab,
            "records": records_to_insert,
            "column_mapping": column_mapping,
            "duplicate_handling": duplicate_handling,
            "create_missing_columns": create_missing_columns,
            "force_incompatible_columns": force_incompatible_columns,
            "approved_paths": approved_paths,
        })
        if delegated is not None:
            return delegated

        # Check if Excel Desktop is actively controlling this workbook via COM (Windows only)
        if CAN_USE_XLWINGS_COM:
            with cls._com_context():
                open_bk = cls._find_open_xlwings_book(p)
                if open_bk is not None:
                    return cls._update_via_xlwings_live(
                        book=open_bk,
                        path=p,
                        sheet_name=clean_tab,
                        records=records_to_insert,
                        column_mapping=column_mapping,
                        duplicate_handling=duplicate_handling,
                        create_missing_columns=create_missing_columns,
                        force_incompatible_columns=force_incompatible_columns,
                    )

        with cls._file_lock(p):
            return cls._update_via_openpyxl_closed(
                path=p,
                sheet_name=clean_tab,
                records=records_to_insert,
                column_mapping=column_mapping,
                duplicate_handling=duplicate_handling,
                create_missing_columns=create_missing_columns,
                force_incompatible_columns=force_incompatible_columns,
            )

    # ── OpenPyXL Atomic Closed-Workbook Writer ───────────────────────────

    @classmethod
    def _update_via_openpyxl_closed(
        cls,
        path: Path,
        sheet_name: str,
        records: List[Dict[str, Any]],
        column_mapping: Optional[Dict[str, str]],
        duplicate_handling: str,
        create_missing_columns: bool,
        force_incompatible_columns: bool,
    ) -> Dict[str, Any]:
        # Timestamped safety backup before mutation (placed in .backups/ subfolder to keep target folder clean)
        backup_dir = path.parent / ".excel_backups"
        backup_dir.mkdir(parents=True, exist_ok=True)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_path = backup_dir / f"{path.stem}_{ts}{path.suffix}.bak"
        shutil.copy2(str(path), str(backup_path))

        keep_vba = path.suffix.lower() == ".xlsm"
        try:
            wb = openpyxl.load_workbook(str(path), keep_vba=keep_vba)
        except PermissionError as pe:
            raise PermissionError(
                f"Workbook '{path.name}' is locked by another process ({pe}). Close or unlock it and retry."
            ) from pe

        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        else:
            ws = wb.create_sheet(title=sheet_name)
            ws.views.sheetView[0].showGridLines = True

        existing_headers: List[str] = []
        header_row = 1
        meta_banner = None
        for r_rec in records:
            sr = r_rec.get("structured_row")
            if isinstance(sr, dict) and isinstance(sr.get("_report_metadata"), dict) and sr["_report_metadata"]:
                meta_banner = sr["_report_metadata"]
                break

        # Detect existing header row (either Row 1 or below a Report Metadata Banner on rows 1..10)
        if ws.max_row >= 1:
            if ws.tables:
                try:
                    first_tbl = next(iter(ws.tables.values()))
                    m_hr = re.match(r"^[A-Z]+(\d+):", str(first_tbl.ref or ""))
                    if m_hr:
                        header_row = int(m_hr.group(1))
                except Exception:
                    header_row = 1
            elif ws.max_row > 1:
                for probe_r in range(1, min(11, ws.max_row + 1)):
                    v0 = str(ws.cell(row=probe_r, column=1).value or "").strip().lower()
                    if v0 in ("s.no.", "s.no", "sno", "sl.no.", "invoice number", "transaction date"):
                        header_row = probe_r
                        break
            for c in range(1, ws.max_column + 1):
                v = ws.cell(row=header_row, column=c).value
                if v is not None and str(v).strip():
                    existing_headers.append(str(v).strip())

        is_academic_sheet = any(
            isinstance(r.get("structured_row"), dict) and r["structured_row"].get("_sheet_kind") == "academic_report"
            for r in records
        )

        columns_added = 0
        if not existing_headers:
            suggestion = cls.suggest_column_mapping(records, None)
            existing_headers = suggestion["target_headers"]
            effective_mapping = column_mapping or suggestion["suggested_mapping"]
            if meta_banner and ws.max_row <= 1:
                header_row = cls._write_report_metadata_banner_openpyxl(ws, meta_banner, max(len(existing_headers), 6))
            cls._write_styled_headers_openpyxl(ws, existing_headers, header_row=header_row)
            ws.freeze_panes = f"A{header_row + 1}"
            columns_added = len(existing_headers)
        else:
            if column_mapping:
                effective_mapping = dict(column_mapping)
            else:
                suggestion = cls.suggest_column_mapping(records, existing_headers)
                if suggestion.get("incompatible_columns") and not force_incompatible_columns:
                    wb.close()
                    return {
                        "status": "awaiting_approval",
                        "workbook_name": path.name,
                        "file_path": str(path),
                        "worksheet_name": sheet_name,
                        "engine_used": "openpyxl",
                        "live_excel_updated": False,
                        "rows_added": 0,
                        "rows_updated": 0,
                        "duplicates_skipped": 0,
                        "columns_added": 0,
                        "total_rows": ws.max_row,
                        "inserted_row_numbers": [],
                        "mapping_used": suggestion.get("suggested_mapping", {}),
                        "backup_created": str(backup_path),
                        "verified": False,
                        "error_message": (
                            f"Worksheet '{sheet_name}' columns ({', '.join(existing_headers)}) differ from document fields "
                            f"({', '.join(suggestion['source_fields'][:6])}). Review column mapping or enable 'Separate worksheet per document'."
                        ),
                    }
                effective_mapping = suggestion["suggested_mapping"]

            if create_missing_columns:
                mapped_srcs = set(effective_mapping.values())
                unmapped_srcs = [s for s in cls._collect_source_fields(records) if s not in mapped_srcs]
                for tgt_col in list(effective_mapping.keys()):
                    if tgt_col and tgt_col not in existing_headers:
                        existing_headers.append(tgt_col)
                        c = ws.cell(row=header_row, column=len(existing_headers), value=tgt_col)
                        cls._style_single_header(c)
                        columns_added += 1
                if not column_mapping and unmapped_srcs:
                    for src_col in unmapped_srcs:
                        if src_col not in existing_headers:
                            existing_headers.append(src_col)
                            effective_mapping[src_col] = src_col
                            c = ws.cell(row=header_row, column=len(existing_headers), value=src_col)
                            cls._style_single_header(c)
                            columns_added += 1

        # Scan existing rows, preserve trailing summary formula row (e.g. =SUM(D2:D10)), and build PK index
        existing_signatures = set()
        pk_col_idx = cls._find_primary_key_col(existing_headers)
        pk_to_row: Dict[str, Tuple[int, Tuple[str, ...]]] = {}
        summary_formula_row: Optional[int] = None
        last_data_row = header_row

        for r in range(header_row + 1, ws.max_row + 1):
            row_vals = [ws.cell(row=r, column=c).value for c in range(1, len(existing_headers) + 1)]
            if not any(v is not None and str(v).strip() != "" for v in row_vals):
                continue

            has_agg_formula = any(
                isinstance(v, str) and v.strip().startswith("=") and any(fn in v.upper() for fn in ("SUM(", "AVERAGE(", "COUNT(", "SUBTOTAL("))
                for v in row_vals
            )
            has_total_lbl = any(
                isinstance(v, str) and v.strip().lower() in ("total", "grand total", "summary total")
                for v in row_vals
            )
            if has_agg_formula or has_total_lbl:
                if summary_formula_row is None:
                    summary_formula_row = r
                continue

            last_data_row = r
            sig = tuple(cls._norm_cell(v) for v in row_vals)
            existing_signatures.add(sig)
            if pk_col_idx is not None:
                pk_val = cls._norm_cell(row_vals[pk_col_idx])
                if pk_val and pk_val not in ("-", "n/a"):
                    pk_to_row[pk_val] = (r, sig)

        new_rows: List[Tuple[Dict[str, Any], List[Any]]] = []
        updated_rows_list: List[Tuple[int, Dict[str, Any], List[Any]]] = []
        duplicates_skipped = 0

        for rec in records:
            flat = cls._record_to_flat_dict(rec)
            row_vals: List[Any] = []
            for h in existing_headers:
                src_key = effective_mapping.get(h)
                if not src_key:
                    src_key = next((k for k in flat if cls._norm_name(k) == cls._norm_name(h)), None)
                raw_v = flat.get(src_key, "") if src_key else ""
                row_vals.append(cls._parse_typed_cell(h, raw_v))

            non_meta = [
                row_vals[i]
                for i, h in enumerate(existing_headers)
                if cls._norm_name(h) not in ("source document", "page", "page number", "page reference", "confidence")
            ]
            if not any(v is not None and str(v).strip() != "" for v in non_meta):
                continue

            sig = tuple(cls._norm_cell(v) for v in row_vals)
            if duplicate_handling != "append_all" and sig in existing_signatures:
                duplicates_skipped += 1
                continue

            did_update = False
            if duplicate_handling == "update_existing" and pk_col_idx is not None:
                pk_val = sig[pk_col_idx]
                if pk_val in pk_to_row:
                    t_row, old_sig = pk_to_row[pk_val]
                    if sig != old_sig:
                        updated_rows_list.append((t_row, rec, row_vals))
                        existing_signatures.add(sig)
                        pk_to_row[pk_val] = (t_row, sig)
                        did_update = True
                    else:
                        duplicates_skipped += 1
                        did_update = True

            if not did_update:
                existing_signatures.add(sig)
                new_rows.append((rec, row_vals))

        # Apply in-place updates
        for target_r, rec_meta, vals in updated_rows_list:
            cls._write_row_openpyxl(ws, target_r, existing_headers, vals, rec_meta)

        inserted_row_numbers: List[int] = []
        inserted_count = len(new_rows)
        if inserted_count > 0:
            insert_start = last_data_row + 1
            if summary_formula_row is not None and insert_start <= summary_formula_row:
                ws.insert_rows(summary_formula_row, amount=inserted_count)
                cls._shift_summary_formulas(ws, summary_formula_row + inserted_count, insert_start - 1 + inserted_count)
                insert_start = summary_formula_row

            for offset, (rec_meta, vals) in enumerate(new_rows):
                r_idx = insert_start + offset
                inserted_row_numbers.append(r_idx)
                cls._write_row_openpyxl(ws, r_idx, existing_headers, vals, rec_meta)

            final_data_end = inserted_row_numbers[-1]
        else:
            final_data_end = max(last_data_row, header_row + 1)

        # Keep AutoFilter & Excel ListObject table bounds + autoFilter.ref + TableColumns synchronized
        cls._sync_worksheet_table_bounds(
            ws, sheet_name, existing_headers, final_data_end,
            is_xlsx=(path.suffix.lower() == ".xlsx"), header_row=header_row,
        )

        # Add automatic Subtotal row for multi-row numeric/currency sheets (skip academic attendance/mark sheets)
        if not is_academic_sheet and summary_formula_row is None and len(new_rows) >= 2 and final_data_end >= header_row + 2:
            cls._append_totals_row_openpyxl(ws, existing_headers, final_data_end, new_rows, start_row=header_row + 1)

        # Conditional formatting for review/verified statuses + attendance % thresholds
        cls._apply_status_conditional_formatting(ws, existing_headers, max(final_data_end, header_row + 1), start_row=header_row + 1)

        ws.freeze_panes = f"A{header_row + 1}"
        cls._autofit_columns(ws)
        total_rows_after = ws.max_row

        cls._atomic_save_openpyxl(wb, path)

        # Post-save disk verification
        verified = False
        details = ""
        try:
            v_wb = openpyxl.load_workbook(str(path), data_only=False, read_only=True)
            v_ws = v_wb[sheet_name]
            v_rows = v_ws.max_row or 0
            if inserted_count == 0 or (inserted_row_numbers and v_rows >= inserted_row_numbers[-1]):
                verified = True
                details = f"Verified saved on disk ({v_rows} rows in '{sheet_name}')."
            else:
                details = f"Saved row mismatch ({v_rows} < {inserted_row_numbers[-1]})."
            v_wb.close()
        except Exception as ve:
            details = f"Verification read error: {ve}"

        return {
            "status": "Synchronized" if verified else "Failed",
            "workbook_name": path.name,
            "file_path": str(path),
            "worksheet_name": sheet_name,
            "engine_used": "openpyxl",
            "live_excel_updated": False,
            "rows_added": inserted_count,
            "rows_updated": len(updated_rows_list),
            "duplicates_skipped": duplicates_skipped,
            "columns_added": columns_added,
            "total_rows": total_rows_after,
            "inserted_row_numbers": inserted_row_numbers,
            "mapping_used": effective_mapping,
            "backup_created": str(backup_path),
            "verified": verified,
            "verification_details": details,
        }

    # ── Live Microsoft Excel Desktop Writer (xlwings COM) ────────────────

    @classmethod
    def _update_via_xlwings_live(
        cls,
        book: Any,
        path: Path,
        sheet_name: str,
        records: List[Dict[str, Any]],
        column_mapping: Optional[Dict[str, str]],
        duplicate_handling: str,
        create_missing_columns: bool,
        force_incompatible_columns: bool,
    ) -> Dict[str, Any]:
        """Must run inside active COM context (caller wraps _co_init / _co_uninit)."""
        sheet_names = [s.name for s in book.sheets]
        if sheet_name in sheet_names:
            ws = book.sheets[sheet_name]
        else:
            ws = book.sheets.add(name=sheet_name, after=book.sheets[-1])

        vals = cls._read_xlwings_sheet_matrix(ws)

        existing_headers = [str(c).strip() for c in vals[0] if c is not None and str(c).strip()] if vals else []
        columns_added = 0
        if not existing_headers:
            suggestion = cls.suggest_column_mapping(records, None)
            existing_headers = suggestion["target_headers"]
            effective_mapping = column_mapping or suggestion["suggested_mapping"]
            ws.range("A1").value = [existing_headers]
            cls._style_headers_xlwings(ws, len(existing_headers))
            columns_added = len(existing_headers)
        else:
            if column_mapping:
                effective_mapping = dict(column_mapping)
            else:
                suggestion = cls.suggest_column_mapping(records, existing_headers)
                if suggestion.get("incompatible_columns") and not force_incompatible_columns:
                    return {
                        "status": "awaiting_approval",
                        "workbook_name": path.name,
                        "file_path": str(path),
                        "worksheet_name": sheet_name,
                        "engine_used": "xlwings_live",
                        "live_excel_updated": True,
                        "rows_added": 0,
                        "rows_updated": 0,
                        "duplicates_skipped": 0,
                        "columns_added": 0,
                        "total_rows": len(vals),
                        "inserted_row_numbers": [],
                        "mapping_used": suggestion.get("suggested_mapping", {}),
                        "backup_created": "",
                        "verified": False,
                        "error_message": f"Open worksheet '{sheet_name}' columns differ from document fields; approve mapping before inserting.",
                    }
                effective_mapping = suggestion["suggested_mapping"]

            if create_missing_columns:
                mapped_srcs = set(effective_mapping.values())
                unmapped_srcs = [s for s in cls._collect_source_fields(records) if s not in mapped_srcs]
                for tgt_col in list(effective_mapping.keys()):
                    if tgt_col and tgt_col not in existing_headers:
                        existing_headers.append(tgt_col)
                        col_let = get_column_letter(len(existing_headers))
                        ws.range(f"{col_let}1").value = tgt_col
                        columns_added += 1
                if not column_mapping and unmapped_srcs:
                    for src_col in unmapped_srcs:
                        if src_col not in existing_headers:
                            existing_headers.append(src_col)
                            effective_mapping[src_col] = src_col
                            col_let = get_column_letter(len(existing_headers))
                            ws.range(f"{col_let}1").value = src_col
                            columns_added += 1

        existing_signatures = set()
        pk_col_idx = cls._find_primary_key_col(existing_headers)
        pk_to_row: Dict[str, Tuple[int, Tuple[str, ...]]] = {}
        last_data_row = 1
        for idx_offset, r_vals in enumerate(vals[1:] if len(vals) > 1 else []):
            row_idx = idx_offset + 2
            padded = [r_vals[i] if i < len(r_vals) else None for i in range(len(existing_headers))]
            if not any(v is not None and str(v).strip() != "" for v in padded):
                continue
            last_data_row = row_idx
            sig = tuple(cls._norm_cell(v) for v in padded)
            existing_signatures.add(sig)
            if pk_col_idx is not None:
                pk_val = cls._norm_cell(padded[pk_col_idx])
                if pk_val and pk_val not in ("-", "n/a"):
                    pk_to_row[pk_val] = (row_idx, sig)

        new_rows: List[List[Any]] = []
        updated_count = 0
        duplicates_skipped = 0
        for rec in records:
            flat = cls._record_to_flat_dict(rec)
            row_vals: List[Any] = []
            for h in existing_headers:
                src_key = effective_mapping.get(h) or next((k for k in flat if cls._norm_name(k) == cls._norm_name(h)), None)
                row_vals.append(cls._parse_typed_cell(h, flat.get(src_key, "") if src_key else ""))
            non_meta = [
                row_vals[i]
                for i, h in enumerate(existing_headers)
                if cls._norm_name(h) not in ("source document", "page", "page number", "page reference", "confidence")
            ]
            if not any(v is not None and str(v).strip() != "" for v in non_meta):
                continue
            sig = tuple(cls._norm_cell(v) for v in row_vals)
            if duplicate_handling != "append_all" and sig in existing_signatures:
                duplicates_skipped += 1
                continue
            did_update = False
            if duplicate_handling == "update_existing" and pk_col_idx is not None and sig[pk_col_idx] in pk_to_row:
                t_row, old_sig = pk_to_row[sig[pk_col_idx]]
                if sig != old_sig:
                    ws.range(f"A{t_row}").value = row_vals
                    existing_signatures.add(sig)
                    pk_to_row[sig[pk_col_idx]] = (t_row, sig)
                    updated_count += 1
                    did_update = True
                else:
                    duplicates_skipped += 1
                    did_update = True
            if not did_update:
                existing_signatures.add(sig)
                new_rows.append(row_vals)

        inserted_row_numbers: List[int] = []
        if new_rows:
            start_row = last_data_row + 1 if last_data_row >= 2 else 2
            ws.range(f"A{start_row}").value = new_rows
            inserted_row_numbers = list(range(start_row, start_row + len(new_rows)))
            # Apply date / currency formats live on inserted Excel columns
            try:
                end_row = inserted_row_numbers[-1]
                for c_idx, h in enumerate(existing_headers, start=1):
                    col_let = get_column_letter(c_idx)
                    h_low = cls._norm_name(h)
                    if h_low in cls.DATE_COL_HINTS:
                        ws.range(f"{col_let}{start_row}:{col_let}{end_row}").number_format = "yyyy-mm-dd"
                    elif h_low in cls.CURRENCY_COL_HINTS:
                        ws.range(f"{col_let}{start_row}:{col_let}{end_row}").number_format = "#,##0.00"
            except Exception:
                pass

        try:
            ws.autofit("c")
        except Exception:
            pass
        try:
            book.save()
        except Exception as save_exc:
            # Retry once briefly in case OneDrive/Excel COM is momentarily busy
            time.sleep(0.35)
            try:
                book.save()
            except Exception as retry_exc:
                raise PermissionError(
                    f"Open Microsoft Excel workbook '{path.name}' could not be saved ({retry_exc}). "
                    "Ensure the workbook is not read-only or paused in OneDrive."
                ) from save_exc

        # Verify live Excel cell readback across the whole inserted row
        verified = True
        details = f"Updated open Microsoft Excel live: +{len(new_rows)} rows, {updated_count} updated."
        if inserted_row_numbers:
            last_r = inserted_row_numbers[-1]
            last_col = get_column_letter(len(existing_headers))
            readback = ws.range(f"A{last_r}:{last_col}{last_r}").value
            if not readback or not any(v is not None and str(v).strip() != "" for v in (readback if isinstance(readback, list) else [readback])):
                verified = False
                details = "Live Excel readback check failed."

        return {
            "status": "Synchronized" if verified else "Failed",
            "workbook_name": path.name,
            "file_path": str(path),
            "worksheet_name": sheet_name,
            "engine_used": "xlwings_live",
            "live_excel_updated": True,
            "rows_added": len(new_rows),
            "rows_updated": updated_count,
            "duplicates_skipped": duplicates_skipped,
            "columns_added": columns_added,
            "total_rows": (inserted_row_numbers[-1] if inserted_row_numbers else last_data_row),
            "inserted_row_numbers": inserted_row_numbers,
            "mapping_used": effective_mapping,
            "backup_created": "",
            "verified": verified,
            "verification_details": details,
        }

    # ── Shared Styling, Typing & Utilities ───────────────────────────────

    @classmethod
    def _sync_worksheet_table_bounds(
        cls, ws, sheet_name: str, existing_headers: List[str], final_data_end: int, is_xlsx: bool = True, header_row: int = 1
    ) -> None:
        """Keeps worksheet auto_filter, ListObject Table ref, inner table.autoFilter, and tableColumns in strict sync."""
        if not existing_headers:
            return
        last_col_let = get_column_letter(len(existing_headers))
        target_ref = f"A{header_row}:{last_col_let}{max(final_data_end, header_row + 1)}"
        ws.auto_filter.ref = target_ref

        # Build deduplicated unique column names required by Excel ListObject XML schema
        seen_names: Dict[str, int] = {}
        unique_col_names: List[str] = []
        for idx, raw_h in enumerate(existing_headers, start=1):
            base = str(raw_h or f"Column_{idx}").strip() or f"Column_{idx}"
            low = base.lower()
            cnt = seen_names.get(low, 0) + 1
            seen_names[low] = cnt
            unique_col_names.append(base if cnt == 1 else f"{base}_{cnt}")

        if ws.tables:
            ws.auto_filter.ref = None  # Microsoft Excel COM rejects workbooks having both sheet auto_filter and Table.autoFilter
            for tbl in ws.tables.values():
                tbl.ref = target_ref
                tbl.autoFilter = AutoFilter(ref=target_ref)
                tbl.tableColumns = [TableColumn(id=i + 1, name=cname) for i, cname in enumerate(unique_col_names)]
        elif is_xlsx and final_data_end >= header_row + 1:
            try:
                t_name = f"Tbl_{re.sub(r'[^A-Za-z0-9]', '', sheet_name)[:20] or 'Data'}"
                if t_name not in ws.tables:
                    tab = Table(displayName=t_name, ref=target_ref)
                    tab.autoFilter = AutoFilter(ref=target_ref)
                    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
                    tab.tableColumns = [TableColumn(id=i + 1, name=cname) for i, cname in enumerate(unique_col_names)]
                    ws.add_table(tab)
                    ws.auto_filter.ref = None
            except Exception:
                ws.auto_filter.ref = target_ref
        else:
            ws.auto_filter.ref = target_ref

    @classmethod
    def _repair_openpyxl_table_filters(cls, path: Path) -> bool:
        """Repairs any closed workbook where ListObject table.autoFilter or dual sheet auto_filter breaks Excel COM open."""
        if path.suffix.lower() not in (".xlsx", ".xlsm") or not path.exists():
            return False
        keep_vba = path.suffix.lower() == ".xlsm"
        wb = openpyxl.load_workbook(str(path), keep_vba=keep_vba)
        changed = False
        try:
            for ws in wb.worksheets:
                if not ws.tables:
                    continue
                for tbl in ws.tables.values():
                    af_ref = getattr(getattr(tbl, "autoFilter", None), "ref", None)
                    col_cnt = len(tbl.tableColumns or [])
                    hdrs = [
                        str(ws.cell(row=1, column=c).value or f"Col_{c}").strip()
                        for c in range(1, max(ws.max_column, 1) + 1)
                    ]
                    if af_ref != tbl.ref or col_cnt != len(hdrs) or ws.auto_filter.ref is not None:
                        cls._sync_worksheet_table_bounds(ws, ws.title, hdrs, max(ws.max_row, 2), is_xlsx=not keep_vba)
                        changed = True
            if changed:
                cls._atomic_save_openpyxl(wb, path)
                wb = None
                return True
        finally:
            if wb is not None:
                wb.close()
        return False

    @classmethod
    def read_worksheet_snapshot(
        cls,
        file_path_str: str,
        worksheet_name: Optional[str] = None,
        approved_paths: Optional[List[str]] = None,
    ) -> Dict[str, Any]:
        """Reads all headers & non-empty rows cleanly for bidirectional Excel <-> App synchronization."""
        p = resolve_local_workbook_path(file_path_str, explicitly_approved_paths=approved_paths)
        if not p.exists():
            raise FileNotFoundError(f"Workbook not found: {p}")

        headers: List[str] = []
        rows_list: List[Dict[str, Any]] = []
        chosen_sheet = cls.sanitize_sheet_name(worksheet_name) if worksheet_name else None

        used_live = False
        if CAN_USE_XLWINGS_COM:
            with cls._com_context():
                try:
                    open_bk = cls._find_open_xlwings_book(p)
                    if open_bk is not None:
                        sheet_names = [s.name for s in open_bk.sheets]
                        target_name = chosen_sheet if (chosen_sheet and chosen_sheet in sheet_names) else (sheet_names[0] if sheet_names else "Sheet1")
                        ws = open_bk.sheets[target_name]
                        vals = cls._read_xlwings_sheet_matrix(ws)
                        if vals:
                            headers = [str(c).strip() if c is not None else f"Col_{i+1}" for i, c in enumerate(vals[0])]
                            for r_idx, row_vals in enumerate(vals[1:], start=2):
                                padded = [row_vals[i] if i < len(row_vals) else None for i in range(len(headers))]
                                if not any(v is not None and str(v).strip() != "" for v in padded):
                                    continue
                                if any(isinstance(v, str) and v.strip().startswith("=") for v in padded):
                                    continue
                                row_dict = {headers[i]: ("" if padded[i] is None else str(padded[i]).strip()) for i in range(len(headers))}
                                rows_list.append({"row_number": r_idx, "cells": row_dict})
                        chosen_sheet = target_name
                        used_live = True
                except Exception as exc:
                    logger.debug(f"Live snapshot read fallback to openpyxl: {exc}")

        if not used_live:
            wb = openpyxl.load_workbook(str(p), data_only=False, read_only=True)
            try:
                target_name = chosen_sheet if (chosen_sheet and chosen_sheet in wb.sheetnames) else wb.sheetnames[0]
                chosen_sheet = target_name
                ws = wb[target_name]
                for r_idx, row_vals in enumerate(ws.iter_rows(values_only=True), start=1):
                    if r_idx == 1:
                        headers = [str(c).strip() if c is not None else f"Col_{i+1}" for i, c in enumerate(row_vals)]
                        continue
                    if not headers:
                        break
                    padded = [row_vals[i] if i < len(row_vals) else None for i in range(len(headers))]
                    if not any(v is not None and str(v).strip() != "" for v in padded):
                        continue
                    if any(isinstance(v, str) and v.strip().startswith("=") for v in padded):
                        continue
                    row_dict = {headers[i]: ("" if padded[i] is None else str(padded[i]).strip()) for i in range(len(headers))}
                    rows_list.append({"row_number": r_idx, "cells": row_dict})
            finally:
                wb.close()

        pk_col_idx = cls._find_primary_key_col(headers)
        pk_header = headers[pk_col_idx] if pk_col_idx is not None and pk_col_idx < len(headers) else None
        snapshot_map: Dict[str, Dict[str, Any]] = {}
        for entry in rows_list:
            pk_val = (entry["cells"].get(pk_header) if pk_header else None) or f"row_{entry['row_number']}"
            snapshot_map[str(pk_val)] = {
                "row_number": entry["row_number"],
                "cells": entry["cells"],
            }

        return {
            "workbook_name": p.name,
            "file_path": str(p),
            "worksheet_name": chosen_sheet or "Sheet1",
            "headers": headers,
            "primary_key_column": pk_header,
            "rows": rows_list,
            "snapshot": snapshot_map,
            "engine_used": "xlwings_live" if used_live else "openpyxl",
        }

    @classmethod
    def _atomic_save_openpyxl(cls, wb: openpyxl.Workbook, path: Path):
        tmp_path = path.with_name(f".~tmp_{os.getpid()}_{threading.get_ident()}_{path.name}")
        with cls._file_lock(path):
            try:
                wb.save(str(tmp_path))
                wb.close()
                os.replace(str(tmp_path), str(path))
            except PermissionError as pe:
                try:
                    wb.close()
                except Exception:
                    pass
                if tmp_path.exists():
                    tmp_path.unlink(missing_ok=True)
                raise PermissionError(
                    f"Workbook '{path.name}' is locked or read-only ({pe}). Close conflicting processes and retry."
                ) from pe
            except Exception:
                try:
                    wb.close()
                except Exception:
                    pass
                if tmp_path.exists():
                    tmp_path.unlink(missing_ok=True)
                raise

    @classmethod
    def _write_report_metadata_banner_openpyxl(cls, ws, meta: Dict[str, str], span_cols: int) -> int:
        """Writes an executive metadata banner at the top of an academic/report worksheet and returns the 1-based table header row."""
        banner_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
        banner_font = Font(bold=True, color="FFFFFF", size=11)
        key_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
        key_font = Font(bold=True, color="0F172A", size=10)
        val_font = Font(color="0F172A", size=10)

        title_parts = [p for p in (meta.get("Institution"), meta.get("Report Title")) if p]
        title_text = " — ".join(title_parts) if title_parts else "Academic Assessment Report"
        r_idx = 1
        end_span = max(min(span_cols, 8), 4)
        for c_i in range(1, end_span + 1):
            c = ws.cell(row=r_idx, column=c_i)
            c.fill = banner_fill
            c.font = banner_font
            c.border = cls.THIN_BORDER
            if c_i == 1:
                c.value = title_text
                c.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r_idx].height = 24
        r_idx += 1

        meta_order = [k for k in ("Academic Year", "Regulations", "Semester / Dept / Sec", "Class Advisor", "Assessment Report No.", "Assessment Report Period") if meta.get(k)]
        for i in range(0, len(meta_order), 2):
            k1 = meta_order[i]
            c_k1 = ws.cell(row=r_idx, column=1, value=k1)
            c_k1.fill, c_k1.font, c_k1.border = key_fill, key_font, cls.THIN_BORDER
            c_v1 = ws.cell(row=r_idx, column=2, value=meta[k1])
            c_v1.font, c_v1.border = val_font, cls.THIN_BORDER
            if i + 1 < len(meta_order):
                k2 = meta_order[i + 1]
                c_k2 = ws.cell(row=r_idx, column=3, value=k2)
                c_k2.fill, c_k2.font, c_k2.border = key_fill, key_font, cls.THIN_BORDER
                c_v2 = ws.cell(row=r_idx, column=4, value=meta[k2])
                c_v2.font, c_v2.border = val_font, cls.THIN_BORDER
            ws.row_dimensions[r_idx].height = 20
            r_idx += 1

        return r_idx + 1  # Leave 1 clean visual separator row before Table Headers

    @classmethod
    def _write_styled_headers_openpyxl(cls, ws, headers: List[str], header_row: int = 1):
        for c_idx, h in enumerate(headers, start=1):
            c = ws.cell(row=header_row, column=c_idx, value=h)
            cls._style_single_header(c)
        ws.row_dimensions[header_row].height = 26

    @classmethod
    def _style_single_header(cls, cell):
        cell.fill = cls.HEADER_FILL
        cell.font = cls.HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cls.THIN_BORDER

    @staticmethod
    def _style_headers_xlwings(ws, num_cols: int):
        try:
            rng = ws.range((1, 1), (1, max(num_cols, 1)))
            rng.color = (30, 58, 95)
            rng.api.Font.Color = 0xFFFFFF
            rng.api.Font.Bold = True
        except Exception:
            pass

    @classmethod
    def _write_row_openpyxl(cls, ws, row_idx: int, headers: List[str], vals: List[Any], rec_meta: Dict[str, Any]):
        is_uncertain = rec_meta.get("validation_status") == "needs_review"
        max_lines = 1
        for c_idx, (h, val) in enumerate(zip(headers, vals), start=1):
            cell = ws.cell(row=row_idx, column=c_idx, value=val)
            cell.border = cls.THIN_BORDER
            if is_uncertain:
                cell.fill = cls.REVIEW_FILL
            elif row_idx % 2 == 0:
                cell.fill = cls.ALT_FILL

            h_low = cls._norm_name(h)
            is_pct_col = ("atten" in h_low or "(%)" in h_low or "pass %" in h_low or "percentage" in h_low)
            if isinstance(val, date):
                cell.number_format = "YYYY-MM-DD"
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif isinstance(val, (int, float)):
                if is_pct_col and 0.0 <= float(val) <= 1.0:
                    cell.number_format = "0%"
                elif h_low in cls.CURRENCY_COL_HINTS:
                    cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                s_val = str(val or "")
                max_lines = max(max_lines, min(4, (len(s_val) // 42) + 1))
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[row_idx].height = max(21, min(64, max_lines * 16 + 5))

    @classmethod
    def _append_totals_row_openpyxl(cls, ws, headers: List[str], final_data_end: int, new_rows: List[Tuple[Dict[str, Any], List[Any]]], start_row: int = 2):
        num_cols = []
        sample_vals = new_rows[0][1] if new_rows else []
        for c_idx, h in enumerate(headers, start=1):
            hl = cls._norm_name(h)
            if any(tok in hl for tok in ("id", "code", "number", "head", "aspect", "confidence", "zip", "phone", "atten", "mark", "register", "sno", "pass %", "percentage")):
                continue
            if hl in cls.CURRENCY_COL_HINTS or any(k in hl for k in ("qty", "quantity", "amount", "total", "price", "cost", "debit", "credit", "tax", "value")):
                if any(isinstance(r[1][c_idx - 1], (int, float)) for r in new_rows if c_idx - 1 < len(r[1])):
                    num_cols.append((c_idx, hl))
        if not num_cols:
            return
        tot_r = final_data_end + 1
        tot_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
        tot_font = Font(bold=True, color="0F172A", size=10)
        for c_idx in range(1, len(headers) + 1):
            c = ws.cell(row=tot_r, column=c_idx)
            c.fill = tot_fill
            c.font = tot_font
            c.border = cls.THIN_BORDER
            if c_idx == 1:
                c.value = "Total"
                c.alignment = Alignment(horizontal="left", vertical="center")
        for c_idx, hl in num_cols:
            col_let = get_column_letter(c_idx)
            c = ws.cell(row=tot_r, column=c_idx, value=f"=IFERROR(SUBTOTAL(109,{col_let}{start_row}:{col_let}{final_data_end}),0)")
            if hl in cls.CURRENCY_COL_HINTS:
                c.number_format = "#,##0.00"
            c.alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[tot_r].height = 22

    @classmethod
    def _apply_status_conditional_formatting(cls, ws, headers: List[str], end_row: int, start_row: int = 2):
        warn_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
        ok_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
        low_atten_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
        low_atten_font = Font(bold=True, color="991B1B")
        for c_idx, h in enumerate(headers, start=1):
            hl = cls._norm_name(h)
            col_let = get_column_letter(c_idx)
            rng = f"{col_let}{start_row}:{col_let}{end_row}"
            if "status" in hl or "verification" in hl or "approval" in hl:
                try:
                    ws.conditional_formatting.add(
                        rng, CellIsRule(operator="equal", formula=['"REVIEW_REQUIRED"'], fill=warn_fill)
                    )
                    ws.conditional_formatting.add(
                        rng, CellIsRule(operator="equal", formula=['"NEEDS_REVIEW"'], fill=warn_fill)
                    )
                    ws.conditional_formatting.add(
                        rng, CellIsRule(operator="equal", formula=['"VERIFIED"'], fill=ok_fill)
                    )
                    ws.conditional_formatting.add(
                        rng, CellIsRule(operator="equal", formula=['"APPROVED"'], fill=ok_fill)
                    )
                except Exception:
                    pass
            elif "atten" in hl or "pass %" in hl or "percentage" in hl:
                try:
                    ws.conditional_formatting.add(
                        rng, CellIsRule(operator="lessThan", formula=["0.75"], fill=low_atten_fill, font=low_atten_font)
                    )
                    ws.conditional_formatting.add(
                        rng, CellIsRule(operator="between", formula=["0.75", "0.8499"], fill=warn_fill)
                    )
                    ws.conditional_formatting.add(
                        rng, CellIsRule(operator="greaterThanOrEqual", formula=["0.85"], fill=ok_fill)
                    )
                except Exception:
                    pass

    @staticmethod
    def _shift_summary_formulas(ws, row_idx: int, new_end: int):
        for col in range(1, ws.max_column + 1):
            c = ws.cell(row=row_idx, column=col)
            if isinstance(c.value, str) and c.value.strip().startswith("="):
                col_let = get_column_letter(col)
                c.value = re.sub(
                    rf"({col_let}\d+):({col_let})(\d+)",
                    lambda m: f"{m.group(1)}:{m.group(2)}{new_end}",
                    c.value,
                    flags=re.IGNORECASE,
                )

    @staticmethod
    def _autofit_columns(ws):
        for col in ws.columns:
            max_len = 10
            col_let = get_column_letter(col[0].column)
            for cell in col:
                if cell.value is not None:
                    max_len = max(max_len, min(len(str(cell.value)) + 4, 48))
            ws.column_dimensions[col_let].width = max_len

    @staticmethod
    def sanitize_sheet_name(name: str) -> str:
        cleaned = re.sub(r"[\[\]\*\?:/\\]", "_", str(name or "Extracted_Data")).strip()
        return (cleaned[:31] or "Extracted_Data")

    @classmethod
    def make_document_worksheet_name(cls, doc_filename: str, doc_id: int) -> str:
        stem = re.sub(r"[^A-Za-z0-9_\- ]+", "_", Path(doc_filename).stem).strip()[:20]
        return cls.sanitize_sheet_name(f"{stem}_Doc{doc_id}")

    @classmethod
    def make_document_workbook_name(cls, doc_filename: str, doc_id: int) -> str:
        stem = re.sub(r'[\\/:*?"<>|]+', "_", Path(doc_filename).stem)
        stem = re.sub(r"[^A-Za-z0-9_\-]+", "_", stem).strip("_ .")[:42] or "Document"
        return f"{stem}_Doc{doc_id}.xlsx"

    @staticmethod
    def _norm_name(name: str) -> str:
        return re.sub(r"\s+", " ", str(name or "").replace("_", " ").replace("-", " ")).strip().lower()

    @staticmethod
    def _norm_cell(val: Any) -> str:
        if isinstance(val, datetime):
            return val.date().isoformat()
        if isinstance(val, date):
            return val.isoformat()
        s = str(val if val is not None else "").strip()
        if not s:
            return ""
        num_probe = s.replace(",", "").strip("$€£₹ ")
        if re.fullmatch(r"-?\d+(?:\.\d+)?", num_probe):
            try:
                return f"{float(num_probe):.4f}"
            except ValueError:
                pass
        return re.sub(r"\s+", " ", s.lower())

    @classmethod
    def _parse_typed_cell(cls, header: str, raw_val: Any) -> Any:
        if raw_val is None or raw_val == "":
            return ""
        if isinstance(raw_val, (int, float, date, datetime)):
            return raw_val
        s = str(raw_val).strip()
        if not s:
            return ""

        h_low = cls._norm_name(header)
        # Preserve long/leading-zero numeric identifiers as strings so Excel doesn't render 7.14E+11 or strip leading zeros
        if any(
            tok in h_low
            for tok in (
                "register", "roll no", "account", "reference", "phone", "invoice number",
                "order id", "order no", "patient id", "employee id", "policy", "zip",
                "postal", "tracking", "hsn", "sku", "serial", "ssn", "gst", "pan",
            )
        ):
            return s
        if len(s) >= 2 and s[0] == "0" and s.isdigit():
            return s
        if s.isdigit() and len(s) >= 10:
            return s

        m_pct = re.fullmatch(r"([+-]?\d+(?:\.\d+)?)\s*%", s)
        if m_pct:
            try:
                return round(float(m_pct.group(1)) / 100.0, 4)
            except ValueError:
                pass

        if h_low in cls.DATE_COL_HINTS:
            for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y", "%Y/%m/%d", "%d %b %Y"):
                try:
                    return datetime.strptime(s, fmt).date()
                except ValueError:
                    continue

        cleaned = s.replace(",", "").strip("$€£₹ ")
        if re.fullmatch(r"-?\d+(?:\.\d+)?", cleaned):
            try:
                f = float(cleaned)
                return int(f) if f.is_integer() and "." not in s else round(f, 4)
            except ValueError:
                pass
        return s

    @classmethod
    def _similarity(cls, a: str, b: str) -> float:
        na, nb = cls._norm_name(a), cls._norm_name(b)
        if not na or not nb:
            return 0.0
        if na == nb:
            return 1.0
        for grp in cls.SYNONYM_GROUPS:
            if na in grp and nb in grp:
                return 0.94
        seq = SequenceMatcher(None, na, nb).ratio()
        ta, tb = set(na.split()), set(nb.split())
        jac = len(ta & tb) / max(len(ta | tb), 1)
        return max(seq, jac)

    _INTERNAL_META_KEYS = {
        "raw_ocr_text", "raw_text", "temp_path", "file_path", "local_path",
        "ocr_raw", "bounding_box", "bbox", "raw_json", "session_id", "content_hash",
    }

    @classmethod
    def _sanitize_export_val(cls, val: Any, key_name: str = "") -> Any:
        if val is None or isinstance(val, (int, float, date, datetime)):
            return val
        s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", str(val))
        s = " ".join(s.split()).strip()
        if not s:
            return ""
        # Strip leaked local/server temp file paths down to basename for business-ready Excel
        if re.match(r"^(?:[A-Za-z]:\\|/(?:var|tmp|app|home|Users)/)", s) and len(s) < 512:
            s = Path(s).name
        is_num = bool(re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s.replace(",", "").strip("$€£₹ ")))
        if not is_num and s and s[0] in ("=", "+", "-", "@"):
            s = re.sub(r"^[=+\-@]+\s*", "", s).strip() or "-"
        return s[:32000]

    @classmethod
    def _record_to_flat_dict(cls, rec: Dict[str, Any]) -> Dict[str, Any]:
        flat: Dict[str, Any] = {}
        struct = rec.get("structured_row")
        if isinstance(struct, dict) and struct:
            for k, v in struct.items():
                k_str = str(k).strip()
                if not k_str or k_str.startswith("_") or cls._norm_name(k_str).replace(" ", "_") in cls._INTERNAL_META_KEYS:
                    continue
                if v is not None:
                    flat[k_str] = cls._sanitize_export_val(v, k_str)
            return flat

        flat["Category"] = cls._sanitize_export_val(rec.get("category", "General"))
        flat["Field Name"] = cls._sanitize_export_val(rec.get("field_name", ""))
        flat["Extracted Value"] = cls._sanitize_export_val(rec.get("value", ""))
        if rec.get("unit"):
            flat["Unit"] = cls._sanitize_export_val(rec.get("unit"))
        if rec.get("page_number") is not None:
            flat["Page"] = f"Page {rec['page_number']}"
        if rec.get("confidence") is not None:
            flat["Confidence"] = f"{round(float(rec['confidence']) * 100)}%"
        return flat

    @classmethod
    def _collect_source_fields(cls, records: List[Dict[str, Any]]) -> List[str]:
        fields: List[str] = []
        seen = set()
        for rec in records:
            for k in cls._record_to_flat_dict(rec).keys():
                if k not in seen:
                    seen.add(k)
                    fields.append(k)
        return fields

    @classmethod
    def _preview_rows(
        cls, records: List[Dict[str, Any]], headers: List[str], mapping: Dict[str, str], limit: int = 8
    ) -> List[Dict[str, Any]]:
        preview = []
        for rec in records[:limit]:
            flat = cls._record_to_flat_dict(rec)
            row_obj = {}
            for h in headers:
                src = mapping.get(h)
                val = cls._parse_typed_cell(h, flat.get(src, "")) if src else ""
                row_obj[h] = val.isoformat() if isinstance(val, (date, datetime)) else val
            preview.append(row_obj)
        return preview

    @classmethod
    def _find_primary_key_col(cls, headers: List[str]) -> Optional[int]:
        for idx, h in enumerate(headers):
            if cls._norm_name(h) in cls.PRIMARY_KEY_CANDIDATES:
                return idx
        # Domain-agnostic identifier fallback (e.g. Unit ID, Order ID, Asset Code, Part SKU)
        meta_excluded = {"source document", "page number", "page reference", "document id", "page"}
        for idx, h in enumerate(headers):
            nh = cls._norm_name(h)
            if not nh or nh in meta_excluded:
                continue
            if nh.endswith((" id", " code", " sku", " key", " no", " number")):
                return idx
        return None

    @classmethod
    def _infer_column_types(cls, headers: List[str], rows: List[List[str]]) -> Dict[str, str]:
        types: Dict[str, str] = {}
        for idx, h in enumerate(headers):
            h_low = cls._norm_name(h)
            if h_low in cls.DATE_COL_HINTS:
                types[h] = "Date"
                continue
            if h_low in cls.CURRENCY_COL_HINTS:
                types[h] = "Currency"
                continue
            col_vals = [str(r[idx]).strip() for r in rows if idx < len(r) and str(r[idx]).strip()]
            if col_vals and all(re.fullmatch(r"-?[\d,]+(?:\.\d+)?", v.strip("$€£₹ ")) for v in col_vals):
                types[h] = "Number"
            else:
                types[h] = "Text"
        return types

    @classmethod
    def export_records_to_xlsx_bytes(
        cls,
        doc_name: str,
        tables: List[Dict[str, Any]],
        records: List[Dict[str, Any]],
        base_xlsx_bytes: Optional[bytes] = None,
    ) -> bytes:
        """Generates an in-memory styled .xlsx workbook (optionally appending onto a formatted BOQ base workbook)."""
        import io

        if base_xlsx_bytes:
            wb = openpyxl.load_workbook(io.BytesIO(base_xlsx_bytes))
            used_names = {s.lower() for s in wb.sheetnames}
            append_only = True
        else:
            wb = openpyxl.Workbook()
            used_names = set()
            append_only = False

        has_ws_buckets = any(
            isinstance(r.get("structured_row"), dict) and str(r["structured_row"].get("_worksheet") or "").strip()
            for r in (records or [])
        )

        if has_ws_buckets:
            buckets: Dict[str, List[Dict[str, Any]]] = {}
            for r in records:
                sr = r.get("structured_row") if isinstance(r.get("structured_row"), dict) else {}
                ws_hint = str(sr.get("_worksheet") or "Extracted_Data").strip()
                sname = cls.sanitize_sheet_name(ws_hint)
                buckets.setdefault(sname, []).append(r)

            first_ws = wb.active
            for idx_b, (b_name, b_recs) in enumerate(buckets.items()):
                target_name = b_name
                sfx = 1
                while target_name.lower() in used_names:
                    target_name = cls.sanitize_sheet_name(f"{b_name[:26]}_{sfx}")
                    sfx += 1
                used_names.add(target_name.lower())

                cur_ws = first_ws if (idx_b == 0 and not append_only) else wb.create_sheet(title=target_name)
                cur_ws.title = target_name
                cur_ws.views.sheetView[0].showGridLines = True
                headers_b = cls._collect_source_fields(b_recs)
                cls._write_styled_headers_openpyxl(cur_ws, headers_b)
                for r_idx, rec in enumerate(b_recs, start=2):
                    flat = cls._record_to_flat_dict(rec)
                    vals = [cls._parse_typed_cell(h, flat.get(h, "")) for h in headers_b]
                    cls._write_row_openpyxl(cur_ws, r_idx, headers_b, vals, rec)
                cur_ws.freeze_panes = "A2"
                if headers_b:
                    cur_ws.auto_filter.ref = f"A1:{get_column_letter(len(headers_b))}{max(1, len(b_recs) + 1)}"
                cls._autofit_columns(cur_ws)
        else:
            if append_only:
                target_name = "Extracted_Data"
                sfx = 1
                while target_name.lower() in used_names:
                    target_name = cls.sanitize_sheet_name(f"Extracted_Data_{sfx}")
                    sfx += 1
                ws = wb.create_sheet(title=target_name)
            else:
                ws = wb.active
                ws.title = "Extracted_Data"
            ws.views.sheetView[0].showGridLines = True

            source_headers = cls._collect_source_fields(records) if records else ["Field Name", "Extracted Value", "Page", "Source Document"]
            cls._write_styled_headers_openpyxl(ws, source_headers)
            for idx, rec in enumerate(records, start=2):
                flat = cls._record_to_flat_dict(rec)
                vals = [cls._parse_typed_cell(h, flat.get(h, "")) for h in source_headers]
                cls._write_row_openpyxl(ws, idx, source_headers, vals, rec)
            ws.freeze_panes = "A2"
            if source_headers:
                ws.auto_filter.ref = f"A1:{get_column_letter(len(source_headers))}{max(1, len(records) + 1)}"
            cls._autofit_columns(ws)
            used_names.add(ws.title.lower())
        for t_idx, tbl in enumerate(tables or [], start=1):
            headers = [str(h) for h in (tbl.get("headers") or []) if str(h).strip()]
            rows = tbl.get("rows") or []
            if not headers and not rows:
                continue
            if not headers and rows:
                headers = [f"Col_{i + 1}" for i in range(len(rows[0]))]
            base_name = cls.sanitize_sheet_name(f"Table_{t_idx}_p{tbl.get('page_number', 1)}")
            sname = base_name
            suffix = 1
            while sname.lower() in used_names:
                sname = cls.sanitize_sheet_name(f"{base_name[:26]}_{suffix}")
                suffix += 1
            used_names.add(sname.lower())
            tws = wb.create_sheet(title=sname)
            tws.views.sheetView[0].showGridLines = True
            cls._write_styled_headers_openpyxl(tws, headers)
            for r_off, row_vals in enumerate(rows, start=2):
                padded = [
                    cls._parse_typed_cell(headers[c_i], row_vals[c_i] if c_i < len(row_vals) else "")
                    for c_i in range(len(headers))
                ]
                cls._write_row_openpyxl(tws, r_off, headers, padded, {"validation_status": "valid"})
            tws.freeze_panes = "A2"
            if headers:
                tws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, len(rows) + 1)}"
            cls._autofit_columns(tws)

        buf = io.BytesIO()
        wb.save(buf)
        wb.close()
        return buf.getvalue()

    @classmethod
    def export_records_to_csv_bytes(
        cls,
        records: List[Dict[str, Any]],
        headers: Optional[List[str]] = None,
    ) -> bytes:
        """Generates a UTF-8 with BOM CSV file from extracted records cleanly preserving special characters."""
        import csv
        import io

        source_headers = headers or (cls._collect_source_fields(records) if records else ["Field Name", "Extracted Value", "Page", "Source Document"])
        buf = io.StringIO()
        writer = csv.writer(buf, quoting=csv.QUOTE_MINIMAL)
        writer.writerow(source_headers)
        for rec in records:
            flat = cls._record_to_flat_dict(rec)
            row = []
            for h in source_headers:
                val = flat.get(h, "")
                if isinstance(val, (date, datetime)):
                    val = val.isoformat()
                row.append("" if val is None else str(val))
            writer.writerow(row)
        return buf.getvalue().encode("utf-8-sig")

    @classmethod
    def read_worksheet_grid(
        cls,
        file_path_str: str,
        worksheet_name: Optional[str] = None,
        limit: int = 500,
        approved_paths: Optional[List[str]] = None,
    ) -> Dict[str, Any]:
        """Reads worksheet headers and rows (live Excel COM if open, otherwise openpyxl) for grid preview & CSV export."""
        p = resolve_local_workbook_path(file_path_str, explicitly_approved_paths=approved_paths)
        if not p.exists():
            raise FileNotFoundError(f"Workbook not found: {p}")

        max_rows = max(1, min(int(limit or 500), 5000))
        if CAN_USE_XLWINGS_COM:
            with cls._com_context():
                try:
                    open_bk = cls._find_open_xlwings_book(p)
                    if open_bk is not None:
                        sheet_names = [s.name for s in open_bk.sheets]
                        chosen = worksheet_name if worksheet_name in sheet_names else (sheet_names[0] if sheet_names else "Sheet1")
                        ws = open_bk.sheets[chosen]
                        vals = cls._read_xlwings_sheet_matrix(ws)
                        headers = [str(c).strip() if c is not None else f"Col_{i + 1}" for i, c in enumerate(vals[0])] if vals else []
                        rows_out = []
                        non_empty_total = 0
                        for r in vals[1:]:
                            if any(c is not None and str(c).strip() != "" for c in r):
                                non_empty_total += 1
                                if len(rows_out) < max_rows:
                                    rows_out.append(["" if c is None else str(c) for c in r[:len(headers) or len(r)]])
                        return {
                            "workbook_name": p.name,
                            "file_path": str(p),
                            "sheet_names": sheet_names,
                            "active_sheet": chosen,
                            "headers": headers,
                            "rows": rows_out,
                            "total_rows": non_empty_total,
                            "is_open_in_excel": True,
                        }
                except Exception as exc:
                    logger.debug(f"Live grid read fallback to openpyxl: {exc}")

        wb = openpyxl.load_workbook(str(p), read_only=True, data_only=True)
        try:
            sheet_names = list(wb.sheetnames)
            chosen = worksheet_name if worksheet_name in sheet_names else (sheet_names[0] if sheet_names else "Sheet1")
            ws = wb[chosen]
            headers: List[str] = []
            rows_out: List[List[str]] = []
            row_indices_1based: List[int] = []
            total_data = 0
            all_raw = list(ws.iter_rows(values_only=True))
            header_idx = 0
            if all_raw:
                r0_non = sum(1 for c in all_raw[0] if c is not None and str(c).strip())
                if r0_non <= 6 and len(all_raw) > 2:
                    best_non = r0_non
                    for probe_i in range(1, min(10, len(all_raw))):
                        pr = all_raw[probe_i]
                        pr_non = sum(1 for c in pr if c is not None and str(c).strip())
                        v0 = str(pr[0] if pr and pr[0] is not None else "").strip().lower()
                        if v0 in ("s.no.", "s.no", "sno", "sl.no."):
                            header_idx = probe_i
                            break
                        if pr_non > best_non and pr_non >= 6:
                            best_non = pr_non
                            header_idx = probe_i
                raw_hdr_row = all_raw[header_idx]
                last_col_h = len(raw_hdr_row)
                while last_col_h > 0 and (raw_hdr_row[last_col_h - 1] is None or not str(raw_hdr_row[last_col_h - 1]).strip()):
                    last_col_h -= 1
                headers = [
                    str(c).strip() if c is not None and str(c).strip() else f"Col_{i + 1}"
                    for i, c in enumerate(raw_hdr_row[:max(last_col_h, 1)])
                ]
                pct_flags = [
                    any(k in h.lower() for k in ("atten", "(%)", "pass %", "percentage"))
                    for h in headers
                ]
                for idx in range(header_idx + 1, len(all_raw)):
                    r = all_raw[idx]
                    if any(c is not None and str(c).strip() != "" for c in r):
                        total_data += 1
                        if len(rows_out) < max_rows:
                            formatted_r = []
                            for c_i in range(len(headers)):
                                cell_v = r[c_i] if c_i < len(r) else None
                                if cell_v is None:
                                    formatted_r.append("")
                                elif pct_flags[c_i] and isinstance(cell_v, (int, float)) and 0.0 <= float(cell_v) <= 1.0:
                                    pv = float(cell_v) * 100.0
                                    formatted_r.append(f"{int(round(pv))}%" if abs(pv - round(pv)) < 1e-4 else f"{round(pv, 1)}%")
                                else:
                                    formatted_r.append(str(cell_v))
                            rows_out.append(formatted_r)
                            row_indices_1based.append(idx + 1)

            # Evaluate cached-empty summary formulas (e.g. SUBTOTAL(109,...)/SUM(...)) so previews show totals before Excel opens the file
            needs_formula_eval = [
                pos for pos, r_vals in enumerate(rows_out)
                if r_vals and str(r_vals[0]).strip().lower() in ("total", "grand total", "subtotal", "summary total")
                and any(not str(c).strip() for c in r_vals[1:])
            ]
            if needs_formula_eval:
                wb_f = openpyxl.load_workbook(str(p), read_only=True, data_only=False)
                try:
                    ws_f = wb_f[chosen]
                    target_rows_map = {row_indices_1based[pos]: pos for pos in needs_formula_eval}
                    for f_idx, f_row in enumerate(ws_f.iter_rows(values_only=True), start=1):
                        if f_idx not in target_rows_map:
                            continue
                        pos = target_rows_map[f_idx]
                        for c_i in range(len(headers)):
                            if str(rows_out[pos][c_i]).strip():
                                continue
                            f_val = f_row[c_i] if c_i < len(f_row) else None
                            if isinstance(f_val, str) and f_val.startswith("=") and ("SUBTOTAL(" in f_val.upper() or "SUM(" in f_val.upper()):
                                col_sum = 0.0
                                has_num = False
                                for prev_pos in range(pos):
                                    raw_num = str(rows_out[prev_pos][c_i] if c_i < len(rows_out[prev_pos]) else "").replace(",", "").strip("$€£₹ ")
                                    try:
                                        if raw_num:
                                            col_sum += float(raw_num)
                                            has_num = True
                                    except ValueError:
                                        pass
                                if has_num:
                                    rows_out[pos][c_i] = str(int(col_sum) if col_sum.is_integer() else round(col_sum, 2))
                finally:
                    wb_f.close()

            return {
                "workbook_name": p.name,
                "file_path": str(p),
                "sheet_names": sheet_names,
                "active_sheet": chosen,
                "headers": headers,
                "rows": rows_out,
                "total_rows": total_data,
                "is_open_in_excel": False,
            }
        finally:
            wb.close()

    @classmethod
    def update_workbook_bytes(
        cls,
        raw_bytes: bytes,
        filename: str,
        worksheet_name: str,
        records_to_insert: List[Dict[str, Any]],
        duplicate_handling: str = "update_existing",
        create_missing_columns: bool = True,
    ) -> Tuple[bytes, Dict[str, Any]]:
        """Updates an arbitrary workbook binary buffer safely in a temp workspace (for Browser File System Access)."""
        import tempfile

        suffix = Path(filename or "workbook.xlsx").suffix.lower()
        if suffix not in (".xlsx", ".xlsm"):
            suffix = ".xlsx"
        tmp_dir = Path(tempfile.mkdtemp(prefix="excelflow_fsapi_"))
        tmp_path = tmp_dir / f"target{suffix}"
        try:
            tmp_path.write_bytes(raw_bytes)
            clean_tab = cls.sanitize_sheet_name(worksheet_name or "Extracted_Data")
            keep_vba = suffix == ".xlsm"
            wb_check = openpyxl.load_workbook(str(tmp_path), keep_vba=keep_vba)
            if clean_tab not in wb_check.sheetnames:
                wb_check.create_sheet(title=clean_tab)
                wb_check.save(str(tmp_path))
            wb_check.close()

            res = cls._update_via_openpyxl_closed(
                path=tmp_path,
                sheet_name=clean_tab,
                records=records_to_insert,
                column_mapping=None,
                duplicate_handling=duplicate_handling,
                create_missing_columns=create_missing_columns,
                force_incompatible_columns=True,
            )
            return tmp_path.read_bytes(), res
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)

    @classmethod
    def read_worksheet_snapshot_bytes(
        cls,
        raw_bytes: bytes,
        filename: str,
        worksheet_name: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Reads headers & row snapshot from an uploaded workbook buffer (for Browser File System Access pull sync)."""
        import tempfile

        suffix = Path(filename or "workbook.xlsx").suffix.lower()
        if suffix not in (".xlsx", ".xlsm"):
            suffix = ".xlsx"
        tmp_dir = Path(tempfile.mkdtemp(prefix="excelflow_snap_"))
        tmp_path = tmp_dir / f"source{suffix}"
        try:
            tmp_path.write_bytes(raw_bytes)
            snap = cls.read_worksheet_snapshot(
                str(tmp_path),
                worksheet_name=worksheet_name,
                approved_paths=[str(tmp_path)],
            )
            snap["workbook_name"] = Path(filename or "workbook.xlsx").name
            return snap
        finally:
            shutil.rmtree(tmp_dir, ignore_errors=True)
