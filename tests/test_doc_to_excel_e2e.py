"""
Comprehensive End-to-End Test Suite for ExcelFlow
(Real PDF & Image Document Intelligence -> Direct Microsoft Excel Automation).

Runnable directly via: python tests/test_doc_to_excel_e2e.py (or pytest).
Tests real file uploads, OCR/PDF/table/signal parsing, column mapping,
closed .xlsx/.xlsm updates, formula/macro preservation, duplicate handling,
operating modes, incompatible-schema guard, path security, lock handling,
session isolation, SQLite persistence across restarts, and live open COM (xlwings).
"""

import io
import json
import os
import sys
import tempfile
import unittest
import zipfile
from datetime import date
from pathlib import Path
from typing import Any, Dict
from unittest.mock import patch

import fitz
import openpyxl
from PIL import Image, ImageDraw
from fastapi.testclient import TestClient

REPO_ROOT = Path(__file__).resolve().parents[1]
BACKEND_DIR = REPO_ROOT / "backend"
if str(BACKEND_DIR) not in sys.path:
    sys.path.insert(0, str(BACKEND_DIR))


def _make_runtime_digital_pdf(
    pdf_path: Path, title: str, headers: list[str], rows: list[list[str]], extra_pages: list[list[list[str]]] = None
):
    """Creates a clean digital PDF with vector-drawn grid lines so pdfplumber + PyMuPDF parse real tables."""
    doc = fitz.open()
    all_page_rows = [rows] + (extra_pages or [])

    for p_idx, p_rows in enumerate(all_page_rows):
        page = doc.new_page(width=612, height=792)
        if p_idx == 0:
            page.insert_text((45, 45), title, fontsize=15, fontname="helv")
        else:
            page.insert_text((45, 45), f"{title} (Continued - Page {p_idx + 1})", fontsize=12, fontname="helv")

        top_y = 75
        row_h = 26
        left_x = 40
        col_w = int(530 / max(len(headers), 1))

        grid_rows = [headers] + p_rows
        for r_i, row_vals in enumerate(grid_rows):
            y0 = top_y + r_i * row_h
            y1 = y0 + row_h
            for c_i, cell_txt in enumerate(row_vals):
                x0 = left_x + c_i * col_w
                x1 = x0 + col_w
                rect = fitz.Rect(x0, y0, x1, y1)
                fill = (0.88, 0.91, 0.96) if r_i == 0 else (1.0, 1.0, 1.0)
                page.draw_rect(rect, color=(0.2, 0.25, 0.35), fill=fill, width=0.8)
                page.insert_text((x0 + 6, y0 + 17), str(cell_txt), fontsize=9.5, fontname="helv")

    doc.save(str(pdf_path))
    doc.close()


def _make_table_image(img_path: Path, title: str, headers: list[str], rows: list[list[str]], fmt: str = "PNG"):
    """Generates a sharp synthetic table image (PNG or JPG) for OCR + OpenCV extraction."""
    width = 960
    row_h = 46
    top_y = 80
    total_rows = 1 + len(rows)
    height = top_y + total_rows * row_h + 60
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)

    draw.text((40, 26), title, fill="black")
    left_x = 40
    col_w = int((width - 80) / max(len(headers), 1))

    for r_i, row_vals in enumerate([headers] + rows):
        y0 = top_y + r_i * row_h
        y1 = y0 + row_h
        bg = (228, 236, 248) if r_i == 0 else (255, 255, 255)
        for c_i, val in enumerate(row_vals):
            x0 = left_x + c_i * col_w
            x1 = x0 + col_w
            draw.rectangle([x0, y0, x1, y1], fill=bg, outline=(35, 45, 65), width=2)
            draw.text((x0 + 10, y0 + 14), str(val), fill="black")

    img.save(str(img_path), format=fmt)


def _make_scanned_image_pdf(pdf_path: Path, image_path: Path):
    """Wraps a raster image into a PDF with ZERO selectable text layer (pure scanned PDF)."""
    doc = fitz.open()
    with Image.open(image_path) as im:
        w, h = im.size
    page = doc.new_page(width=w, height=h)
    page.insert_image(fitz.Rect(0, 0, w, h), filename=str(image_path))
    doc.save(str(pdf_path))
    doc.close()


def _make_minimal_xlsm(xlsm_path: Path, sheet_name: str, headers: list[str], rows: list[list[Any]]):
    """Creates a valid OOXML macro-enabled (.xlsm) package with binary xl/vbaProject.bin."""
    tmp_xlsx = xlsm_path.with_suffix(".tmp_base.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(headers)
    for r in rows:
        ws.append(r)
    wb.save(str(tmp_xlsx))
    wb.close()

    with zipfile.ZipFile(tmp_xlsx, "r") as zin, zipfile.ZipFile(xlsm_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                text = data.decode("utf-8")
                text = text.replace(
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                    "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
                )
                if "vbaProject.bin" not in text:
                    text = text.replace(
                        "</Types>",
                        '<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>',
                    )
                data = text.encode("utf-8")
            elif item.filename == "xl/_rels/workbook.xml.rels":
                text = data.decode("utf-8")
                if "vbaProject" not in text:
                    text = text.replace(
                        "</Relationships>",
                        '<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>',
                    )
                data = text.encode("utf-8")
            zout.writestr(item, data)
        zout.writestr("xl/vbaProject.bin", b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1" + b"\x00" * 504)
    tmp_xlsx.unlink(missing_ok=True)


def _setup_isolated_app(tmp_dir: Path):
    """Rebinds config, database engine, and ChromaDB path to isolated temporary directory per test case."""
    db_file = tmp_dir / "test_excelflow.db"
    upload_dir = tmp_dir / "uploads"
    output_dir = tmp_dir / "outputs"
    chroma_dir = tmp_dir / "chroma_db"
    os.environ["DATABASE_URL"] = f"sqlite+aiosqlite:///{db_file.as_posix()}"
    os.environ["UPLOAD_DIR"] = str(upload_dir)
    os.environ["OUTPUT_DIR"] = str(output_dir)
    os.environ["CHROMA_DIR"] = str(chroma_dir)
    os.environ["DEFAULT_OPERATING_MODE"] = "auto"

    from sqlalchemy.ext.asyncio import create_async_engine, async_sessionmaker, AsyncSession
    from app.core import config, database
    from app.api import routes as api_routes
    from app.services.rag_engine import RagDocumentEngine
    from app import main as app_main

    RagDocumentEngine._clients.clear()
    config.get_settings.cache_clear()
    new_settings = config.get_settings()
    database.settings = new_settings
    database.engine = create_async_engine(
        new_settings.database_url,
        echo=False,
        future=True,
        connect_args={"check_same_thread": False, "timeout": 30},
    )
    database.attach_sqlite_pragmas(database.engine)
    database.async_session_factory = async_sessionmaker(database.engine, class_=AsyncSession, expire_on_commit=False)

    api_routes.settings = new_settings
    api_routes.async_session_factory = database.async_session_factory
    app_main.settings = new_settings
    return app_main.app


def _upload_and_wait_sync(client: TestClient, file_path: Path, headers: Dict[str, str], params: Dict[str, Any] = None) -> Dict[str, Any]:
    mime_map = {".pdf": "application/pdf", ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg"}
    mime = mime_map.get(file_path.suffix.lower(), "application/octet-stream")
    with open(file_path, "rb") as fh:
        resp = client.post(
            "/api/upload",
            files={"files": (file_path.name, fh, mime)},
            params=params or {"auto_process": True},
            headers=headers,
        )
    assert resp.status_code == 200, resp.text
    docs = resp.json()
    assert len(docs) == 1
    doc_id = docs[0]["id"]

    # Poll until processing completes (background task race condition fix)
    import time as _time
    deadline = _time.monotonic() + 60
    while _time.monotonic() < deadline:
        det = client.get(f"/api/documents/{doc_id}", headers=headers)
        assert det.status_code == 200, det.text
        data = det.json()
        if data.get("status") in ("completed", "failed", "cancelled"):
            return data
        _time.sleep(0.5)
    # Return whatever we have after timeout
    return data


class ExcelFlowE2ETests(unittest.TestCase):
    def setUp(self):
        self._tmp_ctx = tempfile.TemporaryDirectory(prefix="excelflow_e2e_")
        self.tmp_path = Path(self._tmp_ctx.name)
        self.app = _setup_isolated_app(self.tmp_path)

    def tearDown(self):
        # Dispose async SQLAlchemy engine & ChromaDB client handles before cleanup
        try:
            from app.services.rag_engine import RagDocumentEngine
            RagDocumentEngine._clients.clear()
        except Exception:
            pass
        try:
            import asyncio
            from app.core import database
            loop = asyncio.new_event_loop()
            loop.run_until_complete(database.engine.dispose())
            loop.close()
        except Exception:
            pass
        try:
            self._tmp_ctx.cleanup()
        except (PermissionError, OSError):
            pass  # Suppress residual file-lock errors on Windows

    def test_01_unseen_digital_pdf_and_multipage_excel_sync(self):
        headers = {"X-Workspace-Session": "sess-digital-01"}
        wb_path = self.tmp_path / "Equipment_Ledger.xlsx"
        unseen_pdf = self.tmp_path / "unseen_equipment_schedule.pdf"
        _make_runtime_digital_pdf(
            unseen_pdf,
            title="Substation Equipment Schedule 2026",
            headers=["Equipment ID", "Description", "Location", "Quantity", "Unit Price", "Date"],
            rows=[
                ["EQ-101", "Relay Rack Alpha", "Bay North", "2", "1,250.50", "2026-04-10"],
                ["EQ-102", "DC Power Unit", "Bay South", "4", "$450.00", "2026-04-11"],
            ],
            extra_pages=[
                [
                    ["EQ-103", "Optical Coupler", "Tunnel West", "10", "85.25", "2026-04-12"],
                    ["EQ-104", "Surge Arrester", "Bay East", "6", "120.00", "2026-04-12"],
                ]
            ],
        )

        with TestClient(self.app) as client:
            env_r = client.get("/api/excel/environment", headers=headers)
            self.assertEqual(env_r.status_code, 200)
            self.assertTrue(env_r.json()["openpyxl_available"])

            c_r = client.post(
                "/api/excel/create-workbook",
                json={"file_path": str(wb_path), "worksheet_name": "Equipment", "operating_mode": "auto"},
                headers=headers,
            )
            self.assertEqual(c_r.status_code, 200, c_r.text)
            self.assertTrue(wb_path.exists())

            det = _upload_and_wait_sync(client, unseen_pdf, headers, {"auto_process": True, "operating_mode": "auto"})
            self.assertEqual(det["status"], "completed")
            self.assertEqual(det["page_count"], 2)
            self.assertEqual(det["sync_status"], "synchronized")
            self.assertGreaterEqual(det["extracted_records_count"], 4)

            sj = client.get(f"/api/documents/{det['id']}/structured-json", headers=headers)
            self.assertEqual(sj.status_code, 200)
            sj_data = sj.json()
            total_rows = sum(len(t.get("rows", [])) for t in sj_data.get("tables", []))
            self.assertGreaterEqual(total_rows, 4)

            wb = openpyxl.load_workbook(str(wb_path), data_only=False)
            try:
                ws = wb["Equipment"]
                hdrs = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
                self.assertIn("Equipment ID", hdrs)
                self.assertIn("Quantity", hdrs)
                self.assertIn("Unit Price", hdrs)
                self.assertEqual(ws.freeze_panes, "A2")
                self.assertGreaterEqual(len(ws.tables), 1)
                first_tbl = next(iter(ws.tables.values()))
                self.assertIsNotNone(ws.auto_filter.ref or getattr(first_tbl, "autoFilter", None))

                all_rows = [
                    [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
                    for r in range(2, ws.max_row + 1)
                ]
                eq_idx = hdrs.index("Equipment ID")
                price_idx = hdrs.index("Unit Price")
                date_idx = hdrs.index("Date")
                eq_ids = {str(r[eq_idx]) for r in all_rows}
                self.assertTrue({"EQ-101", "EQ-102", "EQ-103", "EQ-104"}.issubset(eq_ids))

                row_101 = next(r for r in all_rows if r[eq_idx] == "EQ-101")
                self.assertIsInstance(row_101[price_idx], (int, float))
                self.assertAlmostEqual(float(row_101[price_idx]), 1250.50, places=2)
                self.assertIsInstance(row_101[date_idx], date)
            finally:
                wb.close()

            # Mode 2: Separate worksheet per document
            s_upd = client.put("/api/settings", json={"separate_worksheet_per_doc": True}, headers=headers)
            self.assertEqual(s_upd.status_code, 200)
            det2 = _upload_and_wait_sync(client, unseen_pdf, headers, {"auto_process": True, "operating_mode": "auto"})
            self.assertEqual(det2["sync_status"], "synchronized")
            wb2 = openpyxl.load_workbook(str(wb_path), read_only=True)
            try:
                self.assertGreaterEqual(len(wb2.sheetnames), 2)
            finally:
                wb2.close()

    def test_02_bank_statement_synonym_mapping_formulas_duplicates_and_updates(self):
        headers = {"X-Workspace-Session": "sess-bank-02"}
        bank_pdf = self.tmp_path / "runtime_bank_statement.pdf"
        _make_runtime_digital_pdf(
            bank_pdf,
            title="Monthly Business Bank Account Statement",
            headers=["Posting Date", "Reference Number", "Description", "Debit", "Credit"],
            rows=[
                ["2026-04-02", "TXN-8801", "Wire Supply", "250.50", "0.00"],
                ["2026-04-03", "TXN-8802", "Client Receipt", "0.00", "1200.00"],
                ["2026-04-04", "TXN-8803", "Cloud Hosting", "145.00", "0.00"],
                ["2026-04-05", "TXN-8804", "Freight Fee", "60.25", "0.00"],
            ],
        )
        self.assertTrue(bank_pdf.exists())

        wb_path = self.tmp_path / "Bank_Master.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Transactions"
        ws.append(["Date", "Transaction ID", "Details", "Debit Amount", "Credit Amount"])
        ws.append([date(2026, 1, 1), "TXN-SEED-001", "Opening Seed", 100.00, 0.00])
        ws.append(["Total", "", "", "=SUM(D2:D2)", "=SUM(E2:E2)"])
        wb.save(str(wb_path))
        wb.close()

        with TestClient(self.app) as client:
            conn = client.post(
                "/api/excel/connect",
                json={
                    "file_path": str(wb_path),
                    "worksheet_name": "Transactions",
                    "operating_mode": "auto",
                    "duplicate_handling": "skip",
                    "create_missing_columns": False,
                },
                headers=headers,
            )
            self.assertEqual(conn.status_code, 200, conn.text)

            det = _upload_and_wait_sync(client, bank_pdf, headers, {"auto_process": True, "operating_mode": "auto"})
            self.assertEqual(det["status"], "completed")
            self.assertEqual(det["sync_status"], "synchronized")

            wb_chk = openpyxl.load_workbook(str(wb_path), data_only=False)
            try:
                ws_chk = wb_chk["Transactions"]
                last_r = ws_chk.max_row
                self.assertGreater(last_r, 3)
                self.assertEqual(ws_chk.cell(row=last_r, column=1).value, "Total")
                sum_formula_d = str(ws_chk.cell(row=last_r, column=4).value)
                self.assertTrue(sum_formula_d.upper().startswith("=SUM(D2:D"))
                self.assertIn(str(last_r - 1), sum_formula_d)
                self.assertEqual(ws_chk.cell(row=2, column=2).value, "TXN-SEED-001")
            finally:
                wb_chk.close()

            row_count_after_first = last_r

            # Re-sync with duplicate_handling="skip" -> 0 added
            dup_r = client.post(
                "/api/excel/update",
                json={"document_id": det["id"], "duplicate_handling": "skip", "create_missing_columns": False},
                headers=headers,
            )
            self.assertEqual(dup_r.status_code, 200, dup_r.text)
            self.assertEqual(dup_r.json()["rows_added"], 0)
            self.assertGreaterEqual(dup_r.json()["duplicates_skipped"], 1)

            wb_dup = openpyxl.load_workbook(str(wb_path), read_only=True)
            try:
                self.assertEqual(wb_dup["Transactions"].max_row, row_count_after_first)
            finally:
                wb_dup.close()

            # Edit structured record -> update_existing updates in place
            recs = client.get(f"/api/documents/{det['id']}/extracted-data", headers=headers).json()
            target_rec = next((r for r in recs if r.get("structured_json")), None)
            self.assertIsNotNone(target_rec)
            srow = json.loads(target_rec["structured_json"])
            for k in list(srow.keys()):
                if "desc" in k.lower() or "detail" in k.lower():
                    srow[k] = "UPDATED WIRE DESCRIPTION"
            upd_rec = client.put(
                f"/api/documents/{det['id']}/extracted-data/{target_rec['id']}",
                json={"structured_json": json.dumps(srow), "validation_status": "approved", "is_approved": True},
                headers=headers,
            )
            self.assertEqual(upd_rec.status_code, 200)

            upd_r = client.post(
                "/api/excel/update",
                json={"document_id": det["id"], "duplicate_handling": "update_existing", "create_missing_columns": False},
                headers=headers,
            )
            self.assertEqual(upd_r.status_code, 200, upd_r.text)
            self.assertGreaterEqual(upd_r.json()["rows_updated"], 1)

            # append_all appends unconditionally
            app_r = client.post(
                "/api/excel/update",
                json={"document_id": det["id"], "duplicate_handling": "append_all", "create_missing_columns": False},
                headers=headers,
            )
            self.assertEqual(app_r.status_code, 200, app_r.text)
            self.assertGreaterEqual(app_r.json()["rows_added"], 1)

    def test_03_scanned_pdf_png_jpg_and_railway_signalling(self):
        headers = {"X-Workspace-Session": "sess-vision-03"}
        wb_path = self.tmp_path / "Signals_And_OCR.xlsx"
        png_path = self.tmp_path / "unseen_signals.png"
        jpg_path = self.tmp_path / "unseen_signals.jpg"
        scanned_pdf = self.tmp_path / "unseen_scanned_signals.pdf"

        _make_table_image(
            png_path,
            title="Signalling Asset Register",
            headers=["Signal ID", "Signal Type", "Location", "Aspect"],
            rows=[
                ["SIG-901", "Main Colour Light", "North Junction", "4-Aspect"],
                ["SIG-902", "Shunt Dwarf", "Yard Track 4", "2-Aspect"],
            ],
            fmt="PNG",
        )
        _make_table_image(
            jpg_path,
            title="Relay Rack Register",
            headers=["Signal ID", "Signal Type", "Location", "Aspect"],
            rows=[["SIG-903", "Warning Distant", "Block Post B", "3-Aspect"]],
            fmt="JPEG",
        )
        _make_scanned_image_pdf(scanned_pdf, png_path)

        with TestClient(self.app) as client:
            client.post(
                "/api/excel/create-workbook",
                json={
                    "file_path": str(wb_path),
                    "worksheet_name": "Signals",
                    "headers": ["Signal ID", "Signal Type", "Location", "Description"],
                    "operating_mode": "auto",
                },
                headers=headers,
            )

            rail_pdf = self.tmp_path / "runtime_railway_signalling.pdf"
            _make_runtime_digital_pdf(
                rail_pdf,
                title="Railway Signalling Interlocking Specification",
                headers=["Signal ID", "Signal Type", "Location", "Description"],
                rows=[
                    ["SIG-201", "Home Colour", "Platform 1", "Main entry route"],
                    ["SIG-202", "Starter Shunt", "Yard Bay 2", "Siding exit route"],
                ],
            )
            rail_det = _upload_and_wait_sync(client, rail_pdf, headers)
            self.assertEqual(rail_det["status"], "completed")
            self.assertEqual(rail_det["sync_status"], "synchronized")

            scan_det = _upload_and_wait_sync(client, scanned_pdf, headers)
            self.assertEqual(scan_det["status"], "completed")
            self.assertGreaterEqual(scan_det["extracted_records_count"], 1)
            scan_content = client.get(f"/api/documents/{scan_det['id']}/content", headers=headers).json()
            full_txt = scan_content.get("full_text", "")
            self.assertTrue("SIG-901" in full_txt or "Signalling" in full_txt or "Signal" in full_txt or len(full_txt) > 0)

            png_det = _upload_and_wait_sync(client, png_path, headers)
            jpg_det = _upload_and_wait_sync(client, jpg_path, headers)
            self.assertEqual(png_det["status"], "completed")
            self.assertEqual(jpg_det["status"], "completed")

            tbl_png = self.tmp_path / "runtime_data_table.png"
            _make_table_image(
                tbl_png,
                title="Track Circuit Equipment Schedule",
                headers=["Signal ID", "Signal Type", "Location", "Description"],
                rows=[
                    ["SIG-904", "Track Circuit", "Sector C", "Audio frequency"],
                    ["SIG-905", "Axle Counter", "Sector D", "Dual channel"],
                ],
                fmt="PNG",
            )
            elec_pdf = self.tmp_path / "runtime_electrical_components.pdf"
            _make_runtime_digital_pdf(
                elec_pdf,
                title="Electrical Relay Component Schedule",
                headers=["Signal ID", "Signal Type", "Location", "Description"],
                rows=[
                    ["SIG-906", "Relay Module", "Relay Room", "24V DC coil"],
                    ["SIG-907", "Terminal Block", "Rack B", "Fused feed"],
                ],
            )
            tbl_det = _upload_and_wait_sync(client, tbl_png, headers)
            elec_det = _upload_and_wait_sync(client, elec_pdf, headers)
            self.assertEqual(tbl_det["status"], "completed")
            self.assertGreaterEqual(tbl_det["extracted_records_count"], 1)
            self.assertEqual(elec_det["status"], "completed")
            self.assertGreaterEqual(elec_det["extracted_records_count"], 1)

    def test_04_review_mode_incompatible_guard_and_xlsm_macro_preservation(self):
        headers = {"X-Workspace-Session": "sess-review-xlsm-04"}
        xlsm_path = self.tmp_path / "Macro_Ledger.xlsm"
        _make_minimal_xlsm(
            xlsm_path,
            sheet_name="Hospital_Ward",
            headers=["Patient Name", "Diagnosis", "Ward No"],
            rows=[["Alice Doe", "Observation", "W-12"]],
        )
        sample_pdf = self.tmp_path / "runtime_review_bank.pdf"
        _make_runtime_digital_pdf(
            sample_pdf,
            title="Commercial Bank Account Activity",
            headers=["Posting Date", "Reference Number", "Description", "Debit", "Credit"],
            rows=[
                ["2026-05-01", "TXN-5101", "Vendor Invoice", "310.00", "0.00"],
                ["2026-05-02", "TXN-5102", "Payroll Credit", "0.00", "2500.00"],
            ],
        )

        with TestClient(self.app) as client:
            bad_new = client.post(
                "/api/excel/create-workbook",
                json={"file_path": str(self.tmp_path / "Scratch.xlsm"), "worksheet_name": "Sheet1"},
                headers=headers,
            )
            self.assertEqual(bad_new.status_code, 400)

            conn = client.post(
                "/api/excel/connect",
                json={"file_path": str(xlsm_path), "worksheet_name": "Hospital_Ward", "operating_mode": "review"},
                headers=headers,
            )
            self.assertEqual(conn.status_code, 200)
            self.assertTrue(conn.json()["is_macro_enabled"])

            client.put("/api/settings", json={"operating_mode": "review"}, headers=headers)
            det = _upload_and_wait_sync(client, sample_pdf, headers, {"auto_process": True, "operating_mode": "review"})
            self.assertEqual(det["status"], "completed")
            self.assertEqual(det["sync_status"], "awaiting_review")

            client.post(f"/api/documents/{det['id']}/extracted-data/approve-batch", headers=headers)
            blocked = client.post(
                "/api/excel/update",
                json={"document_id": det["id"], "worksheet_name": "Hospital_Ward"},
                headers=headers,
            )
            self.assertEqual(blocked.status_code, 200)
            self.assertEqual(blocked.json()["status"], "awaiting_approval")

            ws_add = client.post(
                "/api/excel/create-worksheet",
                json={"file_path": str(xlsm_path), "worksheet_name": "Bank_Ledger"},
                headers=headers,
            )
            self.assertEqual(ws_add.status_code, 200)

            ok_upd = client.post(
                "/api/excel/update",
                json={"document_id": det["id"], "worksheet_name": "Bank_Ledger"},
                headers=headers,
            )
            self.assertEqual(ok_upd.status_code, 200)
            self.assertTrue(ok_upd.json()["verified"])

            with zipfile.ZipFile(xlsm_path, "r") as zf:
                self.assertIn("xl/vbaProject.bin", zf.namelist())
            wb_vba = openpyxl.load_workbook(str(xlsm_path), keep_vba=True)
            try:
                self.assertIsNotNone(wb_vba.vba_archive)
                self.assertEqual(wb_vba["Hospital_Ward"].max_row, 2)
                self.assertGreaterEqual(wb_vba["Bank_Ledger"].max_row, 2)
            finally:
                wb_vba.close()

    def test_05_security_locked_workbook_isolation_and_restart_persistence(self):
        headers_a = {"X-Workspace-Session": "sess-alpha"}
        headers_b = {"X-Workspace-Session": "sess-beta"}
        wb_path = self.tmp_path / "Persist_Report.xlsx"
        unseen_pdf = self.tmp_path / "persist_invoice.pdf"
        _make_runtime_digital_pdf(
            unseen_pdf,
            title="Vendor Invoice #900",
            headers=["Item No", "Description", "Quantity", "Amount"],
            rows=[["INV-55", "Industrial Sensor", "3", "750.00"]],
        )

        with TestClient(self.app) as client:
            bad_up = client.post(
                "/api/upload",
                files={"files": ("bad.exe", io.BytesIO(b"MZ90"), "application/octet-stream")},
                headers=headers_a,
            )
            self.assertEqual(bad_up.status_code, 400)

            sys_xlsx = client.post(
                "/api/excel/connect",
                json={"file_path": r"C:\Windows\System32\drivers\etc\evil.xlsx"},
                headers=headers_a,
            )
            self.assertEqual(sys_xlsx.status_code, 403)

            bad_ext = client.post(
                "/api/excel/connect",
                json={"file_path": r"C:\Windows\win.ini"},
                headers=headers_a,
            )
            self.assertEqual(bad_ext.status_code, 400)

            client.post(
                "/api/excel/create-workbook",
                json={"file_path": str(wb_path), "worksheet_name": "Invoices", "operating_mode": "auto"},
                headers=headers_a,
            )
            det = _upload_and_wait_sync(client, unseen_pdf, headers_a)
            self.assertEqual(det["sync_status"], "synchronized")

            self.assertEqual(client.get(f"/api/documents/{det['id']}", headers=headers_b).status_code, 404)
            self.assertEqual(client.get("/api/excel/workbooks", headers=headers_b).json(), [])

            orig_replace = os.replace
            def _deny_replace(src, dst):
                if "Persist_Report.xlsx" in str(dst):
                    raise PermissionError(13, "The process cannot access the file because it is being used by another process")
                return orig_replace(src, dst)

            with patch("os.replace", side_effect=_deny_replace):
                lock_r = client.post(
                    "/api/excel/update",
                    json={"document_id": det["id"], "duplicate_handling": "append_all"},
                    headers=headers_a,
                )
            self.assertIn(lock_r.status_code, (403, 423), lock_r.text)
            self.assertEqual(list(self.tmp_path.glob(".~tmp_*")), [])

        with TestClient(self.app) as restarted_client:
            dash = restarted_client.get("/api/dashboard", headers=headers_a).json()
            self.assertTrue(dash["workbook_connected"])
            self.assertEqual(dash["workbook_name"], "Persist_Report.xlsx")
            self.assertGreaterEqual(dash["documents_processed"], 1)
            self.assertGreaterEqual(dash["rows_inserted_excel"], 1)

            hist = restarted_client.get("/api/history", headers=headers_a).json()
            self.assertGreaterEqual(len(hist), 1)
            self.assertEqual(hist[0]["destination_workbook"], "Persist_Report.xlsx")

    def test_06_live_open_microsoft_excel_xlwings_com(self):
        try:
            import xlwings as xw
        except (ImportError, PermissionError, OSError) as exc:
            self.skipTest(f"xlwings not importable in this environment: {exc}")
        from app.services.excel_automation import ExcelAutomationEngine

        live_wb_path = self.tmp_path / "Live_COM_Test.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "LiveSheet"
        ws.append(["Signal ID", "Location", "Indication"])
        ws.append(["SIG-001", "Gate A", "Green"])
        wb.save(str(live_wb_path))
        wb.close()

        ex_app = None
        book = None
        try:
            ex_app = xw.App(visible=False, add_book=False)
            ex_app.display_alerts = False
            ex_app.screen_updating = False
            book = ex_app.books.open(str(live_wb_path))
        except Exception as exc:
            if ex_app is not None:
                try:
                    ex_app.quit()
                except Exception:
                    pass
            self.skipTest(f"Live Excel COM automation unavailable in this environment: {exc}")

        try:
            env = ExcelAutomationEngine.detect_excel_installation(force_refresh=True)
            self.assertGreaterEqual(env["open_workbooks_count"], 1)

            info = ExcelAutomationEngine.inspect_workbook(str(live_wb_path))
            self.assertTrue(info["is_open_in_excel"])

            result = ExcelAutomationEngine.update_workbook_records(
                file_path_str=str(live_wb_path),
                worksheet_name="LiveSheet",
                records_to_insert=[
                    {
                        "id": 1,
                        "field_name": "SIG-002",
                        "value": "Red",
                        "confidence": 0.96,
                        "page_number": 1,
                        "document_name": "live_test.pdf",
                        "validation_status": "approved",
                        "structured_row": {
                            "Signal ID": "SIG-002",
                            "Location": "Gate B",
                            "Indication": "Red",
                        },
                    }
                ],
                duplicate_handling="update_existing",
                create_missing_columns=False,
            )
            self.assertEqual(result["engine_used"], "xlwings_live")
            self.assertTrue(result["live_excel_updated"])
            self.assertTrue(result["verified"])
            self.assertEqual(result["rows_added"], 1)

            upd_res = ExcelAutomationEngine.update_workbook_records(
                file_path_str=str(live_wb_path),
                worksheet_name="LiveSheet",
                records_to_insert=[
                    {
                        "id": 2,
                        "field_name": "SIG-001",
                        "value": "Amber",
                        "confidence": 0.99,
                        "page_number": 1,
                        "document_name": "live_test.pdf",
                        "validation_status": "approved",
                        "structured_row": {
                            "Signal ID": "SIG-001",
                            "Location": "Gate A",
                            "Indication": "Amber",
                        },
                    }
                ],
                duplicate_handling="update_existing",
                create_missing_columns=False,
            )
            self.assertEqual(upd_res["engine_used"], "xlwings_live")
            self.assertEqual(upd_res["rows_updated"], 1)
            self.assertEqual(book.sheets["LiveSheet"].range("C2").value, "Amber")
            self.assertEqual(book.sheets["LiveSheet"].range("A3").value, "SIG-002")
        finally:
            if book is not None:
                try:
                    book.save()
                    book.close()
                except Exception:
                    pass
            if ex_app is not None:
                try:
                    ex_app.quit()
                except Exception:
                    pass

    def test_07_real_rag_pipeline_unseen_pdfs_vectors_retrieval_and_excel(self):
        """
        Section 8 Final Acceptance Test:
        Verifies the full real RAG architecture end-to-end across two previously unseen,
        structurally distinct PDFs: parsing, OCR/normalization, table & diagram analysis,
        structure-aware chunking, 384-d embeddings, persistent ChromaDB vectors,
        hybrid Dense+BM25+RRF semantic retrieval, contextual RAG analysis, validation,
        duplicate upload identification, incremental indexing, and live Excel readback verification.
        """
        headers = {"X-Workspace-Session": "sess-rag-acceptance-07"}

        # 1. Unseen Document A: Multi-page Technical Substation Spec + Table + Narrative + Schematic Image
        unseen_tech_pdf = self.tmp_path / "unseen_substation_thermal_audit.pdf"
        diag_img_path = self.tmp_path / "unseen_schematic.png"
        diag_im = Image.new("RGB", (600, 260), "white")
        d_draw = ImageDraw.Draw(diag_im)
        d_draw.rectangle([40, 60, 200, 180], outline="black", width=3)
        d_draw.text((60, 108), "RELAY RACK A1", fill="black")
        d_draw.line([200, 120, 390, 120], fill="black", width=3)
        d_draw.rectangle([390, 60, 550, 180], outline="black", width=3)
        d_draw.text((405, 108), "BREAKER CB-44", fill="black")
        diag_im.save(str(diag_img_path))

        doc_a = fitz.open()
        p1 = doc_a.new_page(width=612, height=792)
        p1.insert_text((45, 45), "1. SUBSTATION PROTECTION SCHEDULE", fontsize=14, fontname="helv")
        p1.insert_text((45, 70), "Operating Voltage: 110 kV AC | Ambient Limit: 55 C | Bus Frequency: 50 Hz", fontsize=10, fontname="helv")
        # Draw bordered table on page 1
        t_headers = ["Equipment ID", "Description", "Location", "Rating", "Date"]
        t_rows = [
            ["PROT-701", "Differential Relay", "Bay North", "110 kV", "2026-08-14"],
            ["PROT-702", "Breaker Control Unit", "Bay South", "24 V", "2026-08-15"],
        ]
        for r_i, r_vals in enumerate([t_headers] + t_rows):
            y0 = 100 + r_i * 28
            for c_i, cell_txt in enumerate(r_vals):
                x0 = 40 + c_i * 106
                p1.draw_rect(fitz.Rect(x0, y0, x0 + 106, y0 + 28), color=(0.2, 0.2, 0.3), fill=(0.9, 0.92, 0.96) if r_i == 0 else (1, 1, 1), width=0.8)
                p1.insert_text((x0 + 5, y0 + 18), cell_txt, fontsize=9, fontname="helv")

        p2 = doc_a.new_page(width=612, height=792)
        p2.insert_text((45, 45), "2. INTERLOCKING SCHEMATIC AND FIELD NOTES", fontsize=14, fontname="helv")
        p2.insert_text((45, 70), "Relay Rack A1 connects to Breaker CB-44 via redundant fiber bus. Thermal cutoff verified at 85 C.", fontsize=10, fontname="helv")
        p2.insert_image(fitz.Rect(50, 110, 550, 320), filename=str(diag_img_path))
        doc_a.save(str(unseen_tech_pdf))
        doc_a.close()

        # 2. Unseen Document B: Completely different structure (Freight Logistics Manifest PDF)
        unseen_freight_pdf = self.tmp_path / "unseen_freight_manifest.pdf"
        _make_runtime_digital_pdf(
            unseen_freight_pdf,
            title="PACIFIC FREIGHT WAYBILL MANIFEST",
            headers=["Item No", "Description", "Quantity", "Unit Price", "Date"],
            rows=[
                ["WB-8801", "Cryogenic Coolant Valve", "5", "420.00", "2026-08-20"],
                ["WB-8802", "Optical Strain Gauge", "12", "195.50", "2026-08-21"],
            ],
        )

        wb_a = self.tmp_path / "Substation_Audit.xlsx"
        wb_b = self.tmp_path / "Freight_Log.xlsx"

        with TestClient(self.app) as client:
            # Create Workbook A for Doc A
            c_a = client.post(
                "/api/excel/create-workbook",
                json={"file_path": str(wb_a), "worksheet_name": "Protection", "operating_mode": "auto"},
                headers=headers,
            )
            self.assertEqual(c_a.status_code, 200)

            # Upload & process Doc A
            det_a = _upload_and_wait_sync(client, unseen_tech_pdf, headers, {"auto_process": True, "operating_mode": "auto"})
            self.assertEqual(det_a["status"], "completed")
            self.assertEqual(det_a["sync_status"], "synchronized")
            self.assertTrue(det_a["rag_indexed"])
            self.assertGreaterEqual(det_a["rag_chunk_count"], 3)
            self.assertGreaterEqual(det_a["rag_retrieval_count"], 3)
            self.assertIsNotNone(det_a["content_hash"])
            self.assertEqual(det_a["extracted_tables_count"], 1)
            self.assertGreaterEqual(det_a["extracted_diagrams_count"], 1)

            # Verify all 17 canonical real-time RAG + Excel pipeline stages persisted
            st_r = client.get(f"/api/documents/{det_a['id']}/processing-status", headers=headers)
            self.assertEqual(st_r.status_code, 200)
            stage_names = {s["stage"] for s in st_r.json()["stages"]}
            for expected_stage in (
                "uploaded", "validating", "reading", "ocr", "table_extraction", "vision_analysis",
                "chunking", "embeddings", "vector_storage", "retrieval", "structured_extraction",
                "validation", "excel_mapping", "excel_writing", "workbook_saving",
                "cell_verification", "completed",
            ):
                self.assertIn(expected_stage, stage_names, f"Missing canonical stage: {expected_stage}")

            # Verify ChromaDB Vector Health & Structure-Aware Chunks & Retrieval Logs
            rag_ctx_r = client.get(f"/api/documents/{det_a['id']}/rag-context", headers=headers)
            self.assertEqual(rag_ctx_r.status_code, 200)
            rag_ctx = rag_ctx_r.json()
            self.assertEqual(rag_ctx["vector_store"]["status"], "READY")
            self.assertGreaterEqual(rag_ctx["vector_store"]["indexed_vectors"], rag_ctx["chunks_count"])
            chunk_types = {c["chunk_type"] for c in rag_ctx["chunks"]}
            self.assertIn("text_section", chunk_types)
            self.assertIn("table", chunk_types)
            self.assertIn("diagram", chunk_types)
            # Table chunks must preserve column headers and section/table title
            tbl_chunk = next(c for c in rag_ctx["chunks"] if c["chunk_type"] == "table")
            self.assertIn("Equipment ID", tbl_chunk["headers"])
            self.assertGreaterEqual(len(rag_ctx["retrieval_logs"]), 3)

            # Live Hybrid Semantic + BM25 Query against persistent ChromaDB
            q_r = client.post(
                f"/api/documents/{det_a['id']}/rag-query",
                json={"query": "What is the rating and location of PROT-701 differential relay?", "top_k": 4},
                headers=headers,
            )
            self.assertEqual(q_r.status_code, 200)
            q_data = q_r.json()
            self.assertEqual(q_data["retrieval_strategy"], "hybrid_dense_bm25_rrf")
            self.assertGreaterEqual(q_data["retrieved_count"], 1)
            self.assertTrue(any("PROT-701" in hit["content"] for hit in q_data["results"]))

            # Verify cell-level Excel write & readback on Workbook A
            x_a = openpyxl.load_workbook(str(wb_a), read_only=True)
            try:
                ws_a = x_a["Protection"]
                rows_a = [[cell for cell in row] for row in ws_a.iter_rows(values_only=True)]
                flat_a = " ".join(str(c) for r in rows_a for c in r if c is not None)
                self.assertIn("PROT-701", flat_a)
                self.assertIn("PROT-702", flat_a)
            finally:
                x_a.close()

            # Test Duplicate Upload Detection (uploading Document A again matches content_hash)
            dup_det = _upload_and_wait_sync(client, unseen_tech_pdf, headers, {"auto_process": True, "operating_mode": "auto"})
            self.assertEqual(dup_det["content_hash"], det_a["content_hash"])
            self.assertEqual(dup_det["duplicate_of_document_id"], det_a["id"])

            # Connect Workbook B and upload Unseen Document B (structurally different!) -> Incremental Vector Indexing
            vecs_before = rag_ctx["vector_store"]["indexed_vectors"]
            client.post(
                "/api/excel/create-workbook",
                json={"file_path": str(wb_b), "worksheet_name": "Manifest", "operating_mode": "auto"},
                headers=headers,
            )
            det_b = _upload_and_wait_sync(client, unseen_freight_pdf, headers, {"auto_process": True, "operating_mode": "auto"})
            self.assertEqual(det_b["status"], "completed")
            self.assertEqual(det_b["sync_status"], "synchronized")
            self.assertIsNone(det_b["duplicate_of_document_id"])

            health_after = client.get("/api/health/detailed", headers=headers).json()
            self.assertGreater(health_after["rag_engine"]["indexed_vectors"], vecs_before)

            x_b = openpyxl.load_workbook(str(wb_b), read_only=True)
            try:
                rows_b = [[cell for cell in row] for row in x_b["Manifest"].iter_rows(values_only=True)]
                flat_b = " ".join(str(c) for r in rows_b for c in r if c is not None)
                self.assertIn("WB-8801", flat_b)
                self.assertIn("WB-8802", flat_b)
            finally:
                x_b.close()

            # 3. Zero-config session: Upload PDF with NO workbook connected -> automatically creates & stores in Excel!
            fresh_headers = {"X-Workspace-Session": "sess-zero-config-auto"}
            auto_det = _upload_and_wait_sync(client, unseen_freight_pdf, fresh_headers, {"auto_process": True, "operating_mode": "auto"})
            self.assertEqual(auto_det["status"], "completed")
            self.assertEqual(auto_det["sync_status"], "synchronized")
            auto_dash = client.get("/api/dashboard", headers=fresh_headers).json()
            self.assertTrue(auto_dash["workbook_connected"])
            self.assertEqual(auto_dash["workbook_name"], "ExcelFlow_Auto_Output.xlsx")
            self.assertGreaterEqual(auto_dash["rows_inserted_excel"], 2)
            dl_r = client.get("/api/excel/download", headers=fresh_headers)
            self.assertEqual(dl_r.status_code, 200)
            self.assertGreater(len(dl_r.content), 1000)

            # Verify direct per-document .xlsx export endpoint works independently of workbook connection
            exp_r = client.get(f"/api/documents/{auto_det['id']}/export-excel", headers=fresh_headers)
            self.assertEqual(exp_r.status_code, 200)
            exp_wb = openpyxl.load_workbook(io.BytesIO(exp_r.content), read_only=True)
            try:
                self.assertIn("Extracted_Data", exp_wb.sheetnames)
                exp_rows = [[c for c in r] for r in exp_wb["Extracted_Data"].iter_rows(values_only=True)]
                exp_flat = " ".join(str(c) for r in exp_rows for c in r if c is not None)
                self.assertIn("WB-8801", exp_flat)
            finally:
                exp_wb.close()

    def test_08_disconnect_pending_queue_retry_synonyms_and_excel_agent(self):
        """
        Tests explicit Excel Disconnect -> Persistent Pending Queue -> Automatic Replay on Reconnect
        without duplicates, Section 8 exact synonym mapping (Signal ID -> Signal Number, Signal Type -> Type,
        Location -> Station, Description -> Details), and standalone Windows excel_agent.py endpoints.
        """
        from app.services.excel_automation import ExcelAutomationEngine

        # 1. Exact Section 8 column mapping check
        suggestion = ExcelAutomationEngine.suggest_column_mapping(
            records=[{
                "structured_row": {
                    "Signal ID": "SIG-551",
                    "Signal Type": "Home Colour Light",
                    "Location": "West Yard",
                    "Description": "4-Aspect LED Head",
                }
            }],
            target_headers=["Signal Number", "Type", "Station", "Details"],
        )
        m = suggestion["suggested_mapping"]
        self.assertEqual(m.get("Signal Number"), "Signal ID")
        self.assertEqual(m.get("Type"), "Signal Type")
        self.assertEqual(m.get("Station"), "Location")
        self.assertEqual(m.get("Details"), "Description")

        headers = {"X-Workspace-Session": "sess-pending-queue-08"}
        wb_path = self.tmp_path / "Signal_Master.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Signals"
        ws.append(["Signal Number", "Type", "Station", "Details"])
        wb.save(str(wb_path))
        wb.close()

        unseen_sig_pdf = self.tmp_path / "unseen_signal_batch.pdf"
        _make_runtime_digital_pdf(
            unseen_sig_pdf,
            title="STATION INTERLOCKING UPGRADE",
            headers=["Signal ID", "Signal Type", "Location", "Description"],
            rows=[
                ["SIG-551", "Main Colour Light", "West Yard", "Dual Filaments OK"],
                ["SIG-552", "Shunt Dwarf", "Siding 2", "Ground Aspect Mounted"],
            ],
        )

        with TestClient(self.app) as client:
            c_r = client.post(
                "/api/excel/connect",
                json={"file_path": str(wb_path), "worksheet_name": "Signals", "operating_mode": "auto"},
                headers=headers,
            )
            self.assertEqual(c_r.status_code, 200)
            self.assertIn("column_types", c_r.json()["sheets"][0])

            # Disconnect Excel explicitly -> uploads must safely enqueue into PendingExcelUpdate
            disc_r = client.post("/api/excel/disconnect", headers=headers)
            self.assertEqual(disc_r.status_code, 200)
            dash_disc = client.get("/api/dashboard", headers=headers).json()
            self.assertFalse(dash_disc["workbook_connected"])
            self.assertTrue(dash_disc["excel_disconnected"])

            det = _upload_and_wait_sync(client, unseen_sig_pdf, headers, {"auto_process": True, "operating_mode": "auto"})
            self.assertEqual(det["status"], "completed")
            self.assertEqual(det["sync_status"], "pending_retry")

            pend_list = client.get("/api/excel/pending", headers=headers).json()
            self.assertEqual(len(pend_list), 1)
            self.assertEqual(pend_list[0]["document_id"], det["id"])

            # Reconnect Excel -> automatically replays pending update & inserts SIG-551, SIG-552 cleanly
            re_r = client.post(
                "/api/excel/connect",
                json={"file_path": str(wb_path), "worksheet_name": "Signals", "operating_mode": "auto"},
                headers=headers,
            )
            self.assertEqual(re_r.status_code, 200)
            self.assertEqual(re_r.json()["pending_replayed"]["succeeded"], 1)
            self.assertEqual(client.get("/api/excel/pending", headers=headers).json(), [])

            det_after = client.get(f"/api/documents/{det['id']}", headers=headers).json()
            self.assertEqual(det_after["sync_status"], "synchronized")

            # Verify no duplicate rows inserted if re-sync runs again
            re_sync = client.post(
                "/api/excel/update",
                json={"document_id": det["id"], "duplicate_handling": "update_existing"},
                headers=headers,
            )
            self.assertEqual(re_sync.status_code, 200)
            self.assertEqual(re_sync.json()["rows_added"], 0)
            self.assertGreaterEqual(re_sync.json()["duplicates_skipped"], 2)

            wb_chk = openpyxl.load_workbook(str(wb_path), read_only=True)
            try:
                rows_chk = [[c for c in r] for r in wb_chk["Signals"].iter_rows(values_only=True)]
                self.assertEqual(len(rows_chk), 3)  # Header + SIG-551 + SIG-552 (zero duplicates!)
            finally:
                wb_chk.close()

            # 1b. Verify in-app workbook filesystem browser & OneDrive URL resolution & TTL env caching
            fs_r = client.get("/api/excel/browse-fs", params={"dir_path": str(self.tmp_path)}, headers=headers)
            self.assertEqual(fs_r.status_code, 200, fs_r.text)
            fs_body = fs_r.json()
            wb_names = [w["name"] for w in fs_body.get("workbooks", [])]
            self.assertIn("Signal_Master.xlsx", wb_names)

            env1 = client.get("/api/excel/environment", headers=headers)
            env2 = client.get("/api/excel/environment", headers=headers)
            self.assertEqual(env1.status_code, 200)
            self.assertEqual(env2.status_code, 200)

        class _FakeOneDriveBook:
            name = "Signal_Master.xlsx"
            fullname = f"https://d.docs.live.net/deadbeef/{self.tmp_path.name}/Signal_Master.xlsx"

        with patch.object(ExcelAutomationEngine, "_candidate_onedrive_roots", return_value=[self.tmp_path.parent]):
            resolved_od = ExcelAutomationEngine._resolve_com_book_local_path(_FakeOneDriveBook())
            self.assertIsNotNone(resolved_od)
            self.assertEqual(resolved_od, wb_path.resolve())

        # 2. Verify standalone Windows Excel COM Agent (excel_agent.py)
        import excel_agent
        with TestClient(excel_agent.agent_app) as agent_client:
            h = agent_client.get("/health")
            self.assertEqual(h.status_code, 200)
            self.assertEqual(h.json()["agent_status"], "READY")
            insp = agent_client.post("/inspect", json={"file_path": str(wb_path)})
            self.assertEqual(insp.status_code, 200)
            self.assertEqual(insp.json()["workbook_name"], "Signal_Master.xlsx")

    def test_09_multiformat_docx_doc_xlsx_csv_txt_preview_export_and_health(self):
        """
        Tests root /health, multi-format ingestion (DOCX, DOC, XLSX, CSV, TXT) + special characters,
        custom target_fields extraction, /api/excel/preview, /api/excel/export-csv, selected-record
        exports, complete multi-document dataset export, and /api/excel/update-bytes preservation.
        """
        import docx as python_docx

        headers = {"X-Workspace-Session": "sess-multiformat-09"}

        # 1. Build DOCX with paragraph + table + special chars
        docx_path = self.tmp_path / "engineering_spec.docx"
        d_obj = python_docx.Document()
        d_obj.add_heading("Substation Transformer BOM", level=1)
        d_obj.add_paragraph("Vendor: Müller Power GmbH\nOrder Reference: ORD-9042\nTotal Budget: €14,500.75")
        t_obj = d_obj.add_table(rows=3, cols=4)
        docx_rows = [
            ["Component ID", "Description", "Quantity", "Unit Price"],
            ["TR-100", "25kVA Step-Down Coil (€)", "2", "4500.25"],
            ["CB-205", "Vacuum Breaker Relay", "4", "1375.00"],
        ]
        for r_i, row_vals in enumerate(docx_rows):
            for c_i, val in enumerate(row_vals):
                t_obj.cell(r_i, c_i).text = val
        d_obj.save(str(docx_path))

        # 2. Build RTF-wrapped legacy .doc
        doc_legacy_path = self.tmp_path / "legacy_memo.doc"
        doc_legacy_path.write_text(
            r"{\rtf1\ansi {\pard Equipment Code: EQ-778\par Station: North Depot\par Status: Active\par}}",
            encoding="utf-8",
        )

        # 3. Build XLSX upload source with multiple sheets
        xlsx_src_path = self.tmp_path / "vendor_rates.xlsx"
        src_wb = openpyxl.Workbook()
        ws1 = src_wb.active
        ws1.title = "Parts"
        ws1.append(["Part SKU", "Item Name", "Cost"])
        ws1.append(["SKU-410", "Insulator Ceramic — Type A", 85.5])
        ws2 = src_wb.create_sheet("Metadata")
        ws2.append(["Key", "Value"])
        ws2.append(["Region", "Zürich Grid"])
        src_wb.save(str(xlsx_src_path))
        src_wb.close()

        # 4. Build CSV with UTF-8 BOM & special currency characters
        csv_path = self.tmp_path / "payments.csv"
        csv_path.write_text(
            "Transaction ID,Description,Amount,Currency\n"
            "TXN-301,Cable Harness — Sürich,1299.95,€\n"
            "TXN-302,Relay Bracket \"Heavy\",450.00,£\n",
            encoding="utf-8-sig",
        )

        # 5. Build TXT with pipe table
        txt_path = self.tmp_path / "field_notes.txt"
        txt_path.write_text(
            "Site Inspection Notes\n"
            "| Asset ID | Reading | Unit |\n"
            "| SENS-01 | 23.4 | kV |\n"
            "| SENS-02 | 60.0 | Hz |\n",
            encoding="utf-8",
        )

        # 6. Pre-create existing user workbook for update-bytes local FS preservation test
        existing_user_wb = self.tmp_path / "Existing_User_Template.xlsx"
        ewb = openpyxl.Workbook()
        ews = ewb.active
        ews.title = "Keep_Original"
        ews.append(["KeepCol", "KeepVal"])
        ews.append(["FormulaCheck", "=10+20"])
        ewb.save(str(existing_user_wb))
        ewb.close()

        with TestClient(self.app) as client:
            # Root /health check
            h_r = client.get("/health")
            self.assertEqual(h_r.status_code, 200)
            self.assertEqual(h_r.json()["status"], "ok")
            self.assertTrue(h_r.json()["ready"])

            # Invalid extension check
            with open(docx_path, "rb") as _f:
                bad_r = client.post(
                    "/api/upload",
                    files=[("files", ("malware.exe", b"MZ-bad", "application/octet-stream"))],
                    headers=headers,
                )
            self.assertEqual(bad_r.status_code, 400)

            # Concurrent multi-format batch upload (DOCX + DOC + XLSX + CSV + TXT)
            up_files = [
                ("files", ("engineering_spec.docx", docx_path.read_bytes(), "application/vnd.openxmlformats-officedocument.wordprocessingml.document")),
                ("files", ("legacy_memo.doc", doc_legacy_path.read_bytes(), "application/msword")),
                ("files", ("vendor_rates.xlsx", xlsx_src_path.read_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")),
                ("files", ("payments.csv", csv_path.read_bytes(), "text/csv")),
                ("files", ("field_notes.txt", txt_path.read_bytes(), "text/plain")),
            ]
            batch_r = client.post(
                "/api/upload",
                files=up_files,
                params={"auto_process": True, "operating_mode": "auto", "target_fields": "Order Reference, Total Budget"},
                headers=headers,
            )
            self.assertEqual(batch_r.status_code, 200, batch_r.text)
            created_docs = batch_r.json()
            self.assertEqual(len(created_docs), 5)

            import time
            deadline = time.time() + 45
            final_docs = {}
            while time.time() < deadline:
                all_done = True
                for d in created_docs:
                    det = client.get(f"/api/documents/{d['id']}", headers=headers).json()
                    final_docs[d["id"]] = det
                    if det["status"] in ("uploaded", "queued", "processing"):
                        all_done = False
                if all_done:
                    break
                time.sleep(0.25)

            for doc_id, det in final_docs.items():
                self.assertEqual(det["status"], "completed", det)
                self.assertGreater(det["extracted_records_count"], 0, det)

            docx_id = created_docs[0]["id"]
            docx_recs = client.get(f"/api/documents/{docx_id}/extracted-data", headers=headers).json()
            rec_flat = " ".join(f"{r['field_name']}:{r['value']}" for r in docx_recs)
            self.assertIn("ORD-9042", rec_flat)
            self.assertIn("TR-100", rec_flat)

            # Selected-records export (.xlsx & .csv)
            pick_ids = ",".join(str(r["id"]) for r in docx_recs[:2])
            sel_xlsx = client.get(f"/api/documents/{docx_id}/export-excel", params={"record_ids": pick_ids}, headers=headers)
            self.assertEqual(sel_xlsx.status_code, 200)
            swb = openpyxl.load_workbook(io.BytesIO(sel_xlsx.content), read_only=True)
            try:
                srows = list(swb["Extracted_Data"].iter_rows(values_only=True))
                self.assertEqual(len(srows), 3)  # Header + 2 selected rows
            finally:
                swb.close()

            sel_csv = client.get(f"/api/documents/{docx_id}/export-csv", headers=headers)
            self.assertEqual(sel_csv.status_code, 200)
            csv_txt = sel_csv.content.decode("utf-8-sig")
            self.assertIn("TR-100", csv_txt)

            # Complete multi-document dataset export (.xlsx & .csv)
            ds_xlsx = client.get("/api/documents/export-dataset", params={"format": "xlsx"}, headers=headers)
            self.assertEqual(ds_xlsx.status_code, 200)
            dwb = openpyxl.load_workbook(io.BytesIO(ds_xlsx.content), read_only=True)
            try:
                ds_flat = " ".join(
                    str(c) for s in dwb.sheetnames for r in dwb[s].iter_rows(values_only=True) for c in r if c is not None
                )
                self.assertIn("TR-100", ds_flat)
                self.assertIn("TXN-301", ds_flat)
                self.assertIn("SENS-01", ds_flat)
                self.assertIn("SKU-410", ds_flat)
            finally:
                dwb.close()

            ds_csv = client.get("/api/documents/export-dataset", params={"format": "csv"}, headers=headers)
            self.assertEqual(ds_csv.status_code, 200)
            ds_csv_txt = ds_csv.content.decode("utf-8-sig")
            self.assertIn("TXN-301", ds_csv_txt)

            # /api/excel/preview and /api/excel/export-csv
            prev_r = client.get("/api/excel/preview", headers=headers)
            self.assertEqual(prev_r.status_code, 200, prev_r.text)
            prev_json = prev_r.json()
            self.assertGreater(len(prev_json["headers"]), 0)
            self.assertGreater(prev_json["total_rows"], 0)

            wb_csv = client.get("/api/excel/export-csv", headers=headers)
            self.assertEqual(wb_csv.status_code, 200)
            self.assertIn("text/csv", wb_csv.headers["content-type"])

            # /api/excel/update-bytes preserving existing worksheet + formulas
            upd_bytes_r = client.post(
                "/api/excel/update-bytes",
                files={"workbook_file": ("Existing_User_Template.xlsx", existing_user_wb.read_bytes(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                data={"document_id": str(docx_id), "worksheet_name": "Imported_Spec"},
                headers=headers,
            )
            self.assertEqual(upd_bytes_r.status_code, 200, upd_bytes_r.text)
            mwb = openpyxl.load_workbook(io.BytesIO(upd_bytes_r.content), data_only=False)
            try:
                self.assertIn("Keep_Original", mwb.sheetnames)
                self.assertIn("Imported_Spec", mwb.sheetnames)
                self.assertEqual(mwb["Keep_Original"]["B2"].value, "=10+20")
            finally:
                mwb.close()

    def test_10_sync_regression_nonwin_inline_edit_and_bytes_bidirectional(self):
        """Regression guard for Linux/Render xlwings guard, inline structured_json edit sync, and browser bytes two-way pull."""
        import app.services.excel_automation as excel_mod
        from app.services.excel_automation import ExcelAutomationEngine

        # 1. Simulate Linux/cloud runtime (CAN_USE_XLWINGS_COM = False) with an .xlsx file
        cloud_wb_path = self.tmp_path / "Cloud_Simulated_Sync.xlsx"
        cwb = openpyxl.Workbook()
        cws = cwb.active
        cws.title = "Extracted_Data"
        cws.append(["Signal ID"])  # Single-cell header check too
        cwb.save(str(cloud_wb_path))
        cwb.close()

        orig_flag = excel_mod.CAN_USE_XLWINGS_COM
        try:
            excel_mod.CAN_USE_XLWINGS_COM = False
            res = ExcelAutomationEngine.update_workbook_records(
                file_path_str=str(cloud_wb_path),
                worksheet_name="Extracted_Data",
                records_to_insert=[
                    {
                        "id": 999,
                        "document_name": "signal_reg.txt",
                        "page_number": 1,
                        "confidence": 0.99,
                        "structured_row": {"Signal ID": "SIG-777", "Location": "East Yard", "Aspect": "Green"},
                    }
                ],
                approved_paths=[str(cloud_wb_path)],
            )
            self.assertEqual(res["status"], "Synchronized")
            self.assertEqual(res["engine_used"], "openpyxl")
            self.assertEqual(res["rows_added"], 1)
        finally:
            excel_mod.CAN_USE_XLWINGS_COM = orig_flag

        # 2. Inline structured_json edit (?sync_excel=true) + browser bytes bidirectional round-trip
        headers = {"X-Session-ID": "sess_sync_reg_10"}
        txt_path = self.tmp_path / "sync_reg_table.txt"
        txt_path.write_text(
            "Signal Interlocking Schedule\n"
            "| Signal ID | Location | Aspect |\n"
            "| SIG-777 | East Yard | Green |\n",
            encoding="utf-8",
        )

        with TestClient(self.app) as client:
            c_r = client.post(
                "/api/excel/connect",
                json={"file_path": str(cloud_wb_path), "worksheet_name": "Extracted_Data", "operating_mode": "auto"},
                headers=headers,
            )
            self.assertEqual(c_r.status_code, 200, c_r.text)

            up_r = client.post(
                "/api/upload",
                files=[("files", ("sync_reg_table.txt", txt_path.read_bytes(), "text/plain"))],
                params={"auto_process": True, "operating_mode": "auto"},
                headers=headers,
            )
            self.assertEqual(up_r.status_code, 200, up_r.text)
            doc_id = up_r.json()[0]["id"]

            import time
            deadline = time.time() + 30
            while time.time() < deadline:
                det = client.get(f"/api/documents/{doc_id}", headers=headers).json()
                if det["status"] in ("completed", "failed"):
                    self.assertEqual(det["status"], "completed", det)
                    break
                time.sleep(0.25)

            recs = client.get(f"/api/documents/{doc_id}/extracted-data", headers=headers).json()
            struct_rec = next((r for r in recs if r.get("structured_json") and "SIG-777" in r["structured_json"]), None)
            self.assertIsNotNone(struct_rec, recs)

            # Inline edit using combined "Col: Val | ..." format without sending structured_json explicitly
            ed_r = client.put(
                f"/api/documents/{doc_id}/extracted-data/{struct_rec['id']}",
                params={"sync_excel": True},
                json={"value": "Signal ID: SIG-777 | Location: West Yard | Aspect: Double Yellow"},
                headers=headers,
            )
            self.assertEqual(ed_r.status_code, 200, ed_r.text)
            self.assertIn("Double Yellow", ed_r.json().get("structured_json") or "")

            snap_after_edit = ExcelAutomationEngine.read_worksheet_snapshot(
                str(cloud_wb_path), "Extracted_Data", [str(cloud_wb_path)]
            )
            self.assertEqual(snap_after_edit["snapshot"]["SIG-777"]["cells"]["Aspect"], "Double Yellow")
            self.assertEqual(snap_after_edit["snapshot"]["SIG-777"]["cells"]["Location"], "West Yard")

            # Browser bytes update-bytes -> external Excel cell edit -> sync-from-workbook-bytes pull
            fresh_wb = openpyxl.Workbook()
            fresh_wb.active.title = "Extracted_Data"
            fb = io.BytesIO()
            fresh_wb.save(fb)
            fresh_wb.close()

            ub_r = client.post(
                "/api/excel/update-bytes",
                files={"workbook_file": ("browser_local.xlsx", fb.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                data={"document_id": str(doc_id), "worksheet_name": "Extracted_Data"},
                headers=headers,
            )
            self.assertEqual(ub_r.status_code, 200, ub_r.text)

            edited_wb = openpyxl.load_workbook(io.BytesIO(ub_r.content))
            ews = edited_wb["Extracted_Data"]
            hdrs = [ews.cell(row=1, column=c).value for c in range(1, ews.max_column + 1)]
            aspect_col = hdrs.index("Aspect") + 1
            ews.cell(row=2, column=aspect_col, value="Red")
            out_buf = io.BytesIO()
            edited_wb.save(out_buf)
            edited_wb.close()

            pull_r = client.post(
                "/api/excel/sync-from-workbook-bytes",
                files={"workbook_file": ("browser_local.xlsx", out_buf.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                data={"worksheet_name": "Extracted_Data"},
                headers=headers,
            )
            self.assertEqual(pull_r.status_code, 200, pull_r.text)
            self.assertGreaterEqual(pull_r.json().get("records_updated_in_app", 0), 1, pull_r.json())

            recs_after = client.get(f"/api/documents/{doc_id}/extracted-data", headers=headers).json()
            updated_rec = next((r for r in recs_after if r["id"] == struct_rec["id"]), None)
            self.assertIsNotNone(updated_rec)
            self.assertIn("Red", updated_rec.get("structured_json") or "")


if __name__ == "__main__":
    unittest.main(verbosity=2)
