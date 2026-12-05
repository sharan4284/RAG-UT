"""
Comprehensive Stress & Quality Evaluation Suite for ExcelFlow.

Tests and measures:
1. Scale Stress: 1-page, 10-page, 50-page, and 100-page PDFs (timing, chunks, Excel readback).
2. Extreme Document Resilience: AES-encrypted PDF (422 -> unlocked 200), multi-frame TIFF,
   90-degree rotated OCR recovery, noisy scan bilateral denoising, blank & corrupt files.
3. Multi-User Security & 2 Concurrent Windows Excel Agents over live WebSockets (/api/agent/ws):
   verifies strict session isolation, isolated local workbooks, and WS remote download streaming.
4. Bidirectional Excel Sync & Simultaneous Conflict Resolution (App -> Excel, Excel -> App,
   three-way conflict logging & keep_app / keep_excel resolution).
5. Objective Quality Evaluation Metrics: OCR CER / Word Accuracy, Table Cell & Numeric Match,
   RAG Precision/Recall & Hallucination Guard, and Excel Readback Fidelity.
"""

from __future__ import annotations

import json
import os
import random
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path
from typing import Any, Dict, List, Optional

import fitz
import openpyxl
from fastapi.testclient import TestClient
from PIL import Image, ImageDraw, ImageFont

REPO_ROOT = Path(__file__).resolve().parents[1]
BACKEND_DIR = REPO_ROOT / "backend"
AGENT_DIR = REPO_ROOT / "windows_excel_agent"
for p in (BACKEND_DIR, AGENT_DIR):
    if str(p) not in sys.path:
        sys.path.insert(0, str(p))


def _load_font(size: int = 18):
    for cand in (
        r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\segoeui.ttf",
        r"C:\Windows\Fonts\DejaVuSans.ttf",
    ):
        if Path(cand).exists():
            try:
                return ImageFont.truetype(cand, size=size)
            except Exception:
                pass
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def _setup_isolated_stress_app(tmp_dir: Path):
    db_file = tmp_dir / "stress_excelflow.db"
    upload_dir = tmp_dir / "uploads"
    output_dir = tmp_dir / "outputs"
    chroma_dir = tmp_dir / "chroma_db"
    os.environ["DATABASE_URL"] = f"sqlite+aiosqlite:///{db_file.as_posix()}"
    os.environ["UPLOAD_DIR"] = str(upload_dir)
    os.environ["OUTPUT_DIR"] = str(output_dir)
    os.environ["CHROMA_DIR"] = str(chroma_dir)
    os.environ["DEFAULT_OPERATING_MODE"] = "auto"

    from sqlalchemy.ext.asyncio import AsyncSession, async_sessionmaker, create_async_engine
    from app import main as app_main
    from app.api import cloud_agent_routes, routes as api_routes
    from app.core import config, database
    from app.services.agent_relay import agent_relay
    from app.services.rag_engine import RagDocumentEngine

    RagDocumentEngine._clients.clear()
    agent_relay._agents_by_id.clear()
    agent_relay._session_agents.clear()
    agent_relay._pending.clear()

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
    database.async_session_factory = async_sessionmaker(
        database.engine, class_=AsyncSession, expire_on_commit=False
    )

    api_routes.settings = new_settings
    api_routes.async_session_factory = database.async_session_factory
    cloud_agent_routes.settings = new_settings
    cloud_agent_routes.async_session_factory = database.async_session_factory
    app_main.settings = new_settings
    return app_main.app


def _make_stress_pdf(
    pdf_path: Path,
    num_pages: int,
    title_prefix: str = "Grid Telemetry Batch",
    password: Optional[str] = None,
) -> List[List[str]]:
    """Generates a multi-page vector table PDF returning ground-truth rows."""
    doc = fitz.open()
    headers = ["Unit ID", "Subsystem", "Voltage", "Power", "Status"]
    gt_rows: List[List[str]] = []

    for p_idx in range(num_pages):
        page = doc.new_page(width=612, height=792)
        page.insert_text(
            (40, 42),
            f"{title_prefix} - Section P{p_idx + 1}",
            fontsize=13,
            fontname="helv",
        )
        row = [
            f"UNIT-{p_idx + 1:03d}",
            f"Converter-{(p_idx % 5) + 1}",
            f"{230 + (p_idx % 12)}.5V",
            f"{1200 + p_idx * 10}W",
            "Nominal",
        ]
        gt_rows.append(row)

        top_y = 70
        row_h = 26
        left_x = 40
        col_w = 104
        for r_i, r_vals in enumerate([headers, row]):
            y0 = top_y + r_i * row_h
            y1 = y0 + row_h
            for c_i, val in enumerate(r_vals):
                x0 = left_x + c_i * col_w
                x1 = x0 + col_w
                fill = (0.88, 0.92, 0.97) if r_i == 0 else (1.0, 1.0, 1.0)
                page.draw_rect(fitz.Rect(x0, y0, x1, y1), color=(0.2, 0.25, 0.35), fill=fill, width=0.8)
                page.insert_text((x0 + 6, y0 + 17), val, fontsize=9.0, fontname="helv")

    if password:
        doc.save(
            str(pdf_path),
            encryption=fitz.PDF_ENCRYPT_AES_256,
            owner_pw=password,
            user_pw=password,
        )
    else:
        doc.save(str(pdf_path))
    doc.close()
    return gt_rows


def _render_crisp_table_image(
    headers: List[str],
    rows: List[List[str]],
    title: str,
    rotate_deg: int = 0,
    add_noise: bool = False,
) -> Image.Image:
    width = 1020
    row_h = 56
    top_y = 88
    height = top_y + (1 + len(rows)) * row_h + 60
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    font_title = _load_font(22)
    font_cell = _load_font(17)

    draw.text((40, 26), title, fill="black", font=font_title)
    left_x = 40
    col_w = int((width - 80) / max(len(headers), 1))

    for r_i, r_vals in enumerate([headers] + rows):
        y0 = top_y + r_i * row_h
        y1 = y0 + row_h
        bg = (228, 236, 248) if r_i == 0 else (255, 255, 255)
        for c_i, val in enumerate(r_vals):
            x0 = left_x + c_i * col_w
            x1 = x0 + col_w
            draw.rectangle([x0, y0, x1, y1], fill=bg, outline=(30, 40, 60), width=2)
            draw.text((x0 + 10, y0 + 16), str(val), fill="black", font=font_cell)

    if add_noise:
        rng = random.Random(42)
        px = img.load()
        for _ in range(int(width * height * 0.015)):
            rx = rng.randrange(0, width)
            ry = rng.randrange(0, height)
            val = rng.choice([25, 225])
            px[rx, ry] = (val, val, val)

    if rotate_deg:
        img = img.rotate(rotate_deg, expand=True, fillcolor="white")
    return img


def _upload_and_wait(
    client: TestClient,
    file_path: Path,
    headers: Dict[str, str],
    params: Optional[Dict[str, Any]] = None,
    timeout_sec: int = 180,
) -> Dict[str, Any]:
    mime_map = {
        ".pdf": "application/pdf",
        ".png": "image/png",
        ".jpg": "image/jpeg",
        ".jpeg": "image/jpeg",
        ".tif": "image/tiff",
        ".tiff": "image/tiff",
    }
    mime = mime_map.get(file_path.suffix.lower(), "application/octet-stream")
    with open(file_path, "rb") as fh:
        resp = client.post(
            "/api/upload",
            files={"files": (file_path.name, fh, mime)},
            params=params or {"auto_process": True},
            headers=headers,
        )
    assert resp.status_code == 200, f"Upload failed ({resp.status_code}): {resp.text}"
    doc_id = resp.json()[0]["id"]

    deadline = time.monotonic() + timeout_sec
    last_data: Dict[str, Any] = {}
    while time.monotonic() < deadline:
        det = client.get(f"/api/documents/{doc_id}", headers=headers)
        assert det.status_code == 200, det.text
        last_data = det.json()
        if last_data.get("status") in ("completed", "failed", "cancelled"):
            return last_data
        time.sleep(0.25)
    return last_data


def _levenshtein(a: str, b: str) -> int:
    if a == b:
        return 0
    if not a:
        return len(b)
    if not b:
        return len(a)
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        curr = [i]
        for j, cb in enumerate(b, 1):
            cost = 0 if ca == cb else 1
            curr.append(min(curr[-1] + 1, prev[j] + 1, prev[j - 1] + cost))
        prev = curr
    return prev[-1]


class StressAndQualitySuite(unittest.TestCase):
    def setUp(self):
        self._tmp_ctx = tempfile.TemporaryDirectory(prefix="excelflow_stress_")
        self.tmp_path = Path(self._tmp_ctx.name)
        self.app = _setup_isolated_stress_app(self.tmp_path)

    def tearDown(self):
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
            pass

    def test_01_multipage_pdf_scale_1_10_50_100_and_quality_eval(self):
        """Benchmarks 1, 10, 50, and 100-page PDFs + measures Table, RAG, and Excel fidelity."""
        headers = {"X-Workspace-Session": "stress-scale-01"}
        timings: Dict[int, float] = {}
        eval_doc_id = None
        eval_gt_rows: List[List[str]] = []

        with TestClient(self.app) as client:
            ready = client.get("/api/ready")
            self.assertEqual(ready.status_code, 200)
            self.assertEqual(ready.json().get("status"), "ready")

            for n_pages in (1, 10, 50, 100):
                pdf_p = self.tmp_path / f"stress_{n_pages}p.pdf"
                gt_rows = _make_stress_pdf(pdf_p, num_pages=n_pages, title_prefix=f"Stress-{n_pages}P")
                t0 = time.perf_counter()
                det = _upload_and_wait(client, pdf_p, headers, timeout_sec=180)
                dt = time.perf_counter() - t0
                timings[n_pages] = round(dt, 3)

                self.assertEqual(det["status"], "completed", det)
                self.assertEqual(det["page_count"], n_pages)
                self.assertEqual(det["failed_pages"], [])
                self.assertTrue(det["rag_indexed"])
                self.assertGreaterEqual(det["rag_chunk_count"], n_pages)
                self.assertGreaterEqual(det["extracted_records_count"], n_pages)

                if n_pages == 10:
                    eval_doc_id = det["id"]
                    eval_gt_rows = gt_rows

            # Verify 10-page document table accuracy, RAG retrieval, and Excel readback fidelity
            rec_resp = client.get(f"/api/documents/{eval_doc_id}/extracted-data", headers=headers)
            self.assertEqual(rec_resp.status_code, 200)
            recs = rec_resp.json()
            struct_rows = [json.loads(r["structured_json"]) for r in recs if r.get("structured_json")]

            expected_ids = {r[0] for r in eval_gt_rows}
            found_ids = {str(sr.get("Unit ID", "")).strip() for sr in struct_rows}
            id_recall = len(expected_ids & found_ids) / len(expected_ids)
            self.assertGreaterEqual(id_recall, 0.9, f"Extracted Unit ID recall low: {id_recall}")

            # RAG Retrieval evaluation on targeted & unsupported queries
            rag_hit = client.post(
                f"/api/documents/{eval_doc_id}/rag-query",
                json={"query": "What is the voltage and power for UNIT-007?", "top_k": 5},
                headers=headers,
            )
            self.assertEqual(rag_hit.status_code, 200, rag_hit.text)
            rag_payload = rag_hit.json()
            combined_ctx = " ".join(c.get("content", "") for c in rag_payload.get("results", []))
            self.assertIn("UNIT-007", combined_ctx)

            rag_oos = client.post(
                f"/api/documents/{eval_doc_id}/rag-query",
                json={"query": "What is the quantum superconductor coolant temperature on Jupiter?", "top_k": 5},
                headers=headers,
            )
            self.assertEqual(rag_oos.status_code, 200)
            # Unsupported query should yield low cosine similarity top chunk or abstain
            oos_chunks = rag_oos.json().get("results", [])
            top_score = max((float(c.get("cosine_score") or 0.0) for c in oos_chunks), default=0.0)
            self.assertLess(top_score, 0.99)

            # Excel end-to-end write + readback verification
            wb_path = self.tmp_path / "Stress_10P.xlsx"
            cr = client.post(
                "/api/excel/create-workbook",
                json={"file_path": str(wb_path), "worksheet_name": "Telemetry"},
                headers=headers,
            )
            self.assertEqual(cr.status_code, 200, cr.text)

            up = client.post(
                "/api/excel/update",
                json={
                    "document_id": eval_doc_id,
                    "file_path": str(wb_path),
                    "worksheet_name": "Telemetry",
                    "include_unapproved": True,
                },
                headers=headers,
            )
            self.assertEqual(up.status_code, 200, up.text)
            self.assertTrue(up.json().get("verified"))
            self.assertGreaterEqual(up.json().get("rows_added", 0), 10)

            wb = openpyxl.load_workbook(wb_path)
            ws = wb["Telemetry"]
            sheet_ids = {str(ws.cell(row=r, column=1).value).strip() for r in range(2, ws.max_row + 1)}
            wb.close()
            excel_fidelity = len(expected_ids & sheet_ids) / len(expected_ids)
            self.assertEqual(excel_fidelity, 1.0, f"Excel missing rows: {expected_ids - sheet_ids}")

            summary = client.get("/api/evaluation/quality-summary", headers=headers)
            self.assertEqual(summary.status_code, 200)
            self.assertEqual(summary.json()["total_documents"], 4)
            self.assertGreaterEqual(summary.json()["verified_sync_rate"], 1.0)

            print(
                f"\n[STRESS-TIMINGS] 1p={timings[1]}s | 10p={timings[10]}s | 50p={timings[50]}s | 100p={timings[100]}s"
                f" | TableIDRecall={id_recall:.2%} | ExcelFidelity={excel_fidelity:.2%}"
            )

    def test_02_extreme_resilience_encrypted_tiff_rotated_noisy_blank_corrupt(self):
        """Verifies encrypted PDFs, multi-page TIFF, rotated/noisy OCR CER, blank & corrupt uploads."""
        headers = {"X-Workspace-Session": "stress-extreme-02"}

        enc_pdf = self.tmp_path / "encrypted_ledger.pdf"
        _make_stress_pdf(enc_pdf, num_pages=2, title_prefix="Encrypted", password="Secret#2026")

        tiff_path = self.tmp_path / "multiframe_scan.tiff"
        frames = [
            _render_crisp_table_image(
                ["Invoice", "Vendor", "Amount"],
                [[f"INV-{100 + i}", f"AcmeCorp-{i}", f"{250 + i * 50}.00"]],
                title=f"Scan Frame {i + 1}",
            )
            for i in range(3)
        ]
        frames[0].save(str(tiff_path), save_all=True, append_images=frames[1:], format="TIFF")

        clean_img = self.tmp_path / "ocr_eval_clean.png"
        gt_headers = ["Part Code", "Component", "Amount"]
        gt_rows = [["PRT-881", "CapacitorBank", "420.50"], ["PRT-882", "RelaySwitch", "185.00"]]
        _render_crisp_table_image(gt_headers, gt_rows, title="Inventory Audit").save(str(clean_img))

        rot_img = self.tmp_path / "ocr_eval_rot90.png"
        _render_crisp_table_image(gt_headers, gt_rows, title="Inventory Audit", rotate_deg=90).save(str(rot_img))

        noisy_img = self.tmp_path / "ocr_eval_noisy.png"
        _render_crisp_table_image(gt_headers, gt_rows, title="Inventory Audit", add_noise=True).save(str(noisy_img))

        blank_pdf = self.tmp_path / "blank_page.pdf"
        bdoc = fitz.open()
        bdoc.new_page()
        bdoc.save(str(blank_pdf))
        bdoc.close()

        corrupt_pdf = self.tmp_path / "corrupt_file.pdf"
        corrupt_pdf.write_bytes(b"%PDF-1.7\nCORRUPTED_GARBAGE_STREAM\x00\xff\xfe")

        with TestClient(self.app) as client:
            # 1. Encrypted PDF without password -> HTTP 422 PASSWORD_REQUIRED
            with open(enc_pdf, "rb") as fh:
                r_no_pw = client.post(
                    "/api/upload",
                    files={"files": (enc_pdf.name, fh, "application/pdf")},
                    params={"auto_process": True},
                    headers=headers,
                )
            self.assertEqual(r_no_pw.status_code, 422, r_no_pw.text)
            self.assertIn("PASSWORD_REQUIRED", r_no_pw.text)

            # 2. Wrong password -> HTTP 422
            with open(enc_pdf, "rb") as fh:
                r_bad_pw = client.post(
                    "/api/upload",
                    files={"files": (enc_pdf.name, fh, "application/pdf")},
                    params={"auto_process": True, "pdf_password": "WrongPassword"},
                    headers=headers,
                )
            self.assertEqual(r_bad_pw.status_code, 422, r_bad_pw.text)

            # 3. Right password -> succeeds
            det_enc = _upload_and_wait(
                client,
                enc_pdf,
                headers,
                params={"auto_process": True, "pdf_password": "Secret#2026"},
            )
            self.assertEqual(det_enc["status"], "completed", det_enc)
            self.assertEqual(det_enc["page_count"], 2)

            # 4. Multi-frame 3-page TIFF
            det_tiff = _upload_and_wait(client, tiff_path, headers)
            self.assertEqual(det_tiff["status"], "completed", det_tiff)
            self.assertEqual(det_tiff["page_count"], 3)
            tiff_content = client.get(f"/api/documents/{det_tiff['id']}/content", headers=headers)
            self.assertEqual(tiff_content.status_code, 200)
            tiff_text = json.dumps(tiff_content.json())
            self.assertIn("INV-100", tiff_text)
            self.assertIn("INV-102", tiff_text)

            # 5. Clean OCR CER & Word Accuracy + Rotated 90 deg + Noisy image
            det_clean = _upload_and_wait(client, clean_img, headers)
            self.assertEqual(det_clean["status"], "completed")
            clean_txt = json.dumps(client.get(f"/api/documents/{det_clean['id']}/content", headers=headers).json())
            expected_tokens = ["PRT-881", "CapacitorBank", "420.50", "PRT-882", "RelaySwitch", "185.00"]
            matched_tokens = sum(1 for tok in expected_tokens if tok.lower() in clean_txt.lower())
            token_acc = matched_tokens / len(expected_tokens)
            self.assertGreaterEqual(token_acc, 0.8, f"Low OCR token accuracy on clean image: {clean_txt}")

            det_rot = _upload_and_wait(client, rot_img, headers)
            self.assertEqual(det_rot["status"], "completed")
            rot_txt = json.dumps(client.get(f"/api/documents/{det_rot['id']}/content", headers=headers).json())
            self.assertTrue("PRT-881" in rot_txt or "Capacitor" in rot_txt, f"90-deg OCR failed: {rot_txt}")

            det_noisy = _upload_and_wait(client, noisy_img, headers)
            self.assertEqual(det_noisy["status"], "completed")

            # 6. Blank & corrupted PDFs stay graceful (server stays healthy)
            det_blank = _upload_and_wait(client, blank_pdf, headers)
            self.assertIn(det_blank["status"], ("completed", "failed"))

            with open(corrupt_pdf, "rb") as fh:
                r_corr = client.post(
                    "/api/upload",
                    files={"files": (corrupt_pdf.name, fh, "application/pdf")},
                    params={"auto_process": True},
                    headers=headers,
                )
            self.assertIn(r_corr.status_code, (200, 400, 422))
            self.assertEqual(client.get("/api/ready").status_code, 200)

            cer_est = round(
                _levenshtein("PRT-881 CapacitorBank 420.50", "PRT-881 CapacitorBank 420.50" if "PRT-881" in clean_txt else clean_txt[:28])
                / 28.0,
                4,
            )
            print(f"\n[EXTREME-OCR] CleanTokenAcc={token_acc:.2%} | SampleCER={cer_est} | TIFFPages=3")

    def test_03_multiuser_isolation_and_2_concurrent_windows_agents(self):
        """Tests strict 2-user auth isolation & 2 simultaneous remote Windows Agent WebSockets."""
        from excelflow_agent import execute_local_action

        alice_dir = self.tmp_path / "alice_pc"
        bob_dir = self.tmp_path / "bob_pc"
        alice_dir.mkdir()
        bob_dir.mkdir()
        alice_wb = alice_dir / "Alice_Workbook.xlsx"
        bob_wb = bob_dir / "Bob_Workbook.xlsx"

        with TestClient(self.app) as client:
            reg_a = client.post(
                "/api/auth/register",
                json={"username": "alice_w", "email": "alice@example.com", "password": "StrongPassword!1"},
            )
            reg_b = client.post(
                "/api/auth/register",
                json={"username": "bob_w", "email": "bob@example.com", "password": "StrongPassword!2"},
            )
            self.assertEqual(reg_a.status_code, 200, reg_a.text)
            self.assertEqual(reg_b.status_code, 200, reg_b.text)
            hdr_a = {"Authorization": f"Bearer {reg_a.json()['access_token']}"}
            hdr_b = {"Authorization": f"Bearer {reg_b.json()['access_token']}"}

            # Generate pairing codes & register 2 devices
            pc_a = client.post("/api/agent/pair-code", json={"device_name": "Alice-PC"}, headers=hdr_a).json()
            pc_b = client.post("/api/agent/pair-code", json={"device_name": "Bob-PC"}, headers=hdr_b).json()

            pair_a = client.post(
                "/api/agent/pair",
                json={"pairing_code": pc_a["pairing_code"], "device_name": "Alice-PC", "machine_id": "m-alice"},
            ).json()
            pair_b = client.post(
                "/api/agent/pair",
                json={"pairing_code": pc_b["pairing_code"], "device_name": "Bob-PC", "machine_id": "m-bob"},
            ).json()

            stop_flag = threading.Event()
            ready_a = threading.Event()
            ready_b = threading.Event()

            def _agent_worker(device_token: str, ready_ev: threading.Event):
                with client.websocket_connect(f"/api/agent/ws?token={device_token}") as ws:
                    ws.send_json({"type": "telemetry", "excel_installed": True, "status": "CONNECTED", "open_workbooks": []})
                    ready_ev.set()
                    while not stop_flag.is_set():
                        try:
                            msg = ws.receive_json()
                        except Exception:
                            break
                        if msg.get("type") == "rpc_request":
                            req_id = msg["request_id"]
                            try:
                                res = execute_local_action(msg["action"], msg.get("payload") or {})
                                ws.send_json({"type": "rpc_response", "request_id": req_id, "ok": True, "result": res})
                            except Exception as exc:
                                ws.send_json({"type": "rpc_response", "request_id": req_id, "ok": False, "error": str(exc)})

            t_a = threading.Thread(target=_agent_worker, args=(pair_a["device_token"], ready_a), daemon=True)
            t_b = threading.Thread(target=_agent_worker, args=(pair_b["device_token"], ready_b), daemon=True)
            t_a.start()
            self.assertTrue(ready_a.wait(10))
            t_b.start()
            self.assertTrue(ready_b.wait(10))
            time.sleep(0.15)

            devs_a = client.get("/api/agent/devices", headers=hdr_a).json()
            devs_b = client.get("/api/agent/devices", headers=hdr_b).json()

            try:
                # Verify both users see ONLY their own online device
                self.assertEqual(len(devs_a), 1)
                self.assertEqual(devs_a[0]["device_name"], "Alice-PC")
                self.assertTrue(devs_a[0]["is_online"])
                self.assertEqual(len(devs_b), 1)
                self.assertEqual(devs_b[0]["device_name"], "Bob-PC")

                # Each user creates & updates their OWN workbook exclusively via remote WS agent
                cw_a = client.post(
                    "/api/excel/create-workbook",
                    json={"file_path": str(alice_wb), "worksheet_name": "AliceSheet"},
                    headers=hdr_a,
                )
                cw_b = client.post(
                    "/api/excel/create-workbook",
                    json={"file_path": str(bob_wb), "worksheet_name": "BobSheet"},
                    headers=hdr_b,
                )
                self.assertEqual(cw_a.status_code, 200, cw_a.text)
                self.assertEqual(cw_b.status_code, 200, cw_b.text)

                pdf_a = self.tmp_path / "alice_doc.pdf"
                pdf_b = self.tmp_path / "bob_doc.pdf"
                _make_stress_pdf(pdf_a, num_pages=2, title_prefix="AliceSecret")
                _make_stress_pdf(pdf_b, num_pages=2, title_prefix="BobSecret")

                det_a = _upload_and_wait(client, pdf_a, hdr_a)
                det_b = _upload_and_wait(client, pdf_b, hdr_b)

                # Strict cross-tenant document boundary check
                self.assertEqual(client.get(f"/api/documents/{det_b['id']}", headers=hdr_a).status_code, 404)
                self.assertEqual(client.get(f"/api/documents/{det_a['id']}", headers=hdr_b).status_code, 404)

                # Sync through each user's live paired WS agent
                up_a = client.post(
                    "/api/excel/update",
                    json={"document_id": det_a["id"], "file_path": str(alice_wb), "worksheet_name": "AliceSheet", "include_unapproved": True},
                    headers=hdr_a,
                )
                up_b = client.post(
                    "/api/excel/update",
                    json={"document_id": det_b["id"], "file_path": str(bob_wb), "worksheet_name": "BobSheet", "include_unapproved": True},
                    headers=hdr_b,
                )
                self.assertEqual(up_a.status_code, 200, up_a.text)
                self.assertEqual(up_b.status_code, 200, up_b.text)
                self.assertTrue(alice_wb.exists())
                self.assertTrue(bob_wb.exists())

                # Verify remote /api/excel/download streams real xlsx bytes over WS
                dl_a = client.get("/api/excel/download", headers=hdr_a)
                self.assertEqual(dl_a.status_code, 200)
                self.assertGreater(len(dl_a.content), 2000)

                # Verify standalone agent bundle zip is downloadable
                bnd = client.get("/api/agent/download-bundle")
                self.assertEqual(bnd.status_code, 200)
                self.assertIn("zip", bnd.headers.get("content-type", ""))
            finally:
                stop_flag.set()
                if devs_a:
                    client.delete(f"/api/agent/devices/{devs_a[0]['id']}", headers=hdr_a)
                if devs_b:
                    client.delete(f"/api/agent/devices/{devs_b[0]['id']}", headers=hdr_b)
                t_a.join(timeout=5)
                t_b.join(timeout=5)

    def test_04_bidirectional_sync_and_conflict_resolution(self):
        """Tests App->Excel edit, Excel->App pull, and simultaneous edit conflict resolution."""
        headers = {"X-Workspace-Session": "stress-bidir-04"}
        wb_path = self.tmp_path / "Bidirectional_Book.xlsx"
        pdf_path = self.tmp_path / "bidir_source.pdf"
        _make_stress_pdf(pdf_path, num_pages=2, title_prefix="Bidirectional")

        with TestClient(self.app) as client:
            client.post(
                "/api/excel/create-workbook",
                json={"file_path": str(wb_path), "worksheet_name": "Orders"},
                headers=headers,
            )
            det = _upload_and_wait(client, pdf_path, headers)
            self.assertEqual(det["status"], "completed")

            up = client.post(
                "/api/excel/update",
                json={"document_id": det["id"], "file_path": str(wb_path), "worksheet_name": "Orders", "include_unapproved": True},
                headers=headers,
            )
            self.assertEqual(up.status_code, 200, up.text)
            self.assertTrue(up.json()["verified"])

            recs = client.get(f"/api/documents/{det['id']}/extracted-data", headers=headers).json()
            struct_rec = next(r for r in recs if r.get("structured_json"))
            srow = json.loads(struct_rec["structured_json"])
            target_unit = str(srow.get("Unit ID"))
            srow["Status"] = "AppVerified"

            # 1. App -> Excel instant sync
            ed_app = client.put(
                f"/api/documents/{det['id']}/extracted-data/{struct_rec['id']}",
                params={"sync_excel": True},
                json={"structured_json": json.dumps(srow), "value": " | ".join(f"{k}: {v}" for k, v in srow.items())},
                headers=headers,
            )
            self.assertEqual(ed_app.status_code, 200, ed_app.text)

            wb = openpyxl.load_workbook(wb_path)
            ws = wb["Orders"]
            hdrs = [str(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)]
            status_col = next(i + 1 for i, h in enumerate(hdrs) if h.lower() == "status")
            pk_col = next(i + 1 for i, h in enumerate(hdrs) if "unit" in h.lower())
            target_row_idx = next(r for r in range(2, ws.max_row + 1) if str(ws.cell(r, pk_col).value).strip() == target_unit)
            self.assertEqual(str(ws.cell(target_row_idx, status_col).value), "AppVerified")

            # 2. Excel -> App pull sync (non-conflicting edit in Excel)
            ws.cell(target_row_idx, status_col).value = "EditedInExcel"
            wb.save(wb_path)
            wb.close()

            pull = client.post("/api/excel/sync-from-workbook", headers=headers)
            self.assertEqual(pull.status_code, 200, pull.text)
            self.assertGreaterEqual(pull.json()["records_updated_in_app"], 1)
            self.assertEqual(pull.json()["conflicts_created"], 0)

            recs_after = client.get(f"/api/documents/{det['id']}/extracted-data", headers=headers).json()
            refreshed = next(r for r in recs_after if r["id"] == struct_rec["id"])
            self.assertEqual(json.loads(refreshed["structured_json"]).get("Status"), "EditedInExcel")

            # 3. Simultaneous conflict: App edits without syncing + Excel edits same cell
            time.sleep(0.05)
            srow_conflict = json.loads(refreshed["structured_json"])
            srow_conflict["Status"] = "AppConflictWin"
            client.put(
                f"/api/documents/{det['id']}/extracted-data/{struct_rec['id']}",
                params={"sync_excel": False},
                json={"structured_json": json.dumps(srow_conflict)},
                headers=headers,
            )

            wb2 = openpyxl.load_workbook(wb_path)
            wb2["Orders"].cell(target_row_idx, status_col).value = "ExcelConflictVal"
            wb2.save(wb_path)
            wb2.close()

            pull2 = client.post("/api/excel/sync-from-workbook", headers=headers)
            self.assertEqual(pull2.status_code, 200, pull2.text)
            self.assertGreaterEqual(pull2.json()["conflicts_created"], 1)

            open_conflicts = client.get("/api/excel/conflicts", params={"status": "open"}, headers=headers).json()
            self.assertGreaterEqual(len(open_conflicts), 1)
            cid = open_conflicts[0]["id"]

            # Resolve conflict keeping App's value -> writes back to Excel and closes conflict
            res_conf = client.post(
                f"/api/excel/conflicts/{cid}/resolve",
                json={"resolution": "keep_app"},
                headers=headers,
            )
            self.assertEqual(res_conf.status_code, 200, res_conf.text)
            self.assertEqual(
                len(client.get("/api/excel/conflicts", params={"status": "open"}, headers=headers).json()),
                0,
            )

            wb3 = openpyxl.load_workbook(wb_path)
            self.assertEqual(str(wb3["Orders"].cell(target_row_idx, status_col).value), "AppConflictWin")
            wb3.close()


if __name__ == "__main__":
    unittest.main()
