"""
End-to-End QA Test Suite for Real-Time Railway Engineering Drawing Understanding,
Track Topology Graph Extraction, Mode A/B Overlay Image API, 11-Category Tables,
Cross-Document Comparison, RAG Chat, 10+ Sheet Excel Export, and Excel Online Sync.

Mandatory Real Test Dataset:
  1. GALGALIA_(GAGA)_EI_SIP_APPROVE_P22_261210_190248.pdf (EI SIP Approved Plan)
  2. media_1797502752353_56213275.pdf (Remodeling of Galgalia Station Yard KIR/Y/9/2023, rot=270)
"""

import asyncio
import datetime as dt
import io
import json
import os
import re
import sys
import tempfile
import urllib.parse as up
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "backend"))

GALGALIA_SIP_PDF = Path(
    r"C:\Users\SHARAN P\.gemini\antigravity\brain\8b200916-9223-43e4-83cb-ac97a9899f23\.user_uploaded\media_1797487564811_4d38bb1a.pdf"
)
GALGALIA_YARD_PDF = Path(
    r"C:\Users\SHARAN P\.gemini\antigravity\brain\8b200916-9223-43e4-83cb-ac97a9899f23\.user_uploaded\media_1797502752353_56213275.pdf"
)

EXPECTED_RAILWAY_SHEETS = [
    "Station Information",
    "Track Details",
    "Signal Details",
    "Route Details",
    "Point Details",
    "Chainage Details",
    "Curve Details",
    "Platform Details",
    "Track Circuits",
    "Extraction Confidence",
    "Level Crossing Information",
    "Signal Aspect Control Chart",
    "Approval Information",
]

EXPECTED_11_TABLE_KEYS = [
    "station_information",
    "track_information",
    "signal_information",
    "route_information",
    "point_information",
    "track_circuit_information",
    "chainage_information",
    "curve_information",
    "platform_information",
    "level_crossing_information",
    "interlocking_information",
]


def test_classification_guards():
    from app.services.document_classifier import DocumentClassifier

    cls = DocumentClassifier()
    r_xlsx = cls.classify(
        "Signal Voltage Current Frequency Report\nRow 1: S12 | 24V | 50Hz",
        filename="Signal_Summary.xlsx",
        file_type="excel",
    )
    assert r_xlsx["domain"] not in ("railway_signalling", "engineering_drawing"), r_xlsx
    assert r_xlsx["category_label"] == "Excel Workbook", r_xlsx

    r_inv = cls.classify(
        "TAX INVOICE\nInvoice No: INV-2026-01\nGSTIN: 19AAAAA0000A1Z5\nSubtotal: 12000\nTotal Amount: 14160",
        filename="vendor_invoice.pdf",
        tables=[{"headers": ["Qty", "Unit Price", "HSN", "Subtotal", "GST"], "rows": [["2", "6000", "8537", "12000", "2160"]]}],
        file_type="pdf",
    )
    assert r_inv["domain"] == "financial_invoice", r_inv

    r_cost = cls.classify(
        "ABSTRACT OF COST ESTIMATION / BILL OF QUANTITIES (BOQ)\nSchedule of Rates\nEstimated Cost: Rs. 45,00,000",
        filename="project_boq_estimate.pdf",
        tables=[{"headers": ["Item No", "Description", "Unit", "Quantity", "Rate", "Amount"], "rows": [["1", "Cable", "M", "500", "120", "60000"]]}],
        file_type="pdf",
    )
    assert r_cost["domain"] == "cost_estimation", r_cost

    r_low = cls.classify("Brief internal memo regarding Thursday meeting room 4B.", filename="memo.pdf", file_type="pdf")
    assert r_low["needs_manual_review"] is True, r_low
    print("[PASS] test_classification_guards")


def test_websocket_endpoint_smoke():
    import subprocess
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmpdir:
        tmp = Path(tmpdir)
        env = os.environ.copy()
        env["DATABASE_URL"] = f"sqlite+aiosqlite:///{(tmp / 'qa_ws.db').as_posix()}"
        env["UPLOAD_DIR"] = str(tmp / "uploads")
        env["OUTPUT_DIR"] = str(tmp / "outputs")
        env["EXCELFLOW_SKIP_WARMUP"] = "1"
        code = (
            "import sys; sys.path.insert(0, r'" + str(ROOT / "backend") + "')\n"
            "from fastapi.testclient import TestClient\nfrom app.main import app\n"
            "with TestClient(app) as c:\n"
            "  with c.websocket_connect('/api/ws/processing/1') as ws:\n"
            "    m = ws.receive_json(); assert m.get('type') == 'initial_state', m\n"
            "    ws.send_text('ping'); assert ws.receive_text() == 'pong'\n"
        )
        res = subprocess.run([sys.executable, "-B", "-c", code], env=env, capture_output=True, text=True, timeout=30)
        assert res.returncode == 0, f"WS check failed:\n{res.stdout}\n{res.stderr}"
        print("[PASS] WebSocket /api/ws/processing/{id} initial_state & heartbeat verified")


async def test_dual_galgalia_railway_graph_e2e():
    assert GALGALIA_SIP_PDF.exists(), f"Missing SIP PDF: {GALGALIA_SIP_PDF}"
    assert GALGALIA_YARD_PDF.exists(), f"Missing Yard PDF: {GALGALIA_YARD_PDF}"

    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmpdir:
        tmp = Path(tmpdir)
        os.environ["DATABASE_URL"] = f"sqlite+aiosqlite:///{(tmp / 'qa_graph.db').as_posix()}"
        os.environ["UPLOAD_DIR"] = str(tmp / "uploads")
        os.environ["OUTPUT_DIR"] = str(tmp / "outputs")
        os.environ["CHROMA_PERSIST_DIR"] = str(tmp / "chroma_db")

        from app.core.config import get_settings
        get_settings.cache_clear()

        import httpx
        import openpyxl
        from httpx import ASGITransport, AsyncClient
        from sqlalchemy import delete, select
        from app.main import app
        from app.core.database import create_tables, async_session_factory, engine
        from app.core.security import encrypt_secret
        from app.models.database_models import Document as DocModel, MicrosoftOAuthConnection
        from app.services.diagram_analyzer import DiagramAnalyzer
        from app.services.extraction import InformationExtractor
        from app.services.excel_online_service import ExcelOnlineService
        from app.services.processing import DocumentProcessor
        from app.services.sync_manager import UnifiedSyncManager

        try:
            await create_tables()
            settings = get_settings()
            settings.upload_path.mkdir(parents=True, exist_ok=True)
            settings.output_path.mkdir(parents=True, exist_ok=True)

            transport = ASGITransport(app=app)
            async with AsyncClient(transport=transport, base_url="http://testserver") as client:
                r_wb = await client.post("/api/excel/auto-connect", json={"open_in_desktop": False})
                assert r_wb.status_code == 200, r_wb.text
                wb_path = Path(r_wb.json()["file_path"])

                # ── PDF 1: GALGALIA EI SIP APPROVED PLAN ─────────────────────────────────────
                r_up1 = await client.post(
                    "/api/upload?auto_process=false",
                    files={"files": ("GALGALIA_(GAGA)_EI_SIP_APPROVE_P22_261210_190248.pdf", GALGALIA_SIP_PDF.read_bytes(), "application/pdf")},
                )
                assert r_up1.status_code == 200, r_up1.text
                doc1_id = int(r_up1.json()[0]["id"])

                proc = DocumentProcessor(DiagramAnalyzer(), InformationExtractor())
                async with async_session_factory() as db1:
                    await proc.process_document(doc1_id, db_session=db1, workbook_path=str(wb_path))
                    await db1.commit()

                # Verify Railway Graph + 11 Tables + Mode A Crisp Image
                r_g1 = await client.get(f"/api/documents/{doc1_id}/railway-graph")
                assert r_g1.status_code == 200, r_g1.text
                g1_res = r_g1.json()
                assert g1_res["available"] is True, g1_res
                g1 = g1_res["graph"]
                assert g1["station_name"] == "GALGALIA"
                assert g1["drawing_number"] == "SIP.NFR.KIR.GAGA.01"
                assert len(g1["nodes"]) >= 40 and len(g1["edges"]) >= 25
                assert g1["validation_summary"]["track_corridors"] >= 3
                assert g1["validation_summary"]["non_connected_crossings"] >= 4
                for tk in EXPECTED_11_TABLE_KEYS:
                    assert tk in g1["categorized_tables"], f"Missing 11-table key '{tk}'"
                assert len(g1["categorized_tables"]["point_information"]) >= 4
                assert len(g1["categorized_tables"]["level_crossing_information"]) == 5

                r_img1 = await client.get(f"/api/documents/{doc1_id}/original-page-image?page=1")
                assert r_img1.status_code == 200 and len(r_img1.content) > 10000
                print(
                    f"[PASS] SIP Graph P1: nodes={len(g1['nodes'])}, edges={len(g1['edges'])}, "
                    f"corridors={g1['validation_summary']['track_corridors']}, turnouts={g1['validation_summary']['turnouts_detected']}, "
                    f"crossings={g1['validation_summary']['non_connected_crossings']}, ModeA PNG={len(r_img1.content)//1024}KB"
                )

                # Verify Local Excel & Download XLSX contain all Section 9 Railway Graph sheets + SIP sheets
                wb_dl = openpyxl.load_workbook(
                    io.BytesIO((await client.get(f"/api/documents/{doc1_id}/export-excel")).content),
                    data_only=True,
                )
                for sname in EXPECTED_RAILWAY_SHEETS:
                    assert sname in wb_dl.sheetnames, f"Missing sheet '{sname}' in {wb_dl.sheetnames}"
                wb_dl.close()
                print(f"[PASS] Download XLSX verified with all {len(EXPECTED_RAILWAY_SHEETS)} railway worksheets")

                # Verify Stateful Microsoft Excel Online Multi-Sheet Sync & Read-Back Verification
                online_sheets = {"Existing_Client_Log": [["LogID", "Status"], ["1", "KEPT_INTACT"]]}
                online_tables = {}

                def _col_idx(letters: str) -> int:
                    res = 0
                    for ch in letters.upper():
                        res = res * 26 + (ord(ch) - 64)
                    return res - 1

                def _parse_rng(rng: str):
                    m = re.fullmatch(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", rng.strip(), re.I)
                    return int(m.group(2)) - 1, _col_idx(m.group(1)), int(m.group(4)) - 1, _col_idx(m.group(3))

                class StatefulGraphTransport(httpx.AsyncBaseTransport):
                    async def handle_async_request(self, request: httpx.Request) -> httpx.Response:
                        path = request.url.path
                        body = json.loads(request.content.decode("utf-8")) if request.content else {}
                        if request.method == "POST" and path.endswith("/workbook/createSession"):
                            return httpx.Response(201, json={"id": "sess-rw-graph"})
                        if request.method == "POST" and path.endswith("/workbook/closeSession"):
                            return httpx.Response(204)
                        if request.method == "GET" and path.endswith("/workbook/worksheets"):
                            return httpx.Response(200, json={"value": [{"name": k} for k in online_sheets.keys()]})
                        if request.method == "POST" and path.endswith("/workbook/worksheets/add"):
                            online_sheets.setdefault(body["name"], [])
                            return httpx.Response(201, json={"name": body["name"]})
                        m_ws = re.search(r"/workbook/worksheets\('([^']+)'\)(/.*)", path)
                        if m_ws:
                            sname = up.unquote(m_ws.group(1)).replace("''", "'")
                            tail = m_ws.group(2)
                            grid = online_sheets.setdefault(sname, [])
                            if tail.startswith("/usedRange"):
                                if not grid:
                                    return httpx.Response(200, json={"values": [], "formulas": [], "rowIndex": 0, "rowCount": 0, "address": f"{sname}!A1"})
                                return httpx.Response(200, json={"values": grid, "formulas": grid, "rowIndex": 0, "rowCount": len(grid), "address": f"{sname}!A1"})
                            if tail == "/tables":
                                return httpx.Response(200, json={"value": [{"id": t, "name": t} for t in online_tables.get(sname, [])]})
                            if tail == "/tables/add":
                                tid = f"tbl_{len(online_tables) + 1}"
                                online_tables.setdefault(sname, []).append(tid)
                                return httpx.Response(201, json={"id": tid, "name": tid})
                            m_rng = re.match(r"/range\(address='([^']+)'\)(.*)", tail)
                            if m_rng:
                                r0, c0, r1, c1 = _parse_rng(m_rng.group(1))
                                if m_rng.group(2):
                                    return httpx.Response(200, json={})
                                if request.method == "PATCH":
                                    vals = body.get("values") or []
                                    while len(grid) <= r1:
                                        grid.append([])
                                    for ri in range(r1 - r0 + 1):
                                        row_ref = grid[r0 + ri]
                                        while len(row_ref) <= c1:
                                            row_ref.append("")
                                        src_row = vals[ri] if ri < len(vals) else []
                                        for ci in range(c1 - c0 + 1):
                                            row_ref[c0 + ci] = src_row[ci] if ci < len(src_row) else ""
                                    return httpx.Response(200, json={"values": vals})
                                if request.method == "GET":
                                    out = [
                                        [grid[ri][ci] if ci < len(grid[ri]) else "" for ci in range(c0, c1 + 1)]
                                        if ri < len(grid) else [""] * (c1 - c0 + 1)
                                        for ri in range(r0, r1 + 1)
                                    ]
                                    return httpx.Response(200, json={"values": out})
                            if tail.startswith("/freezePanes"):
                                return httpx.Response(200, json={})
                        m_tbl_add = re.search(r"/workbook/tables/([^/]+)/rows/add", path)
                        if m_tbl_add and request.method == "POST":
                            for sk, tbls in online_tables.items():
                                if m_tbl_add.group(1) in tbls:
                                    online_sheets[sk].extend(body.get("values") or [])
                                    break
                            return httpx.Response(201, json={"index": len(body.get("values") or [])})
                        return httpx.Response(404, json={"error": {"message": f"Unhandled {path}"}})

                async with async_session_factory() as dbs:
                    doc_obj = (await dbs.execute(select(DocModel).where(DocModel.id == doc1_id))).scalar_one()
                    dbs.add(MicrosoftOAuthConnection(
                        session_id=doc_obj.session_id,
                        microsoft_user_email="tester@railway.example",
                        selected_drive_id="drv-1",
                        selected_item_id="wb-1",
                        selected_workbook_name="Galgalia_Online.xlsx",
                        selected_worksheet_name="Extracted_Data",
                        encrypted_access_token=encrypt_secret("tok"),
                        encrypted_refresh_token=encrypt_secret("ref"),
                        token_expires_at=dt.datetime.now(dt.timezone.utc) + dt.timedelta(hours=1),
                        is_connected=True,
                    ))
                    await dbs.commit()

                async with async_session_factory() as dbs2:
                    sync_res = await UnifiedSyncManager(online_service=ExcelOnlineService(transport=StatefulGraphTransport())).sync_document(
                        dbs2, document_id=doc1_id, session_id=doc_obj.session_id, destinations=["online"], force=True
                    )
                    ol_res = (sync_res.get("destinations") or {}).get("online") or {}
                    assert ol_res.get("status") == "SYNCED" and ol_res.get("verified") is True, ol_res
                for sname in EXPECTED_RAILWAY_SHEETS:
                    assert sname in online_sheets, f"Online missing '{sname}'"
                assert online_sheets["Existing_Client_Log"][1] == ["1", "KEPT_INTACT"]
                print(f"[PASS] Excel Online {len(EXPECTED_RAILWAY_SHEETS)}-sheet sync verified: rows_synced={ol_res['rows_synced']}")

                # Remove mock OAuth connection cleanly before PDF #2 so no offline 403 network attempt runs
                async with async_session_factory() as dbs3:
                    await dbs3.execute(delete(MicrosoftOAuthConnection))
                    await dbs3.commit()

                # ── PDF 2: REMODELING OF GALGALIA STATION YARD (KIR/Y/9/2023, rot=270) ───────
                r_up2 = await client.post(
                    "/api/upload?auto_process=false",
                    files={"files": ("GALGALIA_STATION_YARD_KIR_Y_9_2023.pdf", GALGALIA_YARD_PDF.read_bytes(), "application/pdf")},
                )
                assert r_up2.status_code == 200, r_up2.text
                doc2_id = int(r_up2.json()[0]["id"])
                async with async_session_factory() as db2:
                    await proc.process_document(doc2_id, db_session=db2, workbook_path=str(wb_path))
                    await db2.commit()

                r_g2 = await client.get(f"/api/documents/{doc2_id}/railway-graph")
                assert r_g2.status_code == 200, r_g2.text
                g2 = r_g2.json()["graph"]
                assert g2["station_name"] == "GALGALIA"
                assert "KIR/Y/9/2023" in g2["drawing_number"], g2["drawing_number"]
                assert len(g2["categorized_tables"]["curve_information"]) >= 12
                assert len(g2["categorized_tables"]["level_crossing_information"]) == 5
                assert g2["validation_summary"]["approvals"] >= 10
                print(
                    f"[PASS] Yard Remodeling Graph P2: Plan={g2['drawing_number']}, "
                    f"Curves={len(g2['categorized_tables']['curve_information'])}, Approvals={g2['validation_summary']['approvals']}"
                )

                # ── Cross-Document Comparison & Grounded Railway RAG Queries ──────────────────
                r_cmp = await client.post("/api/railway-graph/compare", json={"doc_id_a": doc1_id, "doc_id_b": doc2_id})
                assert r_cmp.status_code == 200, r_cmp.text
                cmp_data = r_cmp.json()
                assert cmp_data["total_shared_components"] >= 8, cmp_data
                shared_lcs = cmp_data["categories"]["level_crossings"]["shared"]
                assert {"SK/246", "SK/247", "SK/248", "SK/250", "SK/252"}.issubset(set(shared_lcs)), shared_lcs
                print(f"[PASS] Cross-Doc Comparison verified: {cmp_data['total_shared_components']} shared components (LCs={shared_lcs})")

                for q_text, cross_flag, expected_terms in [
                    ("Show all UP signals.", False, ("S3", "S35")),
                    ("Show all DOWN signals.", False, ("S46", "S12")),
                    ("Identify the available railway lines.", False, ("MAIN LINE", "LOOP LINE")),
                    ("Find all extracted point references.", False, ("101", "106")),
                    ("Show all identified curves.", True, ("CURVE NO", "R=")),
                    ("Compare the station remodeling plan with the EI SIP plan.", True, ("GALGALIA", "SIGNAL")),
                ]:
                    rq = await client.post(
                        f"/api/documents/{doc1_id}/rag-query",
                        json={"query": q_text, "top_k": 5, "cross_document": cross_flag},
                    )
                    assert rq.status_code == 200, rq.text
                    res_q = rq.json()
                    blob = (str(res_q.get("answer") or "") + " " + " ".join(h.get("content", "") for h in res_q.get("results", []))).upper()
                    assert any(t.upper() in blob for t in expected_terms), f"Query '{q_text}' missed {expected_terms} in {blob[:300]}"
                print("[PASS] All 6 Railway Graph & Cross-Document RAG queries verified!")

                # ── Verify real-time stage persistence & tenant isolation on Railway Graph APIs ──
                from app.models.database_models import ProcessingLog
                async with async_session_factory() as db_logs:
                    stages = (
                        await db_logs.execute(
                            select(ProcessingLog.stage).where(ProcessingLog.document_id == doc1_id)
                        )
                    ).scalars().all()
                    for req_stage in ("vector_extraction", "component_detection", "graph_construction"):
                        assert req_stage in stages, f"Missing persisted stage '{req_stage}' in {stages}"

                async with httpx.AsyncClient(
                    transport=httpx.ASGITransport(app=app),
                    base_url="http://testserver",
                ) as other_client:
                    r_iso_g = await other_client.get(f"/api/documents/{doc1_id}/railway-graph")
                    r_iso_img = await other_client.get(f"/api/documents/{doc1_id}/original-page-image?page=1")
                    r_iso_cmp = await other_client.post(
                        "/api/railway-graph/compare",
                        json={"doc_id_a": doc1_id, "doc_id_b": doc2_id},
                    )
                    assert r_iso_g.status_code == 404, f"Expected 404 cross-tenant graph, got {r_iso_g.status_code}"
                    assert r_iso_img.status_code == 404, f"Expected 404 cross-tenant image, got {r_iso_img.status_code}"
                    assert r_iso_cmp.status_code == 404, f"Expected 404 cross-tenant compare, got {r_iso_cmp.status_code}"
                print("[PASS] Cross-tenant session isolation (404) verified on all 3 railway-graph endpoints!")
        finally:
            await engine.dispose()


if __name__ == "__main__":
    test_classification_guards()
    test_websocket_endpoint_smoke()
    asyncio.run(test_dual_galgalia_railway_graph_e2e())
    print("\nALL RAILWAY GRAPH E2E TESTS PASSED!")
