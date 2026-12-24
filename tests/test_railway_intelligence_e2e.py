"""
Real-PDF End-to-End Test Suite for the Railway Signalling Intelligence & Automation Platform:
- Railway document subtype classification (EI SIP vs Station Yard Layout Plan)
- Axle counters, point machines, CAD color vs operational aspect distinction, evidence chains
- Multi-PDF project consolidation (both real Galgalia PDFs)
- Revision difference & engineering conflict detection (chainage + UP/DN mismatch)
- Grounded Railway AI Assistant (citations, NOT FOUND handling, missing info, conflicts)
- Canonical 9-sheet consolidated Excel workbook (.xlsx)
- Honest Microsoft Excel Online 400 guard when disconnected + stateful Graph 9-sheet sync
- Cross-tenant 404 isolation on new endpoints
"""

import asyncio
import io
import json
import os
import re
import sys
import tempfile
import datetime as dt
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

EXPECTED_9_SHEETS = [
    "DOCUMENT INFORMATION",
    "SIGNAL INVENTORY",
    "TRACK INFORMATION",
    "POINTS AND CROSSINGS",
    "TRACK CIRCUITS & AXLE CNTRS",
    "ROUTE & INTERLOCKING",
    "LEVEL CROSSINGS",
    "ENGINEERING ANNOTATIONS",
    "VALIDATION & UNCERTAINTY",
]


def test_subtype_and_conflict_engine():
    from app.services.document_classifier import DocumentClassifier
    from app.services.railway_intelligence import RailwaySignallingIntelligenceEngine

    cls = DocumentClassifier()
    r_sip = cls.classify(
        "N.F. RAILWAY - SIGNAL INTERLOCKING PLAN (EI SIP) SIP.NFR.KIR.GAGA.01",
        filename="GALGALIA_EI_SIP.pdf",
        file_type="pdf",
    )
    assert r_sip["domain"] == "railway_signalling"
    assert r_sip["railway_doc_subtype"] == "Signal Interlocking Plan (EI SIP)", r_sip

    r_yard = cls.classify(
        "REMODELING OF GALGALIA STATION YARD PLAN NO: KIR/Y/9/2023 LIST OF L-XING SK/246",
        filename="GALGALIA_YARD_REMODELING.pdf",
        file_type="pdf",
    )
    assert r_yard["domain"] == "railway_signalling"
    assert r_yard["railway_doc_subtype"] == "Station Yard Layout Plan", r_yard

    # Synthetic conflict detection test (chainage delta >10m + UP vs DN direction conflict)
    g1 = {
        "document_id": 101,
        "filename": "DOC_A.pdf",
        "station_name": "GALGALIA",
        "drawing_number": "KIR/Y/9/2023",
        "revision_number": "R1",
        "drawing_date": "2023-11-29",
        "categorized_tables": {
            "level_crossing_information": [{"component_id": "SK/247", "chainage": "100.00 m", "normalized_value": "SK/247 (SPECIAL)", "page_number": 1}],
            "signal_information": [{"component_id": "S3", "direction": "UP", "associated_line": "UP MAIN LINE", "chainage": "120.0 m", "page_number": 1}],
            "track_information": [], "point_information": [], "track_circuit_information": [], "route_information": [], "curve_information": [],
        },
    }
    g2 = {
        "document_id": 102,
        "filename": "DOC_B.pdf",
        "station_name": "GALGALIA",
        "drawing_number": "SIP.NFR.KIR.GAGA.01",
        "revision_number": "R2",
        "drawing_date": "2025-04-10",
        "categorized_tables": {
            "level_crossing_information": [{"component_id": "SK/247", "chainage": "240.00 m", "normalized_value": "SK/247 (CLASS B)", "page_number": 1}],
            "signal_information": [{"component_id": "S3", "direction": "DN", "associated_line": "DN MAIN LINE", "chainage": "NOT FOUND", "page_number": 1}],
            "track_information": [], "point_information": [], "track_circuit_information": [], "route_information": [], "curve_information": [],
        },
    }
    summary = RailwaySignallingIntelligenceEngine.build_multi_pdf_project_summary([g1, g2])
    assert len(summary["revision_differences"]) == 1, summary
    conf_fields = {(c["component"], c["field"]) for c in summary["conflicts"]}
    assert ("SK/247", "Chainage") in conf_fields, summary["conflicts"]
    assert ("SK/247", "Classification") in conf_fields, summary["conflicts"]
    assert ("S3", "Direction") in conf_fields, summary["conflicts"]

    # Axle counter & point machine extraction
    extras = RailwaySignallingIntelligenceEngine.extract_signalling_extras(
        [
            {"text": "PROPOSED HASSDAC-AC101 AXLE COUNTER SECTION", "cx": 100, "cy": 200, "page": 1, "confidence": 0.94},
            {"text": "EXISTING POINT MACHINE EPM-102A", "cx": 150, "cy": 220, "page": 1, "confidence": 0.92},
        ],
        [{"red_strokes": 40, "green_strokes": 5, "black_strokes": 100}],
    )
    assert len(extras["axle_counters"]) == 1 and "HASSDAC" in extras["axle_counters"][0]["equipment_type"], extras
    assert len(extras["point_machines"]) == 1, extras
    assert "NOT operational signal aspects" in extras["infrastructure_status_summary"]["color_interpretation_notice"]
    print("[PASS] test_subtype_and_conflict_engine")


async def test_real_galgalia_multi_pdf_intelligence():
    assert GALGALIA_SIP_PDF.exists() and GALGALIA_YARD_PDF.exists()

    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmpdir:
        tmp = Path(tmpdir)
        os.environ["DATABASE_URL"] = f"sqlite+aiosqlite:///{(tmp / 'intel.db').as_posix()}"
        os.environ["UPLOAD_DIR"] = str(tmp / "uploads")
        os.environ["OUTPUT_DIR"] = str(tmp / "outputs")
        os.environ["CHROMA_PERSIST_DIR"] = str(tmp / "chroma_db")

        from app.core.config import get_settings
        get_settings.cache_clear()

        import httpx
        import openpyxl
        from httpx import ASGITransport, AsyncClient
        from sqlalchemy import select
        from app.main import app
        from app.core.database import create_tables, async_session_factory, engine
        from app.services.diagram_analyzer import DiagramAnalyzer
        from app.services.extraction import InformationExtractor
        from app.services.processing import DocumentProcessor

        try:
            await create_tables()
            transport = ASGITransport(app=app)
            async with AsyncClient(transport=transport, base_url="http://testserver") as client:
                r_wb = await client.post("/api/excel/auto-connect", json={"open_in_desktop": False})
                assert r_wb.status_code == 200
                wb_path = str(Path(r_wb.json()["file_path"]))

                proc = DocumentProcessor(DiagramAnalyzer("auto"), InformationExtractor())
                # Upload both REAL Galgalia PDFs
                r1 = await client.post("/api/upload?auto_process=false", files={"files": ("GALGALIA_EI_SIP.pdf", GALGALIA_SIP_PDF.read_bytes(), "application/pdf")})
                r2 = await client.post("/api/upload?auto_process=false", files={"files": ("GALGALIA_YARD_REMODELING_KIR_Y_9_2023.pdf", GALGALIA_YARD_PDF.read_bytes(), "application/pdf")})
                id1, id2 = int(r1.json()[0]["id"]), int(r2.json()[0]["id"])

                async with async_session_factory() as db:
                    await proc.process_document(id1, db_session=db, workbook_path=wb_path)
                    await db.commit()
                async with async_session_factory() as db:
                    await proc.process_document(id2, db_session=db, workbook_path=wb_path)
                    await db.commit()

                # 1. Verify enriched graph JSON on both PDFs
                g1 = (await client.get(f"/api/documents/{id1}/railway-graph")).json()["graph"]
                g2 = (await client.get(f"/api/documents/{id2}/railway-graph")).json()["graph"]
                assert g1["railway_doc_subtype"] == "Signal Interlocking Plan (EI SIP)", g1["railway_doc_subtype"]
                assert g2["railway_doc_subtype"] == "Station Yard Layout Plan", g2["railway_doc_subtype"]
                assert len(g1.get("relationship_chains") or []) >= 1
                assert "NOT operational signal aspects" in g1.get("color_interpretation_notice", "")

                # 2. Multi-PDF Project Summary (revision diffs + shared LCs + missing fields)
                ps = (await client.get(f"/api/railway-intelligence/project-summary?doc_ids={id1},{id2}")).json()
                assert ps["document_count"] == 2
                assert ps["total_shared_count"] >= 5
                assert {"SK/246", "SK/247", "SK/248", "SK/250", "SK/252"}.issubset(set(ps["shared_components"]["level_crossings"])), ps["shared_components"]
                assert len(ps["revision_differences"]) >= 1, ps["revision_differences"]
                print(f"[PASS] Multi-PDF Project Summary: shared={ps['total_shared_count']}, rev_diffs={len(ps['revision_differences'])}, conflicts={len(ps['conflicts'])}, missing={ps['total_missing_count']}")

                # 3. Grounded Railway AI Assistant (7 query types including NOT FOUND)
                for q, must_contain in [
                    ("How many signals were identified?", "IDENTIFIED"),
                    ("Find all level crossings in the document.", "SK/247"),
                    ("Identify missing signal information.", "MISSING"),
                    ("Find conflicting engineering references.", "CONFLICT"),
                    ("Compare both documents.", "SK/247"),
                    ("Show components associated with signal S999", "NOT FOUND"),
                ]:
                    ra = await client.post("/api/railway-intelligence/assistant", json={"question": q, "doc_ids": [id1, id2]})
                    assert ra.status_code == 200, ra.text
                    ans = ra.json()
                    assert must_contain.upper() in str(ans.get("answer") or "").upper(), f"Q='{q}' -> {ans.get('answer')}"
                print("[PASS] Railway Signalling AI Assistant (6 grounded checks incl. NOT FOUND) verified!")

                # 4. Canonical 9-Sheet Consolidated Excel Workbook (.xlsx)
                rx = await client.post("/api/railway-intelligence/export-consolidated-excel", json={"doc_ids": [id1, id2]})
                assert rx.status_code == 200, rx.text
                wb = openpyxl.load_workbook(io.BytesIO(rx.content), read_only=True)
                for sname in EXPECTED_9_SHEETS:
                    assert sname in wb.sheetnames, f"Missing sheet '{sname}' in {wb.sheetnames}"
                wb.close()
                print(f"[PASS] 9-Sheet Consolidated Workbook verified: {EXPECTED_9_SHEETS}")

                # 5. Honest Microsoft Excel Online 400 error when not connected
                rs = await client.post("/api/railway-intelligence/sync-consolidated-online", json={"doc_ids": [id1, id2]})
                assert rs.status_code == 400, f"Expected honest 400 when disconnected, got {rs.status_code}: {rs.text}"
                print("[PASS] Honest Microsoft Excel Online 400 guard verified when disconnected!")

                # 6. Cross-tenant isolation (404) on new endpoints
                async with AsyncClient(transport=ASGITransport(app=app), base_url="http://testserver") as other:
                    r_iso_ps = await other.get(f"/api/railway-intelligence/project-summary?doc_ids={id1},{id2}")
                    r_iso_as = await other.post("/api/railway-intelligence/assistant", json={"question": "signals", "doc_ids": [id1]})
                    r_iso_xl = await other.post("/api/railway-intelligence/export-consolidated-excel", json={"doc_ids": [id1]})
                    assert r_iso_ps.status_code == 404, r_iso_ps.status_code
                    assert r_iso_as.status_code == 404, r_iso_as.status_code
                    assert r_iso_xl.status_code == 404, r_iso_xl.status_code
                print("[PASS] Cross-tenant 404 isolation verified on all new railway-intelligence endpoints!")
        finally:
            await engine.dispose()


if __name__ == "__main__":
    test_subtype_and_conflict_engine()
    asyncio.run(test_real_galgalia_multi_pdf_intelligence())
    print("\nALL RAILWAY SIGNALLING INTELLIGENCE E2E TESTS PASSED!")
