"""
End-to-End QA Test Suite for Multimodal Engineering Drawing & Railway Signalling Intelligence.
Tests:
  1. Intelligent 10-category document classification & anti-misclassification guards
  2. Real end-to-end upload (/api/upload) -> DocumentProcessor -> DB -> 10-Sheet Excel ->
     Download XLSX (/api/documents/{id}/export) -> RAG Q&A (/api/documents/{id}/rag-query)
     using the ACTUAL Galgalia railway signalling interlocking plan PDF:
     GALGALIA_(GAGA)_EI_SIP_APPROVE_P22_261210_190248.pdf
"""

import asyncio
import io
import os
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "backend"))

GALGALIA_PDF = Path(
    r"C:\Users\SHARAN P\.gemini\antigravity\brain\8b200916-9223-43e4-83cb-ac97a9899f23\.user_uploaded\media_1797487564811_4d38bb1a.pdf"
)

EXPECTED_10_SHEETS = [
    "Document Overview",
    "Signal Information",
    "Track Information",
    "Level Crossing Information",
    "Signal Aspect Control Chart",
    "Route Information",
    "Engineering Measurements",
    "Approval Information",
    "Annotations and Extracted Text",
    "Verification Confidence Report",
]


def test_classification_guards():
    from app.services.document_classifier import DocumentClassifier

    cls = DocumentClassifier()

    # 1. Excel workbook must NEVER be classified as railway signalling or engineering drawing
    r_xlsx = cls.classify(
        "Signal Voltage Current Frequency Report\nRow 1: S12 | 24V | 50Hz",
        filename="Signal_Summary.xlsx",
        file_type="excel",
    )
    assert r_xlsx["domain"] not in ("railway_signalling", "engineering_drawing"), r_xlsx
    assert r_xlsx["category_label"] == "Excel Workbook", r_xlsx

    # 2. Invoice PDF must NOT become engineering drawing
    r_inv = cls.classify(
        "TAX INVOICE\nInvoice No: INV-2026-01\nGSTIN: 19AAAAA0000A1Z5\nSubtotal: 12000\nTotal Amount: 14160",
        filename="vendor_invoice.pdf",
        tables=[{"headers": ["Qty", "Unit Price", "HSN", "Subtotal", "GST"], "rows": [["2", "6000", "8537", "12000", "2160"]]}],
        file_type="pdf",
    )
    assert r_inv["domain"] == "financial_invoice", r_inv

    # 3. Cost Estimation PDF
    r_cost = cls.classify(
        "ABSTRACT OF COST ESTIMATION / BILL OF QUANTITIES (BOQ)\nSchedule of Rates\nEstimated Cost: Rs. 45,00,000",
        filename="project_boq_estimate.pdf",
        tables=[{"headers": ["Item No", "Description", "Unit", "Quantity", "Rate", "Amount"], "rows": [["1", "Cable", "M", "500", "120", "60000"]]}],
        file_type="pdf",
    )
    assert r_cost["domain"] == "cost_estimation", r_cost

    # 4. General low-confidence input flags needs_manual_review instead of silent confident classification
    r_low = cls.classify("Brief internal memo regarding Thursday meeting room 4B.", filename="memo.pdf", file_type="pdf")
    assert r_low["needs_manual_review"] is True, r_low

    print("[PASS] test_classification_guards")


async def test_galgalia_full_pipeline():
    assert GALGALIA_PDF.exists(), f"Missing real test file: {GALGALIA_PDF}"

    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmpdir:
        tmp = Path(tmpdir)
        os.environ["DATABASE_URL"] = f"sqlite+aiosqlite:///{(tmp / 'qa_test.db').as_posix()}"
        os.environ["UPLOAD_DIR"] = str(tmp / "uploads")
        os.environ["OUTPUT_DIR"] = str(tmp / "outputs")
        os.environ["CHROMA_PERSIST_DIR"] = str(tmp / "chroma_db")

        from app.core.config import get_settings
        get_settings.cache_clear()

        import openpyxl
        from httpx import ASGITransport, AsyncClient
        from app.main import app
        from app.core.database import create_tables, async_session_factory, engine
        from app.services.diagram_analyzer import DiagramAnalyzer
        from app.services.extraction import InformationExtractor
        from app.services.processing import DocumentProcessor

        try:
            await create_tables()
            settings = get_settings()
            settings.upload_path.mkdir(parents=True, exist_ok=True)
            settings.output_path.mkdir(parents=True, exist_ok=True)

            transport = ASGITransport(app=app)
            async with AsyncClient(transport=transport, base_url="http://testserver") as client:
                # 1. Connect isolated session auto-workbook
                r_wb = await client.post("/api/excel/auto-connect", json={"open_in_desktop": False})
                assert r_wb.status_code == 200, r_wb.text
                wb_path = Path(r_wb.json()["file_path"])

                # 2. Upload actual Galgalia railway signalling interlocking plan PDF (auto_process=false)
                pdf_bytes = GALGALIA_PDF.read_bytes()
                r_up = await client.post(
                    "/api/upload?auto_process=false",
                    files={"files": ("GALGALIA_(GAGA)_EI_SIP_APPROVE_P22_261210_190248.pdf", pdf_bytes, "application/pdf")},
                )
                assert r_up.status_code == 200, r_up.text
                doc_id = int(r_up.json()[0]["id"])

                # 3. Execute real DocumentProcessor pipeline
                proc = DocumentProcessor(DiagramAnalyzer(), InformationExtractor())
                async with async_session_factory() as proc_db:
                    await proc.process_document(
                        doc_id,
                        db_session=proc_db,
                        workbook_path=str(wb_path),
                    )
                    await proc_db.commit()

                # 4. Document details & Classification
                r_det = await client.get(f"/api/documents/{doc_id}")
                assert r_det.status_code == 200, r_det.text
                det = r_det.json()
                assert det["status"] == "completed", det
                assert det["domain"] == "railway_signalling", det
                assert det["domain_confidence"] >= 0.90, det
                assert det["rag_indexed"] is True and det["rag_chunk_count"] >= 8, det
                assert det["engineering_summary"] is not None, det
                assert det["engineering_summary"]["overview"]["railway_station_name"] == "GALGALIA", det["engineering_summary"]
                assert det["engineering_summary"]["overview"]["drawing_number"] == "SIP.NFR.KIR.GAGA.01", det["engineering_summary"]
                print(f"[PASS] Document classification & summary: {det['classification_summary']}")

                # 5. Engineering insights endpoint
                r_eng = await client.get(f"/api/documents/{doc_id}/engineering-insights")
                assert r_eng.status_code == 200, r_eng.text
                eng_data = r_eng.json()
                assert eng_data["available"] is True, eng_data
                eng = eng_data["report"]
                lc_nums = {lc["lc_number"] for lc in eng["level_crossings"]}
                assert {"SK/246", "SK/247", "SK/248", "SK/250", "SK/252"}.issubset(lc_nums), lc_nums
                assert len(eng["approvals"]) == 9, f"Expected 9 digital signatories, got {len(eng['approvals'])}"
                assert len(eng["aspect_charts"]) == 10, f"Expected 10 UP/DN chart rows, got {len(eng['aspect_charts'])}"
                assert len(eng["signals"]) >= 25, len(eng["signals"])
                assert len(eng["routes"]) >= 25, len(eng["routes"])
                print(
                    f"[PASS] Engineering insights: LCs={sorted(lc_nums)}, Approvals={len(eng['approvals'])}, "
                    f"AspectRows={len(eng['aspect_charts'])}, Signals={len(eng['signals'])}, Routes={len(eng['routes'])}"
                )

                # 6. Verify RAG Q&A across all mandatory prompt queries
                rag_queries = [
                    ("What is the drawing title?", ("SIGNAL INTERLOCKING PLAN", "SIP.NFR.KIR.GAGA.01")),
                    ("List all detected level-crossing references.", ("SK/246", "SK/247", "SK/250", "SK/252")),
                    ("Find the signal aspect control chart.", ("Signal Aspect Control Chart", "S35", "S46")),
                    ("Show the chainage references.", ("43.", "CH")),
                    ("Find approval information.", ("GOVIND RAM HINDONIA", "CSTE")),
                    ("Which page contains the route information?", ("Page 1", "Route")),
                ]
                for q_text, must_contain_any in rag_queries:
                    r_q = await client.post(f"/api/documents/{doc_id}/rag-query", json={"query": q_text, "top_k": 5})
                    assert r_q.status_code == 200, r_q.text
                    q_res = r_q.json()
                    hits_list = q_res.get("results") or q_res.get("hits") or []
                    hits_blob = " ".join(
                        f"{h.get('content', '')} Page {h.get('page_number', '')}" for h in hits_list
                    )
                    combined_ans = f"{q_res.get('answer', '')} {q_res.get('synthesized_answer', '')} {hits_blob}".upper()
                    assert any(tok.upper() in combined_ans for tok in must_contain_any), (
                        f"RAG query '{q_text}' missed {must_contain_any} in keys={list(q_res.keys())}: {combined_ans[:400]}"
                    )
                print("[PASS] All 6 Engineering RAG queries returned page-grounded evidence")

                # 7. Verify Master Local Excel Workbook contains all 10 Engineering Worksheets
                wb_master = openpyxl.load_workbook(str(wb_path), data_only=True)
                for sname in EXPECTED_10_SHEETS:
                    assert sname in wb_master.sheetnames, f"Missing sheet '{sname}' in {wb_master.sheetnames}"
                    ws = wb_master[sname]
                    assert ws.max_row >= 6, f"Sheet '{sname}' unexpectedly sparse (max_row={ws.max_row})"
                assert wb_master["Level Crossing Information"].max_row == 6
                assert wb_master["Approval Information"].max_row == 10
                assert wb_master["Signal Aspect Control Chart"].max_row == 11
                wb_master.close()
                print("[PASS] Master Excel workbook verified with all 10 populated worksheets")

                # 8. Verify Download XLSX APIs return clean 10-sheet bytes too
                r_dl = await client.get(f"/api/documents/{doc_id}/export-excel")
                assert r_dl.status_code == 200, r_dl.text
                wb_dl = openpyxl.load_workbook(io.BytesIO(r_dl.content), data_only=True)
                for sname in EXPECTED_10_SHEETS:
                    assert sname in wb_dl.sheetnames, f"Download XLSX missing '{sname}': {wb_dl.sheetnames}"
                wb_dl.close()
                print("[PASS] Download XLSX endpoint (/export-excel) verified with all 10 engineering worksheets")

                r_dl2 = await client.get(f"/api/documents/export-dataset?doc_ids={doc_id}&format=xlsx")
                assert r_dl2.status_code == 200, r_dl2.text
                wb_dl2 = openpyxl.load_workbook(io.BytesIO(r_dl2.content), data_only=True)
                for sname in EXPECTED_10_SHEETS:
                    assert sname in wb_dl2.sheetnames, f"Export dataset XLSX missing '{sname}': {wb_dl2.sheetnames}"
                wb_dl2.close()
                print("[PASS] Export dataset XLSX endpoint verified with all 10 engineering worksheets")
        finally:
            await engine.dispose()


if __name__ == "__main__":
    test_classification_guards()
    asyncio.run(test_galgalia_full_pipeline())
    print("\nALL ENGINEERING DRAWING E2E TESTS PASSED!")
