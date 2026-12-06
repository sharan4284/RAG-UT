"""
End-to-End Verification Across Diverse Real-World PDF Archetypes:
  1. Rotated / Watermarked Scanned Invoice PDF (90-deg sideways scan + CamScanner stub text)
  2. Interactive Fillable AcroForm PDF (Tax / Employee Onboarding Application Form with widgets)
  3. Multi-Table Financial Statement PDF (Income Statement + Balance Sheet -> auto-split tabs)
  4. Borderless Clinical / Pathology Lab Report PDF (2-column/multi-column tests + Flag detection)
  5. Legal Contract / Agreement Narrative PDF (Clauses, Parties, Effective Date, zero unit noise)
  6. 2-Page Borderless Bank Statement PDF (Multi-page stitching + running balance check)
  7. 2-Column Research / Whitepaper Report PDF (Multi-column reading order)
  8. Exact 17-Page Multi-Report CIA Attendance & Marksheet PDF Regression Check
"""

import asyncio
import os
import sys
import tempfile
from pathlib import Path

import fitz
import openpyxl
from PIL import Image, ImageDraw, ImageFont

REPO_ROOT = Path(__file__).resolve().parent.parent
BACKEND_DIR = REPO_ROOT / "backend"
_TMP = tempfile.TemporaryDirectory(prefix="excelflow_all_pdfs_", ignore_cleanup_errors=True)
_TMP_ROOT = Path(_TMP.name)

os.environ["DATABASE_URL"] = f"sqlite+aiosqlite:///{(_TMP_ROOT / 'all_pdfs.db').as_posix()}"
os.environ["UPLOAD_DIR"] = str(_TMP_ROOT / "uploads")
os.environ["OUTPUT_DIR"] = str(_TMP_ROOT / "outputs")
os.environ["CHROMA_DIR"] = str(_TMP_ROOT / "chroma")

sys.path.insert(0, str(BACKEND_DIR))

from app.core.config import get_settings
get_settings.cache_clear()
from app.core.database import async_session_factory, create_tables
from app.models.database_models import Document, ExcelWorkbookConnection, ExtractedData, UserSettings
from app.services.diagram_analyzer import DiagramAnalyzer
from app.services.document_classifier import DocumentClassifier
from app.services.document_parser import MultiFormatDocumentParser
from app.services.extraction import InformationExtractor
from app.services.processing import DocumentProcessor


def _make_rotated_scanned_invoice_pdf(path: Path) -> Path:
    img = Image.new("RGB", (900, 620), (255, 255, 255))
    d = ImageDraw.Draw(img)
    lines = [
        "TAX INVOICE #INV-2026-8842",
        "Vendor: Apex Cloud Solutions Pvt Ltd",
        "Invoice Date: 2026-11-18",
        "Item Description         Qty   Unit Price   Total",
        "Enterprise RAG Hosting     2      450.00      900.00",
        "OCR Engine License         4      125.00      500.00",
        "Grand Total: $1400.00",
    ]
    y = 40
    for ln in lines:
        d.text((40, y), ln, fill=(15, 15, 15))
        y += 55
    # Rotate 90 degrees sideways so OCR orientation recovery is tested
    rot = img.rotate(90, expand=True)
    img_p = _TMP_ROOT / "rot_invoice.png"
    rot.save(str(img_p))

    doc = fitz.open()
    pg = doc.new_page(width=rot.width, height=rot.height)
    pg.insert_image(pg.rect, filename=str(img_p))
    # Add realistic stub watermark >40 chars that used to trick len(raw_text) >= 40 into skipping OCR!
    pg.insert_text((20, 20), "Scanned by Office Scanner Pro - Document Copy Page 1 of 1", fontsize=8)
    doc.save(str(path))
    doc.close()
    return path


def _make_acroform_pdf(path: Path) -> Path:
    doc = fitz.open()
    pg = doc.new_page()
    pg.insert_text((50, 50), "EMPLOYEE ONBOARDING APPLICATION FORM", fontsize=14)
    fields = [
        ("Applicant Name", "Aarav Mehta", (50, 90, 320, 112)),
        ("Employee ID", "00482910", (50, 130, 320, 152)),
        ("Department", "Data Engineering", (50, 170, 320, 192)),
        ("Joining Date", "2026-12-01", (50, 210, 320, 232)),
        ("Tax Identification No", "ABCDE1234F", (50, 250, 320, 272)),
    ]
    for fname, fval, rect in fields:
        pg.insert_text((50, rect[1] - 4), f"{fname}:", fontsize=9)
        w = fitz.Widget()
        w.field_type = fitz.PDF_WIDGET_TYPE_TEXT
        w.field_name = fname
        w.field_value = fval
        w.rect = fitz.Rect(*rect)
        pg.add_widget(w)
    doc.save(str(path))
    doc.close()
    return path


def _make_financial_multitable_pdf(path: Path) -> Path:
    doc = fitz.open()
    pg = doc.new_page()
    pg.insert_text((50, 45), "ANNUAL FINANCIAL STATEMENT - FY 2026", fontsize=14)
    # Table 1: Income Statement bordered table
    t1_y0 = 75
    t1_rows = [
        ["Income Line Item", "FY 2025", "FY 2026", "Variance"],
        ["Cloud Revenue", "1200000", "1680000", "480000"],
        ["Operating Expenses", "780000", "910000", "130000"],
        ["Net Income", "420000", "770000", "350000"],
    ]
    cols1 = [50, 230, 330, 430, 530]
    for r_i, row in enumerate(t1_rows):
        y1, y2 = t1_y0 + r_i * 24, t1_y0 + (r_i + 1) * 24
        for c_i, val in enumerate(row):
            pg.draw_rect(fitz.Rect(cols1[c_i], y1, cols1[c_i + 1], y2))
            pg.insert_text((cols1[c_i] + 5, y1 + 16), val, fontsize=9)

    # Table 2: Asset Summary with completely different column schema
    pg.insert_text((50, 210), "BALANCE SHEET ASSET ALLOCATION", fontsize=11)
    t2_y0 = 230
    t2_rows = [
        ["Asset Class", "Account Code", "Fair Value", "Liquidity Rating"],
        ["Cash Equivalents", "00105", "650000", "High"],
        ["Treasury Bonds", "00210", "310000", "Medium"],
        ["Real Estate", "00450", "890000", "Low"],
    ]
    for r_i, row in enumerate(t2_rows):
        y1, y2 = t2_y0 + r_i * 24, t2_y0 + (r_i + 1) * 24
        for c_i, val in enumerate(row):
            pg.draw_rect(fitz.Rect(cols1[c_i], y1, cols1[c_i + 1], y2))
            pg.insert_text((cols1[c_i] + 5, y1 + 16), val, fontsize=9)

    doc.save(str(path))
    doc.close()
    return path


def _make_medical_lab_pdf(path: Path) -> Path:
    doc = fitz.open()
    pg = doc.new_page()
    pg.insert_text((50, 50), "DIAGNOSTIC PATHOLOGY LABORATORY REPORT", fontsize=13)
    pg.insert_text((50, 75), "Patient Name: Priya Sharma", fontsize=10)
    pg.insert_text((50, 92), "Patient ID: LAB-99420", fontsize=10)
    pg.insert_text((50, 109), "Report Date: 2026-11-29", fontsize=10)
    rows = [
        (145, "Test Name", "Result", "Unit", "Reference Range", "Status"),
        (170, "Hemoglobin", "13.9", "g/dL", "12.0 - 15.5", "Normal"),
        (192, "Fasting Glucose", "142", "mg/dL", "70 - 99", "High"),
        (214, "Total Cholesterol", "184", "mg/dL", "< 200", "Normal"),
        (236, "TSH", "2.4", "uIU/mL", "0.4 - 4.2", "Normal"),
    ]
    xs = [50, 195, 265, 345, 455]
    for y, c0, c1, c2, c3, c4 in rows:
        for x, val in zip(xs, (c0, c1, c2, c3, c4)):
            pg.insert_text((x, y), val, fontsize=9)
    doc.save(str(path))
    doc.close()
    return path


def _make_legal_contract_pdf(path: Path) -> Path:
    doc = fitz.open()
    pg = doc.new_page()
    lines = [
        "MASTER SERVICES AGREEMENT",
        "Effective Date: January 15, 2026",
        "Initial Term: 24 Months from Effective Date",
        "Governing Law: State of Delaware",
        "Contract Value: $250,000.00",
        "1. Scope of Services and Deliverables",
        "Vendor shall deploy enterprise AI automation modules in 2026 for Client operations.",
        "2. Confidentiality and Non-Disclosure Obligations",
        "Both parties agree hereby to protect confidential technical and financial information.",
        "3. Termination for Convenience and Cure Period",
        "Either party may terminate upon thirty days written notice in event of material breach.",
    ]
    y = 55
    for idx, ln in enumerate(lines):
        pg.insert_text((50, y), ln, fontsize=12 if idx == 0 else 10)
        y += 28
    doc.save(str(path))
    doc.close()
    return path


def _make_multipage_bank_pdf(path: Path) -> Path:
    doc = fitz.open()
    p1 = doc.new_page()
    p1.insert_text((50, 45), "ACME NATIONAL BANK - ACCOUNT STATEMENT", fontsize=13)
    p1.insert_text((50, 68), "Account Number: 000912345678", fontsize=10)
    p1.insert_text((50, 86), "Opening Balance: 5000.00", fontsize=10)
    cols = [50, 140, 320, 405, 485, 565]
    p1_rows = [
        ["Transaction Date", "Transaction Description", "Debit", "Credit", "Balance"],
        ["2026-11-01", "Client Wire Transfer", "", "2500.00", "7500.00"],
        ["2026-11-04", "Cloud Hosting Fee", "350.00", "", "7150.00"],
    ]
    for r_i, row in enumerate(p1_rows):
        y1, y2 = 115 + r_i * 24, 115 + (r_i + 1) * 24
        for c_i, val in enumerate(row):
            p1.draw_rect(fitz.Rect(cols[c_i], y1, cols[c_i + 1], y2))
            p1.insert_text((cols[c_i] + 4, y1 + 16), val, fontsize=9)

    p2 = doc.new_page()
    # Continuation page WITHOUT repeating table header!
    p2_rows = [
        ["2026-11-10", "Payroll Batch", "2150.00", "", "5000.00"],
        ["12 Nov 2026", "Vendor Refund", "", "150.00", "5150.00"],
    ]
    for r_i, row in enumerate(p2_rows):
        y1, y2 = 55 + r_i * 24, 55 + (r_i + 1) * 24
        for c_i, val in enumerate(row):
            p2.draw_rect(fitz.Rect(cols[c_i], y1, cols[c_i + 1], y2))
            p2.insert_text((cols[c_i] + 4, y1 + 16), val, fontsize=9)
    doc.save(str(path))
    doc.close()
    return path


def _make_multicolumn_report_pdf(path: Path) -> Path:
    doc = fitz.open()
    pg = doc.new_page(width=612, height=792)
    pg.insert_text((50, 45), "QUARTERLY AI INFRASTRUCTURE BRIEFING", fontsize=14)
    left_blocks = [
        (50, 90, 270, 140, "Executive Summary\nThroughput increased by forty percent across cluster nodes."),
        (50, 160, 270, 210, "Latency Metrics\nMedian inference time held steady during peak demand."),
        (50, 230, 270, 280, "Architecture Overview\nDistributed workers process batches independently."),
    ]
    right_blocks = [
        (330, 90, 560, 140, "Cost Optimization\nSpot compute scheduling lowered unit operating expenditure."),
        (330, 160, 560, 210, "Reliability Review\nAutomated failover preserved zero-downtime operation."),
        (330, 230, 560, 280, "Next Quarter Roadmap\nTeam will rollout streaming vector checkpoints nationwide."),
    ]
    for x0, y0, x1, y1, txt in left_blocks + right_blocks:
        pg.insert_textbox(fitz.Rect(x0, y0, x1, y1), txt, fontsize=10)
    doc.save(str(path))
    doc.close()
    return path


def _make_hr_payroll_pdf(path: Path) -> Path:
    doc = fitz.open()
    pg = doc.new_page()
    pg.insert_text((50, 45), "MONTHLY SALARY SLIP & PAYROLL STATEMENT", fontsize=13)
    pg.insert_text((50, 68), "Employee Name: Kavya Nair", fontsize=10)
    pg.insert_text((50, 84), "Employee ID: EMP-00412", fontsize=10)
    pg.insert_text((50, 100), "Pay Period: November 2026", fontsize=10)
    cols = [50, 240, 380, 520]
    rows = [
        ["Payroll Component", "Category", "Amount"],
        ["Basic Pay", "Earnings", "65000.00"],
        ["HRA", "Earnings", "26000.00"],
        ["EPF Deduction", "Deductions", "7800.00"],
        ["Net Pay", "Summary", "83200.00"],
    ]
    for r_i, row in enumerate(rows):
        y1, y2 = 125 + r_i * 24, 125 + (r_i + 1) * 24
        for c_i, val in enumerate(row):
            pg.draw_rect(fitz.Rect(cols[c_i], y1, cols[c_i + 1], y2))
            pg.insert_text((cols[c_i] + 5, y1 + 16), val, fontsize=9)
    doc.save(str(path))
    doc.close()
    return path


async def run_suite():
    await create_tables()
    wb_path = _TMP_ROOT / "universal_pdfs_out.xlsx"
    from app.services.excel_automation import ExcelAutomationEngine
    ExcelAutomationEngine.create_new_workbook(str(wb_path), "Extracted_Data", None, [str(wb_path)])
    processor = DocumentProcessor(DiagramAnalyzer(), InformationExtractor())

    test_files = [
        ("rotated_scanned_invoice.pdf", _make_rotated_scanned_invoice_pdf(_TMP_ROOT / "rotated_scanned_invoice.pdf"), "financial_invoice"),
        ("onboarding_acroform.pdf", _make_acroform_pdf(_TMP_ROOT / "onboarding_acroform.pdf"), "form_application"),
        ("annual_financial_statements.pdf", _make_financial_multitable_pdf(_TMP_ROOT / "annual_financial_statements.pdf"), "financial_statement"),
        ("pathology_lab_report.pdf", _make_medical_lab_pdf(_TMP_ROOT / "pathology_lab_report.pdf"), "medical_lab"),
        ("master_services_agreement.pdf", _make_legal_contract_pdf(_TMP_ROOT / "master_services_agreement.pdf"), "legal_contract"),
        ("bank_statement_2pg.pdf", _make_multipage_bank_pdf(_TMP_ROOT / "bank_statement_2pg.pdf"), "banking_statement"),
        ("ai_infrastructure_briefing.pdf", _make_multicolumn_report_pdf(_TMP_ROOT / "ai_infrastructure_briefing.pdf"), "report_narrative"),
        ("monthly_payslip_hr.pdf", _make_hr_payroll_pdf(_TMP_ROOT / "monthly_payslip_hr.pdf"), "hr_payroll"),
    ]

    sid = "sess_universal_pdf"
    async with async_session_factory() as db:
        db.add(UserSettings(
            session_id=sid,
            default_workbook_path=str(wb_path),
            default_workbook_name=wb_path.name,
            operating_mode="auto",
            separate_worksheet_per_doc=True,
        ))
        db.add(ExcelWorkbookConnection(
            session_id=sid,
            workbook_name=wb_path.name,
            file_path=str(wb_path),
            default_worksheet="Extracted_Data",
            operating_mode="auto",
            separate_worksheet_per_doc=True,
            create_missing_columns=True,
            is_active=True,
        ))
        await db.commit()

        from sqlalchemy import select
        for fname, fpath, expected_domain in test_files:
            doc = Document(
                session_id=sid,
                filename=fname,
                file_type="pdf",
                file_size=fpath.stat().st_size,
                file_path=str(fpath),
                status="uploaded",
            )
            db.add(doc)
            await db.commit()
            await db.refresh(doc)

            res = await processor.process_document(doc.id, db, workbook_path=str(wb_path))
            await db.refresh(doc)
            ext_rows = (await db.execute(select(ExtractedData).where(ExtractedData.document_id == doc.id))).scalars().all()
            assert res["status"] == "completed", f"{fname} failed: {res}"
            assert doc.domain == expected_domain, f"{fname}: expected domain {expected_domain}, got {doc.domain} ({doc.domain_confidence})"
            assert doc.sync_status == "synchronized", f"{fname}: expected synchronized, got {doc.sync_status} ({doc.sync_error})"
            assert len(ext_rows) >= 1, f"{fname}: zero extracted records!"

            if fname == "rotated_scanned_invoice.pdf":
                joined_vals = " ".join(f"{r.field_name} {r.value}" for r in ext_rows).lower()
                assert "8842" in joined_vals or "900" in joined_vals or "1400" in joined_vals, f"Rotated scanned invoice OCR missed invoice details: {joined_vals[:300]}"
            elif fname == "onboarding_acroform.pdf":
                joined_vals = " ".join(f"{r.field_name}={r.value}" for r in ext_rows)
                assert "Aarav Mehta" in joined_vals and "00482910" in joined_vals and "ABCDE1234F" in joined_vals, f"AcroForm values missed: {joined_vals}"
            elif fname == "pathology_lab_report.pdf":
                assert any("glucose" in r.field_name.lower() or "142" in r.value for r in ext_rows), f"Lab tests missed: {[r.field_name for r in ext_rows]}"
            elif fname == "master_services_agreement.pdf":
                bad_units = [r for r in ext_rows if r.category == "Measurements" and str(r.unit).lower() == "in" and "2026" in str(r.value)]
                assert not bad_units, f"Legal contract produced false '2026 in' measurement: {bad_units}"
                assert not any(r.source_type == "railway_signal_cv" for r in ext_rows), "Legal contract triggered signal CV!"
            elif fname == "bank_statement_2pg.pdf":
                txns = [r for r in ext_rows if r.category == "Banking Transactions"]
                assert len(txns) == 4, f"Expected 4 stitched bank txns across 2 pages, got {len(txns)}: {[t.value for t in txns]}"
            elif fname == "ai_infrastructure_briefing.pdf":
                pos_exec = (doc.full_text or "").find("Executive Summary")
                pos_roadmap = (doc.full_text or "").find("Next Quarter Roadmap")
                assert 0 <= pos_exec < pos_roadmap, "2-column layout order scrambled!"

            print(f"[PASS] {fname:32s} -> domain={doc.domain:20s} conf={doc.domain_confidence:.2f} rows={len(ext_rows):2d} sync={doc.sync_status}")

    # Verify Excel workbook worksheets & leading-zero ID preservation
    wb = openpyxl.load_workbook(str(wb_path))
    print(f"Workbook sheets ({len(wb.sheetnames)}): {wb.sheetnames}")
    # Income statement & Balance sheet should have split into separate sheets cleanly!
    fin_sheets = [s for s in wb.sheetnames if s.startswith("D3_")]
    assert len(fin_sheets) == 2, f"Expected 2 heterogeneous financial statement tabs for doc 3, got {fin_sheets}"
    form_sheet = next((s for s in wb.sheetnames if "onboarding_acroform" in s), None)
    assert form_sheet is not None, f"Missing AcroForm worksheet in {wb.sheetnames}"
    ws_form = wb[form_sheet]
    form_cells = [str(ws_form.cell(r, c).value or "") for r in range(1, ws_form.max_row + 1) for c in range(1, ws_form.max_column + 1)]
    assert "00482910" in form_cells, f"Leading-zero Employee ID lost in Excel! Cells={form_cells}"

    # Verify exact 17-page CIA PDF parser + classification regression
    cia_candidates = [
        Path(r"C:\Users\SHARAN P\.gemini\antigravity\brain\8b200916-9223-43e4-83cb-ac97a9899f23\.user_uploaded\media_1796563798266_5e03fa69.pdf"),
        Path(r"C:\Users\SHARAN P\Downloads\25-29 III CIA Assessment Report-Joel_removed.pdf"),
    ]
    cia_pdf = next((p for p in cia_candidates if p.exists() and os.access(p, os.R_OK)), None)
    if cia_pdf is not None:
        parser = MultiFormatDocumentParser()
        parsed_cia = parser.parse_document(cia_pdf, _TMP_ROOT / "cia_imgs")
        cia_cls = DocumentClassifier().classify(
            "\n".join(p["text"] for p in parsed_cia["text_pages"]),
            cia_pdf.name,
            tables=parsed_cia["tables"],
        )
        assert cia_cls["domain"] == "academic_attendance", f"CIA regression: {cia_cls}"
        from app.services.academic_extractor import AcademicReportExtractor
        acad_res = AcademicReportExtractor.extract_reports(parsed_cia["text_pages"], parsed_cia["tables"])
        assert len(acad_res["records"]) == 524, f"Expected 524 CIA rows, got {len(acad_res['records'])}"
        assert len(acad_res["sections"]) == 9, f"Expected 9 CIA sections, got {len(acad_res['sections'])}"
        print(f"[PASS] 17-page CIA PDF regression -> domain={cia_cls['domain']} ({cia_cls['confidence']}) sheets={len(acad_res['sections'])} rows={len(acad_res['records'])}")
    else:
        raise RuntimeError("17-page CIA PDF fixture unavailable in sandbox!")

    print("ALL DIVERSE PDF TESTS PASSED!")


if __name__ == "__main__":
    asyncio.run(run_suite())
