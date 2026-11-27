"""
Automated Enterprise Excel Workbook Generator.
Creates beautifully styled, multi-worksheet Excel workbooks from extracted data
with summary analytics, category segregation, confidence highlighting,
quality audits, and professional formatting using OpenPyXL.
"""

import os
import logging
from typing import List, Dict, Any, Optional
from pathlib import Path
from datetime import datetime

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from sqlalchemy.ext.asyncio import AsyncSession
from sqlalchemy import select

from app.models.database_models import Document, ExtractedData

logger = logging.getLogger(__name__)


class ExcelGenerator:
    """
    Automated generator for professional, publication-ready Excel reports.
    """

    # Corporate styling palette
    NAVY_HEADER = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    SUBHEADER_FILL = PatternFill(start_color="3B82F6", end_color="3B82F6", fill_type="solid")
    ZEBRA_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    WHITE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    # Confidence indicator fills
    CONF_HIGH_FILL = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")  # Emerald 100
    CONF_MED_FILL = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")   # Amber 100
    CONF_LOW_FILL = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")   # Rose 100

    CONF_HIGH_FONT = Font(name="Calibri", size=10, color="166534", bold=True)
    CONF_MED_FONT = Font(name="Calibri", size=10, color="92400E", bold=True)
    CONF_LOW_FONT = Font(name="Calibri", size=10, color="991B1B", bold=True)

    FONT_HEADER = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    FONT_TITLE = Font(name="Calibri", size=16, bold=True, color="1E3A8A")
    FONT_REGULAR = Font(name="Calibri", size=10, color="1E293B")
    FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="0F172A")

    THIN_BORDER = Border(
        left=Side(style="thin", color="E2E8F0"),
        right=Side(style="thin", color="E2E8F0"),
        top=Side(style="thin", color="E2E8F0"),
        bottom=Side(style="thin", color="E2E8F0"),
    )

    def __init__(self, output_dir: str = "./outputs"):
        self.output_dir = Path(output_dir).resolve()
        self.output_dir.mkdir(parents=True, exist_ok=True)

    async def generate_excel(
        self,
        document_id: int,
        db_session: AsyncSession,
        categories_filter: Optional[List[str]] = None
    ) -> str:
        """
        Builds and saves an enterprise multi-tab Excel workbook from actual extracted database records.
        Returns the absolute file path to the generated .xlsx file.
        """
        # Fetch document
        doc_stmt = select(Document).where(Document.id == document_id)
        doc_res = await db_session.execute(doc_stmt)
        document = doc_res.scalar_one_or_none()
        if not document:
            raise ValueError(f"Document with ID {document_id} not found.")

        # Fetch extracted records
        stmt = select(ExtractedData).where(ExtractedData.document_id == document_id)
        if categories_filter:
            stmt = stmt.where(ExtractedData.category.in_(categories_filter))
        stmt = stmt.order_by(ExtractedData.category, ExtractedData.page_number, ExtractedData.id)

        res = await db_session.execute(stmt)
        records = res.scalars().all()

        # Convert to dictionary representations
        raw_items = [
            {
                "id": r.id,
                "category": r.category or "General",
                "field_name": r.field_name,
                "value": r.value or "",
                "unit": r.unit or "",
                "confidence": r.confidence,
                "page_number": r.page_number or 1,
                "source_type": r.source_type or "text"
            }
            for r in records
        ]

        # Target file path
        doc_folder = self.output_dir / f"doc_{document_id}"
        doc_folder.mkdir(parents=True, exist_ok=True)
        xlsx_filename = f"{Path(document.filename).stem}_Structured_Data.xlsx"
        xlsx_path = doc_folder / xlsx_filename

        wb = openpyxl.Workbook()
        wb.remove(wb.active)  # Remove default blank sheet

        # 1. Executive Summary Sheet
        self._build_summary_sheet(wb, document, raw_items)

        # 2. Master All Extracted Data Sheet
        self._build_master_sheet(wb, document, raw_items)

        # 3. Categorized Worksheets
        category_groups: Dict[str, List[Dict[str, Any]]] = {}
        for item in raw_items:
            cat = item["category"]
            category_groups.setdefault(cat, []).append(item)

        for cat_name, cat_items in category_groups.items():
            self._build_category_sheet(wb, cat_name, cat_items)

        # 4. Quality & Verification Sheet (Confidence < 0.80 or missing values)
        uncertain_items = [item for item in raw_items if item["confidence"] < 0.80 or not item["value"]]
        self._build_uncertain_sheet(wb, uncertain_items)

        # Save workbook
        wb.save(str(xlsx_path))
        logger.info(f"Generated Excel workbook: {xlsx_path}")
        return str(xlsx_path)

    def _build_summary_sheet(self, wb: openpyxl.Workbook, doc: Document, items: List[Dict[str, Any]]):
        ws = wb.create_sheet(title="Executive Summary")
        ws.views.sheetView[0].showGridLines = True

        # Document Header block
        ws["B2"] = "INTELLIGENT MULTIMODAL EXTRACTION REPORT"
        ws["B2"].font = self.FONT_TITLE

        ws["B3"] = f"Document: {doc.filename} | Processed: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        ws["B3"].font = Font(name="Calibri", size=11, italic=True, color="64748B")

        # Stats Cards
        total_records = len(items)
        high_conf = sum(1 for i in items if i["confidence"] >= 0.80)
        med_conf = sum(1 for i in items if 0.50 <= i["confidence"] < 0.80)
        low_conf = sum(1 for i in items if i["confidence"] < 0.50)
        avg_conf = (sum(i["confidence"] for i in items) / max(total_records, 1)) * 100.0

        headers = ["Metric", "Value", "Description"]
        stats_data = [
            ("Source Document Name", doc.filename, "Uploaded file identifier"),
            ("File Format / Size", f"{doc.file_type.upper()} ({round(doc.file_size / 1024, 1)} KB)", "Document format and footprint"),
            ("Total Pages Analyzed", str(doc.page_count or 1), "Document page depth"),
            ("Total Extracted Fields", str(total_records), "Total structured records mapped"),
            ("Average Confidence", f"{avg_conf:.1f}%", "Overall extraction fidelity score"),
            ("High Confidence Fields (>= 80%)", str(high_conf), "Verified accurate records"),
            ("Review Recommended (< 80%)", str(med_conf + low_conf), "Records flagged for human audit")
        ]

        # Write KPI table
        start_row = 5
        for col_idx, h in enumerate(headers, start=2):
            cell = ws.cell(row=start_row, column=col_idx, value=h)
            cell.font = self.FONT_HEADER
            cell.fill = self.NAVY_HEADER
            cell.alignment = Alignment(horizontal="center", vertical="center")

        ws.row_dimensions[start_row].height = 24

        for r_idx, (m, v, d) in enumerate(stats_data, start=start_row + 1):
            c1 = ws.cell(row=r_idx, column=2, value=m)
            c2 = ws.cell(row=r_idx, column=3, value=v)
            c3 = ws.cell(row=r_idx, column=4, value=d)
            fill = self.ZEBRA_FILL if r_idx % 2 == 0 else self.WHITE_FILL
            for cell in (c1, c2, c3):
                cell.font = self.FONT_REGULAR
                cell.fill = fill
                cell.border = self.THIN_BORDER
            c1.font = self.FONT_BOLD
            c2.alignment = Alignment(horizontal="center")
            ws.row_dimensions[r_idx].height = 20

        # Category Breakdown Table
        cat_counts: Dict[str, List[float]] = {}
        for i in items:
            cat_counts.setdefault(i["category"], []).append(i["confidence"])

        cat_start_row = start_row + len(stats_data) + 3
        ws.cell(row=cat_start_row - 1, column=2, value="EXTRACTION BY CATEGORY").font = Font(name="Calibri", size=13, bold=True, color="1E3A8A")

        cat_headers = ["Category", "Records", "Avg Confidence", "Audit Status"]
        for col_idx, ch in enumerate(cat_headers, start=2):
            cell = ws.cell(row=cat_start_row, column=col_idx, value=ch)
            cell.font = self.FONT_HEADER
            cell.fill = self.SUBHEADER_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center")

        ws.row_dimensions[cat_start_row].height = 22

        for r_idx, (cat_name, confs) in enumerate(cat_counts.items(), start=cat_start_row + 1):
            c_avg = sum(confs) / len(confs)
            c1 = ws.cell(row=r_idx, column=2, value=cat_name)
            c2 = ws.cell(row=r_idx, column=3, value=len(confs))
            c3 = ws.cell(row=r_idx, column=4, value=f"{c_avg * 100.0:.1f}%")
            status = "Ready" if c_avg >= 0.80 else "Verify"
            c4 = ws.cell(row=r_idx, column=5, value=status)

            fill = self.ZEBRA_FILL if r_idx % 2 == 0 else self.WHITE_FILL
            for cell in (c1, c2, c3, c4):
                cell.font = self.FONT_REGULAR
                cell.fill = fill
                cell.border = self.THIN_BORDER

            c1.font = self.FONT_BOLD
            c2.alignment = Alignment(horizontal="center")
            c3.alignment = Alignment(horizontal="center")
            c4.alignment = Alignment(horizontal="center")
            c4.font = self.CONF_HIGH_FONT if status == "Ready" else self.CONF_MED_FONT
            ws.row_dimensions[r_idx].height = 20

        self._autofit_columns(ws)

    def _build_master_sheet(self, wb: openpyxl.Workbook, doc: Document, items: List[Dict[str, Any]]):
        ws = wb.create_sheet(title="All Extracted Data")
        ws.views.sheetView[0].showGridLines = True
        ws.freeze_panes = "A2"

        columns = [
            "Record ID", "Category", "Field / Parameter", "Extracted Value",
            "Unit", "Confidence", "Page", "Source Type", "Verification Status"
        ]

        # Header Row
        for col_idx, col_name in enumerate(columns, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.font = self.FONT_HEADER
            cell.fill = self.NAVY_HEADER
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = self.THIN_BORDER
        ws.row_dimensions[1].height = 26

        # Data Rows
        for r_idx, item in enumerate(items, start=2):
            fill = self.ZEBRA_FILL if r_idx % 2 == 0 else self.WHITE_FILL
            conf = item["confidence"]

            c_id = ws.cell(row=r_idx, column=1, value=item["id"])
            c_cat = ws.cell(row=r_idx, column=2, value=item["category"])
            c_field = ws.cell(row=r_idx, column=3, value=item["field_name"])
            c_val = ws.cell(row=r_idx, column=4, value=item["value"])
            c_unit = ws.cell(row=r_idx, column=5, value=item["unit"])
            c_conf = ws.cell(row=r_idx, column=6, value=f"{conf * 100:.0f}%")
            c_page = ws.cell(row=r_idx, column=7, value=item["page_number"])
            c_src = ws.cell(row=r_idx, column=8, value=item["source_type"].upper())
            status = "Verified" if conf >= 0.80 else ("Review" if conf >= 0.50 else "Uncertain")
            c_status = ws.cell(row=r_idx, column=9, value=status)

            for cell in (c_id, c_cat, c_field, c_val, c_unit, c_conf, c_page, c_src, c_status):
                cell.font = self.FONT_REGULAR
                cell.fill = fill
                cell.border = self.THIN_BORDER

            # Centering
            c_id.alignment = Alignment(horizontal="center")
            c_unit.alignment = Alignment(horizontal="center")
            c_page.alignment = Alignment(horizontal="center")
            c_src.alignment = Alignment(horizontal="center")
            c_status.alignment = Alignment(horizontal="center")

            # Confidence formatting
            if conf >= 0.80:
                c_conf.fill = self.CONF_HIGH_FILL
                c_conf.font = self.CONF_HIGH_FONT
                c_status.font = self.CONF_HIGH_FONT
            elif conf >= 0.50:
                c_conf.fill = self.CONF_MED_FILL
                c_conf.font = self.CONF_MED_FONT
                c_status.font = self.CONF_MED_FONT
            else:
                c_conf.fill = self.CONF_LOW_FILL
                c_conf.font = self.CONF_LOW_FONT
                c_status.font = self.CONF_LOW_FONT

            ws.row_dimensions[r_idx].height = 20

        # Enable auto-filter
        ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{len(items) + 1}"
        self._autofit_columns(ws)

    def _build_category_sheet(self, wb: openpyxl.Workbook, category_name: str, items: List[Dict[str, Any]]):
        # Truncate sheet title to <= 31 characters (Excel constraint)
        safe_title = category_name[:31].replace("/", "-").replace("\\", "-")
        ws = wb.create_sheet(title=safe_title)
        ws.views.sheetView[0].showGridLines = True
        ws.freeze_panes = "A2"

        columns = ["ID", "Field Name", "Value", "Unit", "Confidence", "Page", "Source"]
        for col_idx, col_name in enumerate(columns, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.font = self.FONT_HEADER
            cell.fill = self.SUBHEADER_FILL
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = self.THIN_BORDER
        ws.row_dimensions[1].height = 24

        for r_idx, item in enumerate(items, start=2):
            fill = self.ZEBRA_FILL if r_idx % 2 == 0 else self.WHITE_FILL
            conf = item["confidence"]

            c_id = ws.cell(row=r_idx, column=1, value=item["id"])
            c_field = ws.cell(row=r_idx, column=2, value=item["field_name"])
            c_val = ws.cell(row=r_idx, column=3, value=item["value"])
            c_unit = ws.cell(row=r_idx, column=4, value=item["unit"])
            c_conf = ws.cell(row=r_idx, column=5, value=f"{conf * 100:.0f}%")
            c_page = ws.cell(row=r_idx, column=6, value=item["page_number"])
            c_src = ws.cell(row=r_idx, column=7, value=item["source_type"].upper())

            for cell in (c_id, c_field, c_val, c_unit, c_conf, c_page, c_src):
                cell.font = self.FONT_REGULAR
                cell.fill = fill
                cell.border = self.THIN_BORDER

            c_id.alignment = Alignment(horizontal="center")
            c_unit.alignment = Alignment(horizontal="center")
            c_page.alignment = Alignment(horizontal="center")
            c_src.alignment = Alignment(horizontal="center")

            if conf >= 0.80:
                c_conf.fill = self.CONF_HIGH_FILL
                c_conf.font = self.CONF_HIGH_FONT
            elif conf >= 0.50:
                c_conf.fill = self.CONF_MED_FILL
                c_conf.font = self.CONF_MED_FONT
            else:
                c_conf.fill = self.CONF_LOW_FILL
                c_conf.font = self.CONF_LOW_FONT

            ws.row_dimensions[r_idx].height = 20

        ws.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{len(items) + 1}"
        self._autofit_columns(ws)

    def _build_uncertain_sheet(self, wb: openpyxl.Workbook, uncertain_items: List[Dict[str, Any]]):
        ws = wb.create_sheet(title="Verification Audit")
        ws.views.sheetView[0].showGridLines = True
        ws.freeze_panes = "A2"

        columns = ["Record ID", "Category", "Field Name", "Extracted Value", "Confidence", "Page", "Audit Note"]
        for col_idx, col_name in enumerate(columns, start=1):
            cell = ws.cell(row=1, column=col_idx, value=col_name)
            cell.font = self.FONT_HEADER
            cell.fill = PatternFill(start_color="DC2626", end_color="DC2626", fill_type="solid")  # Red header
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = self.THIN_BORDER
        ws.row_dimensions[1].height = 24

        if not uncertain_items:
            ws.cell(row=2, column=1, value="No low-confidence records detected. All extractions meet quality threshold.").font = self.CONF_HIGH_FONT
            return

        for r_idx, item in enumerate(uncertain_items, start=2):
            fill = self.ZEBRA_FILL if r_idx % 2 == 0 else self.WHITE_FILL
            note = "Missing value" if not item["value"] else f"Confidence below 80% ({item['confidence']*100:.0f}%)"

            c1 = ws.cell(row=r_idx, column=1, value=item["id"])
            c2 = ws.cell(row=r_idx, column=2, value=item["category"])
            c3 = ws.cell(row=r_idx, column=3, value=item["field_name"])
            c4 = ws.cell(row=r_idx, column=4, value=item["value"])
            c5 = ws.cell(row=r_idx, column=5, value=f"{item['confidence']*100:.0f}%")
            c6 = ws.cell(row=r_idx, column=6, value=item["page_number"])
            c7 = ws.cell(row=r_idx, column=7, value=note)

            for cell in (c1, c2, c3, c4, c5, c6, c7):
                cell.font = self.FONT_REGULAR
                cell.fill = fill
                cell.border = self.THIN_BORDER

            c1.alignment = Alignment(horizontal="center")
            c5.alignment = Alignment(horizontal="center")
            c6.alignment = Alignment(horizontal="center")
            c5.fill = self.CONF_LOW_FILL
            c5.font = self.CONF_LOW_FONT
            c7.font = Font(name="Calibri", size=10, italic=True, color="991B1B")

            ws.row_dimensions[r_idx].height = 20

        self._autofit_columns(ws)

    def _autofit_columns(self, ws: openpyxl.worksheet.worksheet.Worksheet):
        """Auto-adjusts column widths with padding to ensure full text readability."""
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val = cell.value
                if val is not None:
                    s = str(val)
                    if len(s) > max_len:
                        max_len = len(s)
            ws.column_dimensions[col_letter].width = max(max_len + 3, 12)
