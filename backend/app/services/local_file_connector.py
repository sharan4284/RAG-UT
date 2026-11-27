"""
Local Excel Workbook Automation Connector.
Performs real-time, bi-directional inspection and modification of actual local .xlsx files
on disk using openpyxl, pandas, and live desktop xlwings COM integration.
Preserves existing data, detects headers, maps columns, and prevents duplicate records.
"""

import os
import shutil
import logging
from pathlib import Path
from datetime import datetime
from typing import List, Dict, Any, Tuple, Optional

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pandas as pd

try:
    import xlwings as xw
    HAS_XLWINGS = True
except Exception:
    HAS_XLWINGS = False

logger = logging.getLogger(__name__)


class LocalExcelConnector:
    """
    Direct interface to physical Excel files on the host computer.
    """

    # Corporate styling for newly generated sheets or headers
    NAVY_FILL = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    REGULAR_FONT = Font(name="Calibri", size=10, color="1E293B")
    THIN_BORDER = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )
    ZEBRA_FILL = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    WHITE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    def inspect_workbook(self, file_path_str: str) -> Dict[str, Any]:
        """
        Inspects an existing local Excel workbook on disk.
        Returns sheet names, active headers, row counts, and sample previews.
        """
        p = Path(file_path_str).resolve()
        if not p.exists():
            raise FileNotFoundError(f"Local file does not exist: {file_path_str}")

        if p.suffix.lower() not in [".xlsx", ".xlsm"]:
            raise ValueError("Target file must be a valid Microsoft Excel workbook (.xlsx or .xlsm).")

        wb = openpyxl.load_workbook(str(p), data_only=True)
        sheets_info = []

        for name in wb.sheetnames:
            ws = wb[name]
            max_r = ws.max_row
            max_c = ws.max_column

            # Extract header row
            headers = []
            if max_r >= 1:
                for c in range(1, max_c + 1):
                    val = ws.cell(row=1, column=c).value
                    headers.append(str(val).strip() if val is not None else f"Column_{c}")

            # Extract top 3 sample rows
            samples = []
            if max_r >= 2:
                for r in range(2, min(5, max_r + 1)):
                    row_vals = [ws.cell(row=r, column=c).value for c in range(1, max_c + 1)]
                    samples.append(row_vals)

            sheets_info.append({
                "sheet_name": name,
                "row_count": max_r,
                "column_count": max_c,
                "headers": headers,
                "sample_rows": samples
            })

        wb.close()

        return {
            "file_path": str(p),
            "file_name": p.name,
            "file_size": p.stat().st_size,
            "modified_time": datetime.fromtimestamp(p.stat().st_mtime).isoformat(),
            "sheets": sheets_info
        }

    def create_new_workbook(self, target_path_str: str, sheet_name: str = "Extracted_Data", headers: List[str] = None) -> Dict[str, Any]:
        """
        Initializes a clean, professionally formatted local Excel workbook.
        """
        p = Path(target_path_str).resolve()
        p.parent.mkdir(parents=True, exist_ok=True)

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = sheet_name[:31]
        ws.views.sheetView[0].showGridLines = True

        default_headers = headers or [
            "ID", "Date / Ref", "Category", "Parameter / Description",
            "Extracted Value", "Unit", "Confidence", "Source Document", "Page"
        ]

        for col_idx, h in enumerate(default_headers, start=1):
            cell = ws.cell(row=1, column=col_idx, value=h)
            cell.fill = self.NAVY_FILL
            cell.font = self.HEADER_FONT
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = self.THIN_BORDER

        ws.row_dimensions[1].height = 26
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(default_headers))}1"

        self._autofit_columns(ws)
        wb.save(str(p))
        wb.close()

        return self.inspect_workbook(str(p))

    def update_workbook_records(
        self,
        file_path_str: str,
        sheet_name: str,
        records_to_insert: List[Dict[str, Any]],
        column_mapping: Optional[Dict[str, str]] = None,
        create_sheet_if_missing: bool = True
    ) -> Dict[str, Any]:
        """
        Inserts new extracted records into the user's actual local Excel workbook.
        Features:
        - Creates backup copy (.bak) before modification.
        - Preserves existing rows and formatting.
        - Uses column_mapping or smart matching.
        - Deduplicates against existing cell values.
        - Attempts xlwings live update if desktop Excel has file open, else openpyxl.
        """
        p = Path(file_path_str).resolve()
        if not p.exists():
            raise FileNotFoundError(f"Workbook does not exist: {file_path_str}")

        # 1. Create safety backup
        backup_path = p.with_suffix(f".bak_{datetime.now().strftime('%Y%m%d_%H%M%S')}")
        try:
            shutil.copy2(p, backup_path)
            logger.info(f"Created safety backup at {backup_path}")
        except Exception as e:
            logger.warning(f"Could not create backup: {e}")

        # 2. Try desktop live Excel update via xlwings if open
        live_updated = False
        if HAS_XLWINGS:
            try:
                # Check if Excel is active and workbook is open
                app = xw.apps.active
                if app:
                    for wb_open in app.books:
                        if wb_open.fullname.lower() == str(p).lower():
                            logger.info(f"Detected {p.name} open in Desktop Excel! Pushing live updates via xlwings.")
                            live_updated = self._update_via_xlwings(wb_open, sheet_name, records_to_insert, column_mapping)
                            break
            except Exception as e:
                logger.debug(f"xlwings live update skipped or idle: {e}")

        # 3. Direct disk update via openpyxl
        wb = openpyxl.load_workbook(str(p))

        # Sheet selection
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
        elif create_sheet_if_missing:
            ws = wb.create_sheet(title=sheet_name[:31])
            ws.views.sheetView[0].showGridLines = True
        else:
            ws = wb.active

        # Read existing headers
        existing_headers = []
        max_col = ws.max_column
        for c in range(1, max_col + 1):
            val = ws.cell(row=1, column=c).value
            if val is not None:
                existing_headers.append(str(val).strip())

        # If sheet is empty, establish headers
        if not existing_headers:
            if records_to_insert and "structured_row" in records_to_insert[0]:
                existing_headers = list(records_to_insert[0]["structured_row"].keys())
            else:
                existing_headers = [
                    "Record ID", "Category", "Field Name", "Extracted Value",
                    "Unit", "Confidence", "Source Document", "Page Reference"
                ]

            for c_idx, h in enumerate(existing_headers, start=1):
                cell = ws.cell(row=1, column=c_idx, value=h)
                cell.fill = self.NAVY_FILL
                cell.font = self.HEADER_FONT
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = self.THIN_BORDER
            ws.row_dimensions[1].height = 26
            ws.freeze_panes = "A2"

        # Read existing data rows to prevent duplicates
        existing_records_signatures = set()
        for r in range(2, ws.max_row + 1):
            sig = tuple(str(ws.cell(row=r, column=c).value or "").strip().lower() for c in range(1, len(existing_headers) + 1))
            if any(sig):
                existing_records_signatures.add(sig)

        current_row = ws.max_row + 1
        inserted_count = 0
        duplicate_count = 0

        for rec in records_to_insert:
            # Construct row values based on column mapping
            row_dict = {}
            if "structured_row" in rec and isinstance(rec["structured_row"], dict):
                row_dict = rec["structured_row"]
            else:
                row_dict = {
                    "Record ID": rec.get("id", ""),
                    "Category": rec.get("category", ""),
                    "Field Name": rec.get("field_name", ""),
                    "Extracted Value": rec.get("value", ""),
                    "Unit": rec.get("unit", ""),
                    "Confidence": f"{round(rec.get('confidence', 0.8) * 100)}%",
                    "Source Document": rec.get("document_name", ""),
                    "Page Reference": f"Page {rec.get('page_number', 1)}"
                }

            row_values = []
            for h in existing_headers:
                # Check user mapping
                source_key = h
                if column_mapping:
                    # Inverted lookup: target col -> source field
                    for src, tgt in column_mapping.items():
                        if tgt.lower() == h.lower():
                            source_key = src
                            break

                val = row_dict.get(source_key, "")
                if not val and h in row_dict:
                    val = row_dict[h]
                row_values.append(val)

            # Check duplicate
            row_sig = tuple(str(v or "").strip().lower() for v in row_values)
            if row_sig in existing_records_signatures:
                duplicate_count += 1
                continue

            existing_records_signatures.add(row_sig)

            # Insert cells
            fill = self.ZEBRA_FILL if current_row % 2 == 0 else self.WHITE_FILL
            for c_idx, val in enumerate(row_values, start=1):
                cell = ws.cell(row=current_row, column=c_idx, value=val)
                cell.font = self.REGULAR_FONT
                cell.border = self.THIN_BORDER
                cell.fill = fill

                # Alignment
                if c_idx == 1 or str(val).isdigit():
                    cell.alignment = Alignment(horizontal="center")

            ws.row_dimensions[current_row].height = 20
            current_row += 1
            inserted_count += 1

        self._autofit_columns(ws)
        wb.save(str(p))
        wb.close()

        logger.info(f"Updated {p.name}: {inserted_count} rows added, {duplicate_count} duplicates skipped.")

        return {
            "file_path": str(p),
            "sheet_name": sheet_name,
            "rows_added": inserted_count,
            "duplicates_skipped": duplicate_count,
            "total_rows": ws.max_row,
            "backup_created": str(backup_path),
            "live_excel_updated": live_updated
        }

    def _update_via_xlwings(
        self,
        wb_open,
        sheet_name: str,
        records: List[Dict[str, Any]],
        mapping: Optional[Dict[str, str]]
    ) -> bool:
        """Pushes values straight into active desktop Excel application."""
        try:
            sheet_names = [s.name for s in wb_open.sheets]
            if sheet_name in sheet_names:
                ws = wb_open.sheets[sheet_name]
            else:
                ws = wb_open.sheets.add(name=sheet_name[:31])

            # Read headers
            headers = ws.range("A1").expand("right").value
            if not isinstance(headers, list):
                headers = [headers] if headers else []

            # Append rows
            start_row = ws.range("A1").current_region.last_cell.row + 1
            new_rows = []
            for r in records:
                s_dict = r.get("structured_row", {
                    "Field": r.get("field_name"),
                    "Value": r.get("value")
                })
                row = [s_dict.get(h, "") for h in headers]
                new_rows.append(row)

            if new_rows:
                ws.range((start_row, 1)).value = new_rows
                wb_open.save()
            return True
        except Exception as e:
            logger.debug(f"xlwings write error: {e}")
            return False

    def _autofit_columns(self, ws):
        """Auto-adjusts column widths dynamically."""
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val = cell.value
                if val is not None:
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[col_letter].width = max(max_len + 4, 12)
