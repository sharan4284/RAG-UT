"""
Multi-Format Document Parser Service.
Extracts high-fidelity text, metadata, tables, and visual pages from:
- PDF & Scanned PDF (PyMuPDF + pdfplumber)
- Word Documents (.docx, .doc)
- PowerPoint Presentations (.pptx)
- Spreadsheets & Tabular Data (.xlsx, .xls, .csv)
- High-Resolution Images (PNG, JPG, JPEG, TIFF, WEBP)
"""

import os
import csv
import logging
from pathlib import Path
from typing import List, Dict, Any, Tuple, Optional

import cv2
import numpy as np
from PIL import Image

try:
    import fitz  # PyMuPDF
    HAS_PYMUPDF = True
except ImportError:
    HAS_PYMUPDF = False

try:
    import pdfplumber
    HAS_PDFPLUMBER = True
except ImportError:
    HAS_PDFPLUMBER = False

try:
    import docx
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    import pptx
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

try:
    import openpyxl
    import pandas as pd
    HAS_EXCEL_PANDAS = True
except ImportError:
    HAS_EXCEL_PANDAS = False

try:
    import pytesseract
    HAS_PYTESSERACT = True
except ImportError:
    HAS_PYTESSERACT = False

logger = logging.getLogger(__name__)


class MultiFormatDocumentParser:
    """
    Unified extraction parser for all enterprise document formats.
    """

    def parse_document(
        self,
        file_path: Path,
        images_dir: Path
    ) -> Dict[str, Any]:
        """
        Parses document into pages, extracted text, tables, embedded images, and preview paths.
        """
        ext = file_path.suffix.lower()

        if ext == ".pdf":
            return self._parse_pdf(file_path, images_dir)
        elif ext in [".docx", ".doc"]:
            return self._parse_docx(file_path, images_dir)
        elif ext == ".pptx":
            return self._parse_pptx(file_path, images_dir)
        elif ext in [".xlsx", ".xls", ".csv"]:
            return self._parse_tabular(file_path, images_dir)
        elif ext in [".png", ".jpg", ".jpeg", ".tiff", ".bmp", ".webp"]:
            return self._parse_image(file_path, images_dir)
        else:
            return self._parse_generic_text(file_path, images_dir)

    def _parse_pdf(self, file_path: Path, images_dir: Path) -> Dict[str, Any]:
        """Deep multi-page PDF parsing via PyMuPDF and pdfplumber."""
        text_pages: List[Dict[str, Any]] = []
        tables: List[Dict[str, Any]] = []
        extracted_images: List[Dict[str, Any]] = []
        page_count = 1

        # 1. PyMuPDF pass for text, page rendering & embedded images
        if HAS_PYMUPDF:
            doc_pdf = fitz.open(str(file_path))
            page_count = len(doc_pdf)

            for p_idx in range(page_count):
                page = doc_pdf[p_idx]
                page_no = p_idx + 1
                raw_text = page.get_text()

                # Render high-res preview image for viewer & OCR
                pix = page.get_pixmap(dpi=150)
                preview_path = images_dir / f"page_{page_no}.png"
                pix.save(str(preview_path))

                # Scanned page detection
                is_scanned = len(raw_text.strip()) < 40
                ocr_text = ""
                if is_scanned and HAS_PYTESSERACT:
                    try:
                        pil_img = Image.open(str(preview_path))
                        ocr_text = pytesseract.image_to_string(pil_img)
                    except Exception as e:
                        logger.debug(f"OCR failed for page {page_no}: {e}")

                final_text = ocr_text if (is_scanned and ocr_text) else raw_text
                text_pages.append({
                    "page": page_no,
                    "text": final_text,
                    "is_scanned": is_scanned,
                    "preview_path": str(preview_path)
                })

                # Extract embedded diagrams / figures
                for img_idx, img_info in enumerate(page.get_images(full=True)):
                    try:
                        xref = img_info[0]
                        base_img = doc_pdf.extract_image(xref)
                        img_bytes = base_img["image"]
                        img_ext = base_img["ext"]
                        img_file = images_dir / f"diagram_p{page_no}_{img_idx + 1}.{img_ext}"
                        with open(img_file, "wb") as f:
                            f.write(img_bytes)

                        extracted_images.append({
                            "page_number": page_no,
                            "image_path": str(img_file),
                            "index": img_idx + 1
                        })
                    except Exception as e:
                        logger.debug(f"Error extracting image {img_idx} on page {page_no}: {e}")

                # PyMuPDF table extraction
                try:
                    tabs = page.find_tables()
                    if tabs and tabs.tables:
                        for t_idx, tab in enumerate(tabs.tables):
                            df = tab.extract()
                            if df and len(df) > 1:
                                headers = [str(c or "").strip() for c in df[0]]
                                rows = [[str(cell or "").strip() for cell in r] for r in df[1:]]
                                tables.append({
                                    "page": page_no,
                                    "table_index": len(tables) + 1,
                                    "headers": headers,
                                    "rows": rows
                                })
                except Exception as e:
                    logger.debug(f"PyMuPDF table extraction on page {page_no}: {e}")

            doc_pdf.close()

        # 2. pdfplumber complementary pass for precision banking / line-drawn tables
        if HAS_PDFPLUMBER and not tables:
            try:
                with pdfplumber.open(str(file_path)) as plumber_pdf:
                    for p_idx, p_page in enumerate(plumber_pdf.pages):
                        page_no = p_idx + 1
                        extracted_tabs = p_page.extract_tables()
                        for t_idx, ext_tab in enumerate(extracted_tabs):
                            if ext_tab and len(ext_tab) > 1:
                                headers = [str(c or "").strip() for c in ext_tab[0]]
                                rows = [[str(cell or "").strip() for cell in r] for r in ext_tab[1:]]
                                tables.append({
                                    "page": page_no,
                                    "table_index": len(tables) + 1,
                                    "headers": headers,
                                    "rows": rows
                                })
            except Exception as e:
                logger.debug(f"pdfplumber table parsing error: {e}")

        return {
            "page_count": page_count,
            "text_pages": text_pages,
            "tables": tables,
            "extracted_images": extracted_images
        }

    def _parse_docx(self, file_path: Path, images_dir: Path) -> Dict[str, Any]:
        """Parses Microsoft Word .docx files."""
        text_pages = []
        tables = []
        extracted_images = []

        if not HAS_DOCX:
            return self._parse_generic_text(file_path, images_dir)

        try:
            doc = docx.Document(str(file_path))
            full_paras = [p.text for p in doc.paragraphs if p.text.strip()]
            combined_text = "\n\n".join(full_paras)

            # Extract tables in docx
            for t_idx, tbl in enumerate(doc.tables):
                t_rows = []
                for row in tbl.rows:
                    t_rows.append([cell.text.strip() for cell in row.cells])
                if t_rows and len(t_rows) > 1:
                    headers = t_rows[0]
                    rows = t_rows[1:]
                    tables.append({
                        "page": 1,
                        "table_index": t_idx + 1,
                        "headers": headers,
                        "rows": rows
                    })

            # Save a rendered text preview page
            preview_path = images_dir / "page_1.png"
            self._render_text_to_image(combined_text[:1200], preview_path)

            text_pages.append({
                "page": 1,
                "text": combined_text,
                "is_scanned": False,
                "preview_path": str(preview_path)
            })

            return {
                "page_count": 1,
                "text_pages": text_pages,
                "tables": tables,
                "extracted_images": extracted_images
            }
        except Exception as e:
            logger.error(f"Error parsing docx {file_path}: {e}")
            return self._parse_generic_text(file_path, images_dir)

    def _parse_pptx(self, file_path: Path, images_dir: Path) -> Dict[str, Any]:
        """Parses Microsoft PowerPoint .pptx presentations slide by slide."""
        text_pages = []
        tables = []
        extracted_images = []

        if not HAS_PPTX:
            return self._parse_generic_text(file_path, images_dir)

        try:
            prs = pptx.Presentation(str(file_path))
            slide_count = len(prs.slides)

            for s_idx, slide in enumerate(prs.slides):
                slide_no = s_idx + 1
                slide_texts = []
                for shape in slide.shapes:
                    if shape.has_text_frame:
                        for paragraph in shape.text_frame.paragraphs:
                            if paragraph.text.strip():
                                slide_texts.append(paragraph.text.strip())
                    if shape.has_table:
                        tbl = shape.table
                        t_rows = []
                        for row in tbl.rows:
                            t_rows.append([cell.text.strip() for cell in row.cells])
                        if t_rows and len(t_rows) > 1:
                            tables.append({
                                "page": slide_no,
                                "table_index": len(tables) + 1,
                                "headers": t_rows[0],
                                "rows": t_rows[1:]
                            })

                combined = "\n".join(slide_texts)
                preview_path = images_dir / f"page_{slide_no}.png"
                self._render_text_to_image(f"Slide {slide_no}\n\n" + combined[:800], preview_path)

                text_pages.append({
                    "page": slide_no,
                    "text": combined,
                    "is_scanned": False,
                    "preview_path": str(preview_path)
                })

            return {
                "page_count": max(slide_count, 1),
                "text_pages": text_pages,
                "tables": tables,
                "extracted_images": extracted_images
            }
        except Exception as e:
            logger.error(f"Error parsing pptx {file_path}: {e}")
            return self._parse_generic_text(file_path, images_dir)

    def _parse_tabular(self, file_path: Path, images_dir: Path) -> Dict[str, Any]:
        """Parses Excel (.xlsx, .xls) and CSV spreadsheets directly into structured tables and text."""
        ext = file_path.suffix.lower()
        tables = []
        all_text = []

        try:
            if ext == ".csv":
                df = pd.read_csv(str(file_path))
                headers = list(df.columns.astype(str))
                rows = df.astype(str).values.tolist()
                tables.append({
                    "page": 1,
                    "table_index": 1,
                    "headers": headers,
                    "rows": rows
                })
                all_text.append(f"CSV Sheet: {file_path.name}\n" + df.to_string())
            else:
                excel_file = pd.ExcelFile(str(file_path))
                for s_idx, sheet_name in enumerate(excel_file.sheet_names):
                    df = pd.read_excel(excel_file, sheet_name=sheet_name)
                    headers = list(df.columns.astype(str))
                    rows = df.astype(str).values.tolist()
                    tables.append({
                        "page": s_idx + 1,
                        "table_index": s_idx + 1,
                        "sheet_name": sheet_name,
                        "headers": headers,
                        "rows": rows
                    })
                    all_text.append(f"Sheet: {sheet_name}\n" + df.to_string())

            combined = "\n\n".join(all_text)
            preview_path = images_dir / "page_1.png"
            self._render_text_to_image(combined[:1200], preview_path)

            return {
                "page_count": len(tables),
                "text_pages": [{
                    "page": 1,
                    "text": combined,
                    "is_scanned": False,
                    "preview_path": str(preview_path)
                }],
                "tables": tables,
                "extracted_images": []
            }
        except Exception as e:
            logger.error(f"Error parsing tabular file {file_path}: {e}")
            return self._parse_generic_text(file_path, images_dir)

    def _parse_image(self, file_path: Path, images_dir: Path) -> Dict[str, Any]:
        """Parses standalone image files (diagrams, photos, scanned pages)."""
        preview_path = images_dir / f"page_1{file_path.suffix}"
        with open(file_path, "rb") as rf, open(preview_path, "wb") as wf:
            wf.write(rf.read())

        ocr_text = ""
        if HAS_PYTESSERACT:
            try:
                pil_img = Image.open(str(file_path))
                ocr_text = pytesseract.image_to_string(pil_img)
            except Exception as e:
                logger.debug(f"OCR error on image {file_path}: {e}")

        return {
            "page_count": 1,
            "text_pages": [{
                "page": 1,
                "text": ocr_text,
                "is_scanned": True,
                "preview_path": str(preview_path)
            }],
            "tables": [],
            "extracted_images": [{
                "page_number": 1,
                "image_path": str(file_path),
                "index": 1
            }]
        }

    def _parse_generic_text(self, file_path: Path, images_dir: Path) -> Dict[str, Any]:
        """Fallback text parser."""
        try:
            with open(file_path, "r", encoding="utf-8", errors="replace") as f:
                content = f.read()
        except Exception:
            content = f"Binary file: {file_path.name}"

        preview_path = images_dir / "page_1.png"
        self._render_text_to_image(content[:1000], preview_path)

        return {
            "page_count": 1,
            "text_pages": [{
                "page": 1,
                "text": content,
                "is_scanned": False,
                "preview_path": str(preview_path)
            }],
            "tables": [],
            "extracted_images": []
        }

    def _render_text_to_image(self, text: str, output_path: Path):
        """Creates a readable thumbnail canvas of text content."""
        from PIL import ImageDraw
        img = Image.new("RGB", (800, 1000), color="#F8FAFC")
        draw = ImageDraw.Draw(img)

        draw.rectangle([20, 20, 780, 980], outline="#E2E8F0", fill="#FFFFFF")
        lines = text.split("\n")
        y = 50
        for l in lines[:35]:
            clean_l = l[:85]
            draw.text((40, y), clean_l, fill="#1E293B")
            y += 24

        output_path.parent.mkdir(parents=True, exist_ok=True)
        img.save(str(output_path))
