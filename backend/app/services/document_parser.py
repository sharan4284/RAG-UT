"""
Multi-Format Hybrid Document Parser Service.
Supports incremental non-blocking page inspection, bordered + borderless text-aligned
table extraction, cross-page continuation table stitching, scanned OCR fallback,
image table reconstruction, vector diagram detection, DOCX, PPTX, XLSX/CSV.
"""

import re
import logging
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple, Callable

from PIL import Image, ImageDraw

from app.services.ocr_service import OCRService

try:
    import fitz  # PyMuPDF
    HAS_PYMUPDF = True
except ImportError:
    fitz = None
    HAS_PYMUPDF = False

try:
    import pdfplumber
    HAS_PDFPLUMBER = True
except ImportError:
    pdfplumber = None
    HAS_PDFPLUMBER = False

try:
    import docx
    HAS_DOCX = True
except ImportError:
    docx = None
    HAS_DOCX = False

try:
    import pptx
    HAS_PPTX = True
except ImportError:
    pptx = None
    HAS_PPTX = False

try:
    import pandas as pd
    HAS_EXCEL_PANDAS = True
except ImportError:
    pd = None
    HAS_EXCEL_PANDAS = False

logger = logging.getLogger(__name__)


class PDFPasswordRequiredError(ValueError):
    """Raised when an uploaded PDF is encrypted and requires a valid user-supplied password."""
    pass


class MultiFormatDocumentParser:
    """Unified, format-adaptive extraction parser with per-page callback hooks."""

    HEADER_HINT_WORDS = {
        "date", "description", "particular", "particulars", "narration", "details", "memo",
        "debit", "credit", "withdrawal", "deposit", "balance", "amount", "total",
        "id", "code", "name", "type", "status", "qty", "quantity", "price", "rate",
        "unit", "value", "parameter", "spec", "tolerance", "signal", "gear", "route",
        "ref", "reference", "course", "grade", "department", "budget", "item",
        "location", "indication", "aspect", "station", "remarks", "remark", "equipment",
        "component", "title", "credits", "score", "notes", "category",
    }

    def __init__(self, preferred_ocr_engine: str = "auto"):
        self.ocr = OCRService(preferred_engine=preferred_ocr_engine)

    @staticmethod
    def verify_pdf_access(file_path: Path, password: Optional[str] = None) -> int:
        """Opens PDF safely, unlocks if encrypted, and returns page count."""
        if not HAS_PYMUPDF:
            return 1
        doc = fitz.open(str(file_path))
        try:
            if doc.is_encrypted:
                ok = doc.authenticate(password or "")
                if not ok:
                    raise PDFPasswordRequiredError(
                        "PDF is password-protected. Provide the document password and retry."
                    )
            return max(len(doc), 1)
        finally:
            doc.close()

    def inspect_pdf_metadata(self, file_path: Path, password: Optional[str] = None) -> Dict[str, Any]:
        """Quickly inspects page count & encryption state without rendering every page."""
        if not HAS_PYMUPDF:
            return {"page_count": 1, "encrypted": False}
        doc = fitz.open(str(file_path))
        try:
            was_enc = bool(doc.is_encrypted)
            if was_enc and not doc.authenticate(password or ""):
                raise PDFPasswordRequiredError(
                    "PDF is password-protected. Provide the document password and retry."
                )
            cnt = len(doc)
            return {"page_count": max(cnt, 1), "encrypted": was_enc}
        finally:
            doc.close()

    def parse_pdf_page(
        self,
        file_path: Path,
        images_dir: Path,
        page_index: int,
        password: Optional[str] = None,
        fitz_doc: Optional[Any] = None,
        plumber_pdf: Optional[Any] = None,
    ) -> Dict[str, Any]:
        """
        Parses ONE PDF page incrementally. Accepts pre-opened fitz/pdfplumber handles so
        multi-page documents open the PDF once instead of twice per page.
        """
        images_dir.mkdir(parents=True, exist_ok=True)
        page_no = page_index + 1
        page_tables: List[Dict[str, Any]] = []
        page_images: List[Dict[str, Any]] = []

        # 1. pdfplumber table extraction (bordered first, then validated text-aligned fallback)
        if HAS_PDFPLUMBER:
            own_plumber = None
            try:
                active_plumber = plumber_pdf
                if active_plumber is None:
                    own_plumber = pdfplumber.open(str(file_path), password=password or "")
                    active_plumber = own_plumber
                if page_index < len(active_plumber.pages):
                    p_page = active_plumber.pages[page_index]
                    bordered = p_page.extract_tables() or []
                    for ext_tab in bordered:
                        cleaned = self._clean_table_matrix(ext_tab)
                        if cleaned and not self._looks_like_kv_box(cleaned):
                            headers, rows = cleaned
                            page_tables.append({
                                "page": page_no,
                                "headers": headers,
                                "rows": rows,
                                "extraction_method": "pdfplumber_lines",
                                "confidence": 0.95,
                            })

                    if not page_tables:
                        text_tabs = p_page.extract_tables({
                            "vertical_strategy": "text",
                            "horizontal_strategy": "text",
                            "snap_y_tolerance": 4,
                            "intersection_x_tolerance": 5,
                        }) or []
                        for ext_tab in text_tabs:
                            cleaned = self._clean_table_matrix(ext_tab)
                            if cleaned and self._is_valid_borderless_table(cleaned):
                                headers, rows = cleaned
                                page_tables.append({
                                    "page": page_no,
                                    "headers": headers,
                                    "rows": rows,
                                    "extraction_method": "pdfplumber_text",
                                    "confidence": 0.89,
                                })
            except Exception as e:
                logger.debug(f"pdfplumber page {page_no} note: {e}")
            finally:
                if own_plumber is not None:
                    try:
                        own_plumber.close()
                    except Exception:
                        pass

        # 2. PyMuPDF digital text, adaptive-DPI rendering, OCR fallback & diagram extraction
        raw_text = ""
        is_scanned = False
        ocr_engine_used = "native_pdf"
        ocr_boxes: List[Dict[str, Any]] = []
        preview_path = images_dir / f"page_{page_no}.png"

        if HAS_PYMUPDF:
            own_fitz = None
            doc_pdf = fitz_doc
            if doc_pdf is None:
                own_fitz = fitz.open(str(file_path))
                if own_fitz.is_encrypted and not own_fitz.authenticate(password or ""):
                    own_fitz.close()
                    raise PDFPasswordRequiredError("PDF is password-protected.")
                doc_pdf = own_fitz
            try:
                page = doc_pdf[page_index]
                raw_text = (page.get_text("text") or "").strip()
                is_scanned = len(raw_text) < 40

                # Adaptive DPI: fast 105-DPI thumbnail for clean digital pages; crisp 150-DPI when OCR is required
                render_dpi = 150 if is_scanned else 105
                pix = page.get_pixmap(dpi=render_dpi)
                pix.save(str(preview_path))
                pix = None

                if not page_tables:
                    try:
                        tabs = page.find_tables()
                        if tabs and tabs.tables:
                            for tab in tabs.tables:
                                cleaned = self._clean_table_matrix(tab.extract())
                                if cleaned and not self._looks_like_kv_box(cleaned):
                                    headers, rows = cleaned
                                    page_tables.append({
                                        "page": page_no,
                                        "headers": headers,
                                        "rows": rows,
                                        "extraction_method": "pymupdf",
                                        "confidence": 0.91,
                                    })
                    except Exception:
                        pass

                final_text = raw_text
                if is_scanned:
                    ocr_res = self.ocr.extract_text_and_boxes(preview_path, preprocess=True, deskew=True)
                    if ocr_res.get("text"):
                        final_text = ocr_res["text"]
                        ocr_engine_used = ocr_res.get("engine", "ocr")
                        ocr_boxes = ocr_res.get("boxes", [])
                        if not page_tables and ocr_boxes:
                            rebuilt = self.ocr.reconstruct_table_from_boxes(ocr_boxes)
                            if rebuilt:
                                page_tables.append({
                                    "page": page_no,
                                    "headers": rebuilt["headers"],
                                    "rows": rebuilt["rows"],
                                    "extraction_method": f"ocr_{ocr_engine_used}",
                                    "confidence": 0.85,
                                })
                else:
                    if not page_tables:
                        words = page.get_text("words") or []
                        ws_table = self._reconstruct_table_from_pdf_words(words)
                        if ws_table:
                            page_tables.append({
                                "page": page_no,
                                "headers": ws_table["headers"],
                                "rows": ws_table["rows"],
                                "extraction_method": "pymupdf_layout_grid",
                                "confidence": 0.88,
                            })

                raster_cnt = 0
                for img_idx, img_info in enumerate(page.get_images(full=True)):
                    try:
                        xref = img_info[0]
                        base_img = doc_pdf.extract_image(xref)
                        w_img, h_img = base_img.get("width", 0), base_img.get("height", 0)
                        if w_img < 45 or h_img < 45:
                            continue
                        img_ext = base_img.get("ext", "png")
                        img_file = images_dir / f"diagram_p{page_no}_{img_idx + 1}.{img_ext}"
                        img_file.write_bytes(base_img["image"])
                        raster_cnt += 1
                        page_images.append({
                            "page_number": page_no,
                            "image_path": str(img_file),
                            "original_image_path": str(img_file),
                            "filename": img_file.name,
                            "index": img_idx + 1,
                        })
                    except Exception:
                        pass

                if raster_cnt == 0:
                    try:
                        drawings = page.get_drawings() or []
                        non_trivial = [d for d in drawings if len(d.get("items", [])) >= 1]
                        if (is_scanned and len(ocr_boxes) >= 3) or (len(non_trivial) >= 16 and not page_tables):
                            diag_copy = images_dir / f"diagram_p{page_no}_vector.png"
                            diag_copy.write_bytes(preview_path.read_bytes())
                            page_images.append({
                                "page_number": page_no,
                                "image_path": str(diag_copy),
                                "original_image_path": str(diag_copy),
                                "filename": diag_copy.name,
                                "index": 1,
                                "ocr_already_run": bool(is_scanned),
                                "ocr_boxes": list(ocr_boxes) if is_scanned else None,
                            })
                    except Exception:
                        pass
            finally:
                if own_fitz is not None:
                    own_fitz.close()
        else:
            final_text = ""

        return {
            "text_page": {
                "page": page_no,
                "text": final_text,
                "is_scanned": is_scanned,
                "ocr_engine": ocr_engine_used,
                "word_count": len(final_text.split()),
                "preview_path": str(preview_path),
            },
            "tables": page_tables,
            "extracted_images": page_images,
        }

    def stitch_multipage_tables(self, tables: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """
        Detects tables spanning consecutive PDF pages:
        - Strips repeated identical header rows
        - Detects headerless continuation pages where row 0 is actually a data row,
          assigning the matching headers from the preceding page's table!
        """
        if not tables:
            return []

        stitched: List[Dict[str, Any]] = []
        for idx, tbl in enumerate(tables):
            headers = list(tbl.get("headers", []))
            rows = list(tbl.get("rows", []))

            if stitched:
                prev = stitched[-1]
                prev_headers = prev.get("headers", [])
                same_width = len(headers) == len(prev_headers) and len(headers) >= 2
                consecutive_page = tbl.get("page", 1) == prev.get("page", 1) + 1

                if same_width and consecutive_page:
                    # Case A: identical headers repeated on page N+1 -> merge or keep consistent headers
                    if [h.lower() for h in headers] == [h.lower() for h in prev_headers]:
                        tbl = {**tbl, "table_index": idx + 1}
                        stitched.append(tbl)
                        continue

                    # Case B: current 'headers' row looks like data (e.g. contains date/currency/ID-codes/numbers)
                    looks_like_data = any(
                        re.match(r"^(?:[A-Z]{1,6}[-_]\d+|\d+(?:\.\d+)?|\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4}|-?[$€£₹]\s*\d)", str(c).strip(), re.IGNORECASE)
                        for c in headers
                    )
                    if looks_like_data:
                        # Treat extracted 'headers' as the first data row and inherit prev_headers!
                        tbl = {
                            **tbl,
                            "headers": prev_headers,
                            "rows": [headers] + rows,
                            "table_index": idx + 1,
                        }
                        stitched.append(tbl)
                        continue

            tbl = {**tbl, "table_index": idx + 1}
            stitched.append(tbl)

        return stitched

    def parse_document(self, file_path: Path, images_dir: Path, password: Optional[str] = None) -> Dict[str, Any]:
        """Full synchronous parse helper (used by CLI scripts & non-PDF formats)."""
        ext = file_path.suffix.lower()
        images_dir.mkdir(parents=True, exist_ok=True)

        if ext == ".pdf":
            meta = self.inspect_pdf_metadata(file_path, password=password)
            pcount = meta["page_count"]
            text_pages, tables, images = [], [], []
            fitz_handle = None
            plumber_handle = None
            try:
                if HAS_PYMUPDF:
                    fitz_handle = fitz.open(str(file_path))
                    if fitz_handle.is_encrypted and not fitz_handle.authenticate(password or ""):
                        raise PDFPasswordRequiredError("PDF is password-protected.")
                if HAS_PDFPLUMBER:
                    try:
                        plumber_handle = pdfplumber.open(str(file_path), password=password or "")
                    except Exception:
                        plumber_handle = None
                for p_idx in range(pcount):
                    res = self.parse_pdf_page(
                        file_path,
                        images_dir,
                        p_idx,
                        password=password,
                        fitz_doc=fitz_handle,
                        plumber_pdf=plumber_handle,
                    )
                    text_pages.append(res["text_page"])
                    tables.extend(res["tables"])
                    images.extend(res["extracted_images"])
            finally:
                if fitz_handle is not None:
                    fitz_handle.close()
                if plumber_handle is not None:
                    try:
                        plumber_handle.close()
                    except Exception:
                        pass
            tables = self.stitch_multipage_tables(tables)
            return {
                "page_count": pcount,
                "text_pages": text_pages,
                "tables": tables,
                "extracted_images": images,
            }
        if ext == ".docx":
            return self._parse_docx(file_path, images_dir)
        if ext == ".doc":
            return self._parse_doc_legacy(file_path, images_dir)
        if ext == ".pptx":
            return self._parse_pptx(file_path, images_dir)
        if ext in [".xlsx", ".xls", ".xlsm", ".csv"]:
            return self._parse_tabular(file_path, images_dir)
        if ext in [".png", ".jpg", ".jpeg", ".tiff", ".tif", ".bmp", ".webp"]:
            return self._parse_image(file_path, images_dir)
        return self._parse_generic_text(file_path, images_dir)

    @staticmethod
    def _clean_table_matrix(raw_matrix: List[List[Any]]) -> Optional[Tuple[List[str], List[List[str]]]]:
        if not raw_matrix or len(raw_matrix) < 2:
            return None
        cleaned_rows: List[List[str]] = []
        for row in raw_matrix:
            if not row:
                continue
            norm_row = [" ".join(str(cell or "").split()) for cell in row]
            if any(norm_row):
                cleaned_rows.append(norm_row)
        if len(cleaned_rows) < 2:
            return None

        # Drop completely empty columns across the whole table
        max_cols = max(len(r) for r in cleaned_rows)
        padded = [r + [""] * (max_cols - len(r)) for r in cleaned_rows]
        keep_cols = [c for c in range(max_cols) if any(padded[r][c] for r in range(len(padded)))]
        if len(keep_cols) < 2:
            return None

        trimmed = [[r[c] for c in keep_cols] for r in padded]

        # Skip any leading document banner/title/metadata lines before the actual table header row
        best_hdr_idx = 0
        best_score = -1.0
        max_scan = min(5, len(trimmed) - 1)
        for r_idx in range(max_scan):
            row = trimmed[r_idx]
            non_empty = sum(1 for c in row if c.strip())
            if non_empty < 2:
                continue
            # Do not promote a data row (e.g. containing IDs/dates/plain numbers) as header over row 0 unless row 0 was a broken banner
            has_data_val = any(
                re.match(r"^(?:[A-Z]{1,6}[-_]\d+|\d+(?:\.\d+)?|\d{4}[-/]\d{1,2}[-/]\d{1,2})$", c.strip(), re.IGNORECASE)
                for c in row if c.strip()
            )
            if r_idx > 0 and has_data_val:
                continue
            tok_hits = sum(
                1 for c in row
                if any(tok in MultiFormatDocumentParser.HEADER_HINT_WORDS for tok in re.findall(r"[a-z]+", c.lower()))
            )
            # Detect broken title text split across column boundaries (e.g. "RAILWAY INT" | "ERLOCKING SIGNA")
            broken_split = any(
                row[c_i] and row[c_i + 1] and row[c_i][-1].isalpha() and row[c_i + 1][0].isalpha()
                and len(row[c_i].split()[-1]) <= 4 and len(row[c_i + 1].split()[0]) <= 12
                and row[c_i].isupper() and row[c_i + 1].isupper()
                for c_i in range(len(row) - 1)
            )
            score = (tok_hits * 3.0) + (non_empty / max(len(keep_cols), 1)) * 2.0 - (4.0 if broken_split else 0.0)
            if tok_hits >= 2 and score > best_score:
                best_score = score
                best_hdr_idx = r_idx

        if best_hdr_idx > 0:
            trimmed = trimmed[best_hdr_idx:]
            # Re-prune columns in case skipped banner spanned an unused column
            k_cols = [c for c in range(len(trimmed[0])) if any(trimmed[r][c] for r in range(len(trimmed)))]
            if len(k_cols) >= 2:
                trimmed = [[r[c] for c in k_cols] for r in trimmed]

        if len(trimmed) < 2:
            return None

        headers = [h if h else f"Col_{i+1}" for i, h in enumerate(trimmed[0])]
        rows = trimmed[1:]
        return headers, rows

    @staticmethod
    def _looks_like_kv_box(cleaned: Tuple[List[str], List[List[str]]]) -> bool:
        """Filters out small 2-column header key-value metadata boxes so they aren't confused with data tables."""
        headers, rows = cleaned
        if len(headers) == 2 and all(":" in str(h) for h in headers):
            return True
        return False

    def _is_valid_borderless_table(self, cleaned: Tuple[List[str], List[List[str]]]) -> bool:
        headers, rows = cleaned
        if len(headers) < 3 or len(rows) < 2:
            return False
        # Reject prose Key: Value blocks mistakenly split at spaces (e.g. "Document Reference: OPS-1")
        colon_rows = sum(
            1 for r in rows
            if any(re.search(r"[A-Za-z]:(?:\s|$)", str(cell)) for cell in r[:2])
        )
        if colon_rows >= max(2, len(rows) * 0.45):
            return False
        if any(str(h).strip().endswith(":") for h in headers):
            return False
        # Require either recognized header terms OR dense numeric/date cells in body rows
        header_lower = " ".join(headers).lower()
        has_header_cue = any(kw in header_lower for kw in self.HEADER_HINT_WORDS)
        numeric_cells = sum(
            1 for r in rows for cell in r if re.search(r"\d", str(cell))
        )
        density = numeric_cells / max(len(rows) * len(headers), 1)
        return has_header_cue or density >= 0.25

    def _reconstruct_table_from_pdf_words(self, words: List[Any]) -> Optional[Dict[str, Any]]:
        """Reconstructs whitespace-aligned columns from PyMuPDF word bounding boxes (x0, y0, x1, y1, text)."""
        if len(words) < 12:
            return None

        # Convert into OCRService-compatible box dicts so we reuse the exact verified grid aligner!
        boxes = []
        for w in words:
            x0, y0, x1, y1, txt = float(w[0]), float(w[1]), float(w[2]), float(w[3]), str(w[4]).strip()
            if not txt:
                continue
            boxes.append({
                "text": txt,
                "bbox": [int(x0), int(y0), max(1, int(x1 - x0)), max(1, int(y1 - y0))],
                "center": [int((x0 + x1) / 2), int((y0 + y1) / 2)],
                "confidence": 0.95,
            })

        rebuilt = OCRService.reconstruct_table_from_boxes(boxes, min_rows=4, min_cols=3)
        if not rebuilt:
            return None
        cleaned = (rebuilt["headers"], rebuilt["rows"])
        if self._is_valid_borderless_table(cleaned):
            return rebuilt
        return None

    def _parse_docx(self, file_path: Path, images_dir: Path) -> Dict[str, Any]:
        if not HAS_DOCX:
            return self._parse_generic_text(file_path, images_dir)
        try:
            doc = docx.Document(str(file_path))
            full_paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
            combined_text = "\n\n".join(full_paras)

            tables = []
            for t_idx, tbl in enumerate(doc.tables):
                raw_mat = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
                cleaned = self._clean_table_matrix(raw_mat)
                if cleaned:
                    headers, rows = cleaned
                    tables.append({
                        "page": 1,
                        "table_index": t_idx + 1,
                        "headers": headers,
                        "rows": rows,
                        "extraction_method": "python-docx",
                        "confidence": 0.96,
                    })

            extracted_images = []
            img_counter = 0
            for rel in doc.part.rels.values():
                if "image" in getattr(rel, "target_ref", "").lower():
                    try:
                        img_counter += 1
                        blob = rel.target_part.blob
                        ext = Path(rel.target_ref).suffix or ".png"
                        out_img = images_dir / f"diagram_p1_{img_counter}{ext}"
                        out_img.write_bytes(blob)
                        extracted_images.append({
                            "page_number": 1,
                            "image_path": str(out_img),
                            "filename": out_img.name,
                            "index": img_counter,
                        })
                    except Exception:
                        pass

            preview_path = images_dir / "page_1.png"
            self._render_text_to_image(combined_text[:1600], preview_path)

            return {
                "page_count": 1,
                "text_pages": [{
                    "page": 1,
                    "text": combined_text,
                    "is_scanned": False,
                    "ocr_engine": "python-docx",
                    "word_count": len(combined_text.split()),
                    "preview_path": str(preview_path),
                }],
                "tables": tables,
                "extracted_images": extracted_images,
            }
        except Exception as e:
            logger.error(f"Error parsing docx {file_path}: {e}")
            return self._parse_generic_text(file_path, images_dir)

    def _parse_pptx(self, file_path: Path, images_dir: Path) -> Dict[str, Any]:
        if not HAS_PPTX:
            return self._parse_generic_text(file_path, images_dir)
        try:
            prs = pptx.Presentation(str(file_path))
            slide_count = max(len(prs.slides), 1)
            text_pages, tables, extracted_images = [], [], []
            for s_idx, slide in enumerate(prs.slides):
                slide_no = s_idx + 1
                slide_texts = []
                img_idx = 0
                for shape in slide.shapes:
                    if getattr(shape, "has_text_frame", False):
                        for paragraph in shape.text_frame.paragraphs:
                            if paragraph.text.strip():
                                slide_texts.append(paragraph.text.strip())
                    if getattr(shape, "has_table", False):
                        tbl = shape.table
                        raw_mat = [[cell.text.strip() for cell in row.cells] for row in tbl.rows]
                        cleaned = self._clean_table_matrix(raw_mat)
                        if cleaned:
                            headers, rows = cleaned
                            tables.append({
                                "page": slide_no,
                                "table_index": len(tables) + 1,
                                "headers": headers,
                                "rows": rows,
                                "extraction_method": "python-pptx",
                                "confidence": 0.95,
                            })
                    if getattr(shape, "shape_type", None) == 13:
                        try:
                            img_idx += 1
                            ext = shape.image.ext or "png"
                            img_file = images_dir / f"diagram_p{slide_no}_{img_idx}.{ext}"
                            img_file.write_bytes(shape.image.blob)
                            extracted_images.append({
                                "page_number": slide_no,
                                "image_path": str(img_file),
                                "filename": img_file.name,
                                "index": img_idx,
                            })
                        except Exception:
                            pass

                combined = "\n".join(slide_texts)
                preview_path = images_dir / f"page_{slide_no}.png"
                self._render_text_to_image(f"Slide {slide_no}\n\n" + combined[:1400], preview_path)
                text_pages.append({
                    "page": slide_no,
                    "text": combined,
                    "is_scanned": False,
                    "ocr_engine": "python-pptx",
                    "word_count": len(combined.split()),
                    "preview_path": str(preview_path),
                })

            return {
                "page_count": slide_count,
                "text_pages": text_pages,
                "tables": tables,
                "extracted_images": extracted_images,
            }
        except Exception as e:
            logger.error(f"Error parsing pptx {file_path}: {e}")
            return self._parse_generic_text(file_path, images_dir)

    def _parse_doc_legacy(self, file_path: Path, images_dir: Path) -> Dict[str, Any]:
        """Extracts clean readable text and tables from legacy .doc (RTF, UTF-16LE Word stream, or ASCII)."""
        raw = file_path.read_bytes()
        text = ""
        # Some .doc files are RTF or DOCX with .doc extension
        if raw.startswith(b"PK\x03\x04") and HAS_DOCX:
            return self._parse_docx(file_path, images_dir)
        head_str = raw[:32].decode("ascii", errors="ignore")
        if head_str.lstrip().startswith("{\\rtf"):
            s = raw.decode("cp1252", errors="replace")
            s = re.sub(r"\\par\b", "\n", s)
            s = re.sub(r"\\tab\b", "\t", s)
            s = re.sub(r"\\[a-zA-Z]+-?\d* ?|[{}]", "", s)
            text = s.strip()
        else:
            # Extract clean printable ASCII / UTF-16LE segments from OLE2 binary .doc
            ascii_runs = re.findall(r"[A-Za-z0-9][A-Za-z0-9\s.,;:\-/()$%&#+@=\t]{12,}", raw.decode("latin-1", errors="ignore"))
            u16_text = raw.decode("utf-16-le", errors="ignore")
            u16_runs = re.findall(r"[A-Za-z0-9][A-Za-z0-9\s.,;:\-/()$%&#+@=\t]{12,}", u16_text)
            best_runs = u16_runs if sum(len(x) for x in u16_runs) > sum(len(x) for x in ascii_runs) else ascii_runs
            filtered = [
                r.strip() for r in best_runs
                if not any(noise in r for noise in ("Microsoft Word", "Root Entry", "WordDocument", "SummaryInformation"))
            ]
            text = "\n".join(filtered) if filtered else raw.decode("utf-8", errors="replace")

        tables = self._extract_delimited_tables_from_text(text)
        preview_path = images_dir / "page_1.png"
        self._render_text_to_image(text[:1600], preview_path)
        return {
            "page_count": 1,
            "text_pages": [{
                "page": 1,
                "text": text,
                "is_scanned": False,
                "ocr_engine": "legacy_doc",
                "word_count": len(text.split()),
                "preview_path": str(preview_path),
            }],
            "tables": tables,
            "extracted_images": [],
        }

    def _parse_tabular(self, file_path: Path, images_dir: Path) -> Dict[str, Any]:
        ext = file_path.suffix.lower()
        tables, text_pages = [], []
        try:
            if ext == ".csv":
                df = None
                if HAS_EXCEL_PANDAS:
                    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
                        try:
                            df = pd.read_csv(str(file_path), encoding=enc, sep=None, engine="python").fillna("")
                            break
                        except Exception:
                            df = None
                if df is not None:
                    headers = [str(c) for c in df.columns]
                    rows = [[str(v) for v in r] for r in df.values.tolist()]
                    txt = f"CSV Sheet: {file_path.name}\n" + df.to_string(index=False)
                else:
                    import csv
                    raw_txt = file_path.read_text(encoding="utf-8-sig", errors="replace")
                    parsed_rows = list(csv.reader(raw_txt.splitlines()))
                    headers = parsed_rows[0] if parsed_rows else []
                    rows = parsed_rows[1:] if len(parsed_rows) > 1 else []
                    txt = f"CSV Sheet: {file_path.name}\n" + raw_txt
                if headers or rows:
                    tables.append({
                        "page": 1,
                        "table_index": 1,
                        "sheet_name": file_path.stem,
                        "headers": headers,
                        "rows": rows,
                        "extraction_method": "pandas_csv",
                        "confidence": 0.99,
                    })
                prev = images_dir / "page_1.png"
                self._render_text_to_image(txt[:1600], prev)
                text_pages.append({
                    "page": 1,
                    "text": txt,
                    "is_scanned": False,
                    "ocr_engine": "pandas_csv",
                    "word_count": len(txt.split()),
                    "preview_path": str(prev),
                })
            elif ext in (".xlsx", ".xlsm"):
                import openpyxl
                wb = openpyxl.load_workbook(str(file_path), read_only=True, data_only=True)
                try:
                    for s_idx, sheet_name in enumerate(wb.sheetnames):
                        ws = wb[sheet_name]
                        all_rows = [
                            ["" if c is None else str(c).strip() for c in r]
                            for r in ws.iter_rows(values_only=True)
                        ]
                        all_rows = [r for r in all_rows if any(r)]
                        headers = all_rows[0] if all_rows else []
                        rows = all_rows[1:] if len(all_rows) > 1 else []
                        page_no = s_idx + 1
                        if headers:
                            tables.append({
                                "page": page_no,
                                "table_index": page_no,
                                "sheet_name": sheet_name,
                                "headers": headers,
                                "rows": rows,
                                "extraction_method": "openpyxl_excel",
                                "confidence": 0.99,
                            })
                        lines = [" | ".join(headers)] + [" | ".join(r) for r in rows[:200]] if headers else []
                        txt = f"Worksheet: {sheet_name}\n" + "\n".join(lines)
                        prev = images_dir / f"page_{page_no}.png"
                        self._render_text_to_image(txt[:1600], prev)
                        text_pages.append({
                            "page": page_no,
                            "text": txt,
                            "is_scanned": False,
                            "ocr_engine": "openpyxl_excel",
                            "word_count": len(txt.split()),
                            "preview_path": str(prev),
                        })
                finally:
                    wb.close()
            else:
                # Legacy .xls via xlrd/pandas or HTML/tab fallback
                loaded = False
                if HAS_EXCEL_PANDAS:
                    try:
                        excel_file = pd.ExcelFile(str(file_path))
                        for s_idx, sheet_name in enumerate(excel_file.sheet_names):
                            df = pd.read_excel(excel_file, sheet_name=sheet_name).fillna("")
                            headers = [str(c) for c in df.columns]
                            rows = [[str(v) for v in r] for r in df.values.tolist()]
                            page_no = s_idx + 1
                            tables.append({
                                "page": page_no,
                                "table_index": page_no,
                                "sheet_name": sheet_name,
                                "headers": headers,
                                "rows": rows,
                                "extraction_method": "pandas_excel",
                                "confidence": 0.99,
                            })
                            txt = f"Worksheet: {sheet_name}\n" + df.to_string(index=False)
                            prev = images_dir / f"page_{page_no}.png"
                            self._render_text_to_image(txt[:1600], prev)
                            text_pages.append({
                                "page": page_no,
                                "text": txt,
                                "is_scanned": False,
                                "ocr_engine": "pandas_excel",
                                "word_count": len(txt.split()),
                                "preview_path": str(prev),
                            })
                        loaded = True
                    except Exception:
                        loaded = False
                if not loaded:
                    return self._parse_generic_text(file_path, images_dir)
            return {
                "page_count": max(len(text_pages), 1),
                "text_pages": text_pages,
                "tables": tables,
                "extracted_images": [],
            }
        except Exception as e:
            logger.error(f"Error parsing tabular file {file_path}: {e}")
            return self._parse_generic_text(file_path, images_dir)

    def _parse_image(self, file_path: Path, images_dir: Path) -> Dict[str, Any]:
        import cv2
        import numpy as np
        from PIL import ImageSequence

        text_pages: List[Dict[str, Any]] = []
        tables: List[Dict[str, Any]] = []
        extracted_images: List[Dict[str, Any]] = []
        failed_pages: List[Dict[str, Any]] = []

        # Supports single images (PNG/JPG/BMP/WEBP) AND multi-frame TIFFs cleanly
        frames_rgb: List[Image.Image] = []
        try:
            with Image.open(str(file_path)) as pil_im:
                for idx, frame in enumerate(ImageSequence.Iterator(pil_im)):
                    if idx >= 50:
                        break
                    frames_rgb.append(frame.convert("RGB"))
        except Exception as img_exc:
            failed_pages.append({"page": 1, "error": f"Image unreadable or corrupted: {img_exc}"})
            return {
                "page_count": 1,
                "text_pages": [{
                    "page": 1,
                    "text": "",
                    "is_scanned": True,
                    "ocr_engine": "failed",
                    "word_count": 0,
                    "preview_path": "",
                    "error": str(img_exc),
                }],
                "tables": [],
                "extracted_images": [],
                "failed_pages": failed_pages,
            }

        for page_no, pil_frame in enumerate(frames_rgb or [], start=1):
            preview_path = images_dir / f"page_{page_no}.png"
            diag_path = images_dir / f"diagram_p{page_no}_1.png"
            pil_frame.save(str(preview_path), format="PNG")

            img_cv = cv2.cvtColor(np.array(pil_frame), cv2.COLOR_RGB2BGR)
            proc_img = self.ocr.preprocess_image(img_cv, deskew=True)
            ocr_res = self.ocr.extract_text_and_boxes(proc_img, preprocess=False, deskew=False)
            cv2.imwrite(str(diag_path), proc_img)
            del img_cv, proc_img

            ocr_text = ocr_res.get("text", "")
            boxes = ocr_res.get("boxes", [])
            if not ocr_text.strip():
                failed_pages.append({"page": page_no, "error": "No readable text detected in image frame"})

            if boxes:
                rebuilt_tbl = self.ocr.reconstruct_table_from_boxes(boxes, min_rows=2, min_cols=2)
                if rebuilt_tbl:
                    tables.append({
                        "page": page_no,
                        "table_index": len(tables) + 1,
                        "headers": rebuilt_tbl["headers"],
                        "rows": rebuilt_tbl["rows"],
                        "extraction_method": f"ocr_{ocr_res.get('engine', 'rapidocr')}",
                        "confidence": 0.87,
                    })

            text_pages.append({
                "page": page_no,
                "text": ocr_text,
                "is_scanned": True,
                "ocr_engine": ocr_res.get("engine", "ocr"),
                "word_count": len(ocr_text.split()),
                "preview_path": str(preview_path),
                "avg_confidence": ocr_res.get("avg_confidence", 0.0),
                "rotation_applied": ocr_res.get("rotation_applied", 0),
            })
            extracted_images.append({
                "page_number": page_no,
                "image_path": str(diag_path),
                "original_image_path": str(preview_path),
                "filename": preview_path.name,
                "index": 1,
                "ocr_already_run": True,
                "ocr_boxes": list(boxes),
            })

        return {
            "page_count": max(len(text_pages), 1),
            "text_pages": text_pages,
            "tables": tables,
            "extracted_images": extracted_images,
            "failed_pages": failed_pages,
        }

    @classmethod
    def _extract_delimited_tables_from_text(cls, content: str) -> List[Dict[str, Any]]:
        """Detects pipe-separated, tab-separated, or multi-row CSV tables inside plain text files."""
        tables: List[Dict[str, Any]] = []
        lines = [ln.strip() for ln in (content or "").splitlines() if ln.strip()]
        for delim in ("|", "\t", ","):
            block: List[List[str]] = []
            for ln in lines:
                if delim == "|" and ln.startswith("|") and ln.endswith("|") and set(ln.replace("|", "").replace("-", "").replace(":", "").strip()) == set():
                    continue
                if ln.count(delim) >= 1:
                    cells = [c.strip() for c in ln.strip("|").split(delim)]
                    if len(cells) >= 2:
                        block.append(cells)
                elif len(block) >= 2:
                    cleaned = cls._clean_table_matrix(block)
                    if cleaned:
                        headers, rows = cleaned
                        tables.append({
                            "page": 1,
                            "table_index": len(tables) + 1,
                            "headers": headers,
                            "rows": rows,
                            "extraction_method": f"text_delimited_{repr(delim)}",
                            "confidence": 0.9,
                        })
                    block = []
                else:
                    block = []
            if len(block) >= 2:
                cleaned = cls._clean_table_matrix(block)
                if cleaned:
                    headers, rows = cleaned
                    tables.append({
                        "page": 1,
                        "table_index": len(tables) + 1,
                        "headers": headers,
                        "rows": rows,
                        "extraction_method": f"text_delimited_{repr(delim)}",
                        "confidence": 0.9,
                    })
            if tables:
                break
        return tables

    def _parse_generic_text(self, file_path: Path, images_dir: Path) -> Dict[str, Any]:
        content = ""
        for enc in ("utf-8-sig", "utf-8", "cp1252", "latin-1"):
            try:
                content = file_path.read_text(encoding=enc)
                break
            except Exception:
                continue
        if not content:
            content = file_path.read_text(encoding="utf-8", errors="replace")
        tables = self._extract_delimited_tables_from_text(content)
        preview_path = images_dir / "page_1.png"
        self._render_text_to_image(content[:1600], preview_path)
        return {
            "page_count": 1,
            "text_pages": [{
                "page": 1,
                "text": content,
                "is_scanned": False,
                "ocr_engine": "text",
                "word_count": len(content.split()),
                "preview_path": str(preview_path),
            }],
            "tables": tables,
            "extracted_images": [],
        }

    @staticmethod
    def _render_text_to_image(text: str, output_path: Path):
        img = Image.new("RGB", (850, 1100), color="#F8FAFC")
        draw = ImageDraw.Draw(img)
        draw.rectangle([20, 20, 830, 1080], outline="#CBD5E1", fill="#FFFFFF")
        y = 45
        for line in text.split("\n")[:40]:
            draw.text((40, y), line[:96], fill="#0F172A")
            y += 24
        output_path.parent.mkdir(parents=True, exist_ok=True)
        img.save(str(output_path))
