"""
Large-Format Engineering PDF Inspector & High-Resolution Tiled Spatial OCR Pipeline (Phase 4).

Inspects PDF page geometry (width, height, orientation, vector drawings, embedded images,
stroke colors), filters out outer page border boxes, runs overlapping high-resolution tiled OCR
preserving exact PDF page coordinates (x, y, width, height, confidence), and extracts zoomed
vector table cells while staying memory-bounded on 512 MB containers.
"""

from __future__ import annotations

import gc
import logging
import math
import os
import re
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import cv2
import fitz
import numpy as np

from app.services.ocr_service import OCRService

logger = logging.getLogger(__name__)


# Partial transliteration aids for legacy CAD "Shusha" ASCII-encoded Devanagari strings
_SHUSHA_GLOSS_MAP: Tuple[Tuple[str, str], ...] = (
    ("galagailayaa", "गालगलिया (Galgalia)"),
    ("kiThar", "कटिहार (Katihar)"),
    ("zakurgaMja", "ठाकुरगंज (Thakurganj)"),
    ("zakaurgaMja", "ठाकुरगंज (Thakurganj)"),
    ("isalaIgauD", "सिलीगुड़ी (Siliguri)"),
    ("isalaIgau", "सिलीगुड़ी (Siliguri)"),
    ("maMDla", "मंडल (Division)"),
    ("pUvaao-", "पूर्वोत्तर सीमा (N.F.)"),
    ("rola", "रेल (Rail)"),
    ("kailaMga", "कॉलिंग (Calling-On)"),
    ("isaganala", "सिग्नल (Signal)"),
    ("baaoD-", "बोर्ड (Board)"),
    ("$koM", "रुकें (Stop)"),
)


class EngineeringPdfInspector:
    """High-resolution tiled spatial extractor for CAD/engineering & railway signalling PDFs."""

    def __init__(self, ocr_service: Optional[OCRService] = None):
        self.ocr = ocr_service or OCRService()

    @staticmethod
    def inspect_pdf_pages(file_path: Path) -> List[Dict[str, Any]]:
        """Lightweight metadata & vector geometry inspection across all PDF pages."""
        metrics: List[Dict[str, Any]] = []
        try:
            doc = fitz.open(str(file_path))
            try:
                for idx in range(len(doc)):
                    page = doc[idx]
                    rect = page.rect
                    w_pt = float(rect.width or 0.0)
                    h_pt = float(rect.height or 0.0)
                    min_side = max(min(w_pt, h_pt), 1.0)
                    max_side = max(w_pt, h_pt)
                    aspect = round(w_pt / max(h_pt, 1.0), 3)
                    words = page.get_text("words") or []
                    drawings = page.get_drawings() or []
                    images = page.get_images() or []

                    red_strokes = 0
                    black_strokes = 0
                    green_strokes = 0
                    other_strokes = 0
                    for d in drawings[:25000]:
                        col = d.get("color") or d.get("fill")
                        if not col or not isinstance(col, (tuple, list)) or len(col) < 3:
                            other_strokes += 1
                            continue
                        r, g, b = float(col[0]), float(col[1]), float(col[2])
                        if r > 0.65 and g < 0.35 and b < 0.35:
                            red_strokes += 1
                        elif g > 0.55 and r < 0.45 and b < 0.45:
                            green_strokes += 1
                        elif r < 0.25 and g < 0.25 and b < 0.25:
                            black_strokes += 1
                        else:
                            other_strokes += 1

                    word_count = len(words)
                    drawing_count = len(drawings)
                    is_large_sheet = (
                        max_side >= 1400.0
                        or (drawing_count >= 1500 and (aspect >= 1.75 or word_count < 800))
                    )
                    metrics.append({
                        "page": idx + 1,
                        "width_pt": round(w_pt, 2),
                        "height_pt": round(h_pt, 2),
                        "aspect_ratio": aspect,
                        "max_aspect_ratio": round(max_side / min_side, 3),
                        "orientation": "landscape" if w_pt >= h_pt else "portrait",
                        "word_count": word_count,
                        "has_selectable_text": word_count >= 15,
                        "is_scanned": word_count < 12 and len(images) >= 1,
                        "has_vector_drawings": drawing_count >= 100,
                        "vector_drawing_count": drawing_count,
                        "embedded_image_count": len(images),
                        "red_strokes": red_strokes,
                        "black_strokes": black_strokes,
                        "green_strokes": green_strokes,
                        "other_strokes": other_strokes,
                        "is_large_engineering_sheet": is_large_sheet,
                    })
                    try:
                        fitz.TOOLS.store_shrink(100)
                    except Exception:
                        pass
            finally:
                doc.close()
        except Exception as exc:
            logger.warning(f"inspect_pdf_pages failed for {file_path}: {exc}")
        return metrics

    @staticmethod
    def _decode_shusha_gloss(text: str) -> Optional[str]:
        hits = [gloss for key, gloss in _SHUSHA_GLOSS_MAP if key in text]
        if hits:
            return "; ".join(dict.fromkeys(hits))
        return None

    @staticmethod
    def _extract_digital_spans(page: fitz.Page, page_no: int) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
        """
        Extracts PyMuPDF digital spans with exact visual-space coordinates (accounting for
        page rotation via page.rotation_matrix) and readable Shusha Hindi annotations.
        """
        spans: List[Dict[str, Any]] = []
        hindi_spans: List[Dict[str, Any]] = []
        raw_dict = page.get_text("dict") or {}
        rot = int(getattr(page, "rotation", 0) or 0)
        rot_mat = getattr(page, "rotation_matrix", None) if rot else None
        for block in raw_dict.get("blocks", []):
            if block.get("type", 0) != 0:
                continue
            for line in block.get("lines", []):
                dir_vec = line.get("dir", (1.0, 0.0))
                angle = round(math.degrees(math.atan2(float(dir_vec[1]), float(dir_vec[0]))), 1)
                for sp in line.get("spans", []):
                    txt = str(sp.get("text") or "").strip()
                    if not txt:
                        continue
                    bbox = sp.get("bbox", [0.0, 0.0, 0.0, 0.0])
                    rect = fitz.Rect(float(bbox[0]), float(bbox[1]), float(bbox[2]), float(bbox[3]))
                    if rot_mat is not None:
                        try:
                            rect = rect * rot_mat
                        except Exception:
                            pass
                    x0, y0, x1, y1 = float(rect.x0), float(rect.y0), float(rect.x1), float(rect.y1)
                    font = str(sp.get("font") or "")
                    entry = {
                        "page": page_no,
                        "text": txt,
                        "x": round(x0, 2),
                        "y": round(y0, 2),
                        "width": round(max(1.0, x1 - x0), 2),
                        "height": round(max(1.0, y1 - y0), 2),
                        "cx": round((x0 + x1) / 2.0, 2),
                        "cy": round((y0 + y1) / 2.0, 2),
                        "angle": angle,
                        "font": font,
                        "confidence": 0.99,
                        "source": "digital_text",
                    }
                    spans.append(entry)
                    if "shusha" in font.lower() or any(k in txt for k, _ in _SHUSHA_GLOSS_MAP):
                        gloss = EngineeringPdfInspector._decode_shusha_gloss(txt)
                        hindi_spans.append({**entry, "gloss": gloss or "Devanagari (Shusha CAD font)"})
        return spans, hindi_spans

    @staticmethod
    def _is_outer_border_table(bbox: Tuple[float, float, float, float], page_w: float, page_h: float) -> bool:
        """Filters out outer title/drawing border boxes that wrap >72% of the full sheet."""
        if not bbox or page_w <= 0 or page_h <= 0:
            return False
        tw = max(0.0, float(bbox[2]) - float(bbox[0]))
        th = max(0.0, float(bbox[3]) - float(bbox[1]))
        return (tw / page_w) >= 0.72 and (th / page_h) >= 0.72

    @staticmethod
    def _box_iou(a: Dict[str, Any], b: Dict[str, Any]) -> float:
        ax0, ay0 = float(a["x"]), float(a["y"])
        ax1, ay1 = ax0 + float(a["width"]), ay0 + float(a["height"])
        bx0, by0 = float(b["x"]), float(b["y"])
        bx1, by1 = bx0 + float(b["width"]), by0 + float(b["height"])
        ix0, iy0 = max(ax0, bx0), max(ay0, by0)
        ix1, iy1 = min(ax1, bx1), min(ay1, by1)
        if ix1 <= ix0 or iy1 <= iy0:
            return 0.0
        inter = (ix1 - ix0) * (iy1 - iy0)
        area_a = max(1.0, (ax1 - ax0) * (ay1 - ay0))
        area_b = max(1.0, (bx1 - bx0) * (by1 - by0))
        return inter / max(min(area_a, area_b), 1.0)

    def _run_ocr_on_clip(
        self,
        page: fitz.Page,
        clip_rect: fitz.Rect,
        zoom: float = 1.75,
        page_no: int = 1,
        source_tag: str = "tiled_ocr",
    ) -> Tuple[str, List[Dict[str, Any]], float]:
        """Renders one clip rectangle, runs OCR cleanly, maps boxes to page coordinates, frees RAM."""
        pix = page.get_pixmap(clip=clip_rect, matrix=fitz.Matrix(zoom, zoom), alpha=False)
        try:
            arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
            if float(np.std(arr)) < 3.5:
                return "", [], 0.0
            ink_ratio = float(np.mean(arr < 240))
            if ink_ratio < 0.0015:
                return "", [], 0.0
            bgr = arr[:, :, ::-1].copy()
        finally:
            del pix

        try:
            # Avoid preprocess downscaling for crisp tiles that fit under 2000px; enhance faint strokes lightly
            max_side = max(bgr.shape[:2])
            if max_side <= 2000:
                gray = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
                clahe = cv2.createCLAHE(clipLimit=1.8, tileGridSize=(8, 8))
                enhanced = cv2.cvtColor(clahe.apply(gray), cv2.COLOR_GRAY2BGR)
                res = self.ocr.extract_text_and_boxes(enhanced, preprocess=False, deskew=False)
                del gray, enhanced
            else:
                res = self.ocr.extract_text_and_boxes(bgr, preprocess=True, deskew=False)
        finally:
            del bgr
            gc.collect()

        mapped_boxes: List[Dict[str, Any]] = []
        inv_zoom = 1.0 / zoom
        for b in res.get("boxes", []):
            bx, by, bw, bh = b["bbox"]
            px = round(float(clip_rect.x0) + bx * inv_zoom, 2)
            py = round(float(clip_rect.y0) + by * inv_zoom, 2)
            pw = round(max(1.0, bw * inv_zoom), 2)
            ph = round(max(1.0, bh * inv_zoom), 2)
            mapped_boxes.append({
                "page": page_no,
                "text": str(b.get("text") or "").strip(),
                "x": px,
                "y": py,
                "width": pw,
                "height": ph,
                "cx": round(px + pw / 2.0, 2),
                "cy": round(py + ph / 2.0, 2),
                "confidence": float(b.get("confidence", 0.0)),
                "source": source_tag,
            })

        return str(res.get("text") or ""), mapped_boxes, float(res.get("avg_confidence", 0.0))

    def _extract_subtable_crops(
        self,
        page: fitz.Page,
        page_no: int,
        pdfplumber_tables: List[Dict[str, Any]],
    ) -> List[Dict[str, Any]]:
        """
        Zooms into genuinely internal vector sub-tables (excluding outer page borders)
        so SHX vector-stroke cell values (like Signal Aspect Control Charts) are read cleanly.
        """
        page_w = float(page.rect.width or 1.0)
        page_h = float(page.rect.height or 1.0)
        zoomed_tables: List[Dict[str, Any]] = []

        for tbl_idx, tbl in enumerate(pdfplumber_tables or [], start=1):
            bbox = tbl.get("bbox")
            if not bbox or len(bbox) != 4:
                continue
            if self._is_outer_border_table(bbox, page_w, page_h):
                continue
            bw = float(bbox[2]) - float(bbox[0])
            bh = float(bbox[3]) - float(bbox[1])
            if bw < 60.0 or bh < 50.0:
                continue

            pad = 8.0
            clip = fitz.Rect(
                max(0.0, float(bbox[0]) - pad),
                max(0.0, float(bbox[1]) - pad),
                min(page_w, float(bbox[2]) + pad),
                min(page_h, float(bbox[3]) + pad),
            )
            zoom = 2.6 if max(bw, bh) < 750 else 1.8
            txt, ocr_boxes, avg_conf = self._run_ocr_on_clip(
                page, clip, zoom=zoom, page_no=page_no, source_tag="vector_table"
            )

            # Group boxes into spatial lines by y-coordinate for table row preservation
            rows_grouped: List[Dict[str, Any]] = []
            if ocr_boxes:
                sorted_b = sorted(ocr_boxes, key=lambda b: (b["cy"], b["x"]))
                lines: List[List[Dict[str, Any]]] = []
                for b in sorted_b:
                    placed = False
                    for ln in lines:
                        ref_y = sum(it["cy"] for it in ln) / len(ln)
                        tol = max(10.0, float(b["height"]) * 0.7)
                        if abs(b["cy"] - ref_y) <= tol:
                            ln.append(b)
                            placed = True
                            break
                    if not placed:
                        lines.append([b])
                for ln in lines:
                    ln.sort(key=lambda b: b["x"])
                    rows_grouped.append({
                        "y": round(sum(it["y"] for it in ln) / len(ln), 2),
                        "cells": [{"text": it["text"], "x": it["x"], "y": it["y"], "conf": it["confidence"]} for it in ln],
                        "line_text": "  ".join(it["text"] for it in ln),
                    })

            zoomed_tables.append({
                "page": page_no,
                "table_index": tbl_idx,
                "bbox": [round(float(v), 2) for v in bbox],
                "ocr_text": txt,
                "avg_confidence": avg_conf,
                "boxes": ocr_boxes,
                "rows_grouped": rows_grouped,
                "raw_pdfplumber_rows": tbl.get("raw_rows", []),
            })
        return zoomed_tables

    @staticmethod
    def _detect_internal_subtable_bboxes(file_path: Path, page_numbers: List[int]) -> Dict[int, List[Dict[str, Any]]]:
        """Runs pdfplumber table box detection only on specified pages and filters out outer page frames."""
        result: Dict[int, List[Dict[str, Any]]] = {}
        try:
            import pdfplumber
            with pdfplumber.open(str(file_path)) as pp:
                for p_no in page_numbers:
                    if p_no < 1 or p_no > len(pp.pages):
                        continue
                    page = pp.pages[p_no - 1]
                    pw, ph = float(page.width or 1.0), float(page.height or 1.0)
                    boxes: List[Dict[str, Any]] = []
                    try:
                        for tb in page.find_tables() or []:
                            bbox = getattr(tb, "bbox", None)
                            if not bbox or len(bbox) != 4:
                                continue
                            if EngineeringPdfInspector._is_outer_border_table(bbox, pw, ph):
                                continue
                            raw_rows = tb.extract() or []
                            boxes.append({
                                "bbox": [float(v) for v in bbox],
                                "raw_rows": raw_rows,
                            })
                    except Exception as tb_exc:
                        logger.debug(f"Subtable detection skipped on p{p_no}: {tb_exc}")
                    result[p_no] = boxes
                    try:
                        page.flush_cache()
                    except Exception:
                        pass
        except Exception as exc:
            logger.warning(f"pdfplumber subtable scan failed for {file_path}: {exc}")
        return result

    @staticmethod
    def _extract_vector_segments(page: fitz.Page, page_no: int) -> Dict[str, Any]:
        """
        Extracts CAD vector track corridors, turnout diagonals, and crossing lines in visual page
        coordinates, separating proposed (red), dismantled (green), and existing (black) work.
        """
        w_pt = float(page.rect.width or 1.0)
        h_pt = float(page.rect.height or 1.0)
        rot = int(getattr(page, "rotation", 0) or 0)
        rot_mat = getattr(page, "rotation_matrix", None) if rot else None

        horiz: List[Dict[str, Any]] = []
        turnout_diags: List[Dict[str, Any]] = []
        crossings: List[Dict[str, Any]] = []

        drawings = page.get_drawings() or []
        for d in drawings[:30000]:
            col = d.get("color") or d.get("fill")
            color_tag = "black"
            if isinstance(col, (tuple, list)) and len(col) >= 3:
                r, g, b = float(col[0]), float(col[1]), float(col[2])
                if r > 0.65 and g < 0.35 and b < 0.35:
                    color_tag = "red"
                elif g > 0.55 and r < 0.45 and b < 0.45:
                    color_tag = "green"
                elif r < 0.30 and g < 0.30 and b < 0.30:
                    color_tag = "black"
                else:
                    color_tag = "other"

            for item in d.get("items") or []:
                if not item or item[0] != "l":
                    continue
                p1, p2 = item[1], item[2]
                if rot_mat is not None:
                    p1 = p1 * rot_mat
                    p2 = p2 * rot_mat
                x1, y1 = float(p1.x), float(p1.y)
                x2, y2 = float(p2.x), float(p2.y)
                dx = x2 - x1
                dy = y2 - y1
                length = math.hypot(dx, dy)
                if length < 22.0:
                    continue
                # Skip outer drawing sheet border strokes
                if length >= 0.85 * w_pt or (min(y1, y2) <= 0.035 * h_pt and length >= 200) or (max(y1, y2) >= 0.96 * h_pt and length >= 200):
                    continue
                angle = math.degrees(math.atan2(abs(dy), max(abs(dx), 1e-6)))
                seg = {
                    "page": page_no,
                    "x1": round(min(x1, x2), 1),
                    "y1": round(y1 if x1 <= x2 else y2, 1),
                    "x2": round(max(x1, x2), 1),
                    "y2": round(y2 if x1 <= x2 else y1, 1),
                    "length": round(length, 1),
                    "angle": round(angle, 1),
                    "color": color_tag,
                }
                if angle <= 5.5 and length >= 45.0:
                    horiz.append(seg)
                elif 7.5 <= angle <= 48.0 and 22.0 <= length <= 420.0:
                    turnout_diags.append(seg)
                elif angle >= 65.0 and 35.0 <= length <= 0.72 * h_pt:
                    crossings.append(seg)

        # Cluster collinear horizontal segments into track corridors within the yard/track band
        corridors: List[Dict[str, Any]] = []
        horiz.sort(key=lambda s: ((s["y1"] + s["y2"]) / 2.0, s["x1"]))
        for s in horiz:
            ymid = (s["y1"] + s["y2"]) / 2.0
            placed = False
            for c in corridors:
                if abs(c["y"] - ymid) <= 4.5 and s["x1"] <= c["x_end"] + 160.0 and s["x2"] >= c["x_start"] - 160.0:
                    c["x_start"] = min(c["x_start"], s["x1"])
                    c["x_end"] = max(c["x_end"], s["x2"])
                    c["total_length"] += s["length"]
                    c["segments"] += 1
                    if s["color"] == "red":
                        c["red_segments"] += 1
                    elif s["color"] == "green":
                        c["green_segments"] += 1
                    else:
                        c["black_segments"] += 1
                    placed = True
                    break
            if not placed:
                corridors.append({
                    "page": page_no,
                    "y": round(ymid, 1),
                    "x_start": s["x1"],
                    "x_end": s["x2"],
                    "total_length": round(s["length"], 1),
                    "segments": 1,
                    "red_segments": 1 if s["color"] == "red" else 0,
                    "green_segments": 1 if s["color"] == "green" else 0,
                    "black_segments": 1 if s["color"] not in ("red", "green") else 0,
                })

        # Keep substantial horizontal track corridors (ignore small table box underlines)
        track_corridors = [
            c for c in corridors
            if (c["x_end"] - c["x_start"]) >= max(240.0, 0.08 * w_pt)
            and (0.14 * h_pt <= c["y"] <= 0.78 * h_pt)
        ]
        track_corridors.sort(key=lambda c: c["y"])
        return {
            "page": page_no,
            "width_pt": round(w_pt, 2),
            "height_pt": round(h_pt, 2),
            "track_corridors": track_corridors[:40],
            "turnout_diagonals": sorted(turnout_diags, key=lambda s: s["length"], reverse=True)[:180],
            "crossings": sorted(crossings, key=lambda s: s["length"], reverse=True)[:80],
        }

    def extract_engineering_document(
        self,
        file_path: Path,
        page_metrics: Optional[List[Dict[str, Any]]] = None,
        pdfplumber_table_bboxes: Optional[Dict[int, List[Dict[str, Any]]]] = None,
    ) -> Dict[str, Any]:
        """
        Full coordinate-aware extraction pass across large engineering / railway drawing sheets.
        Runs memory-bounded overlapping tiles + zoomed internal vector tables.
        """
        metrics = page_metrics or self.inspect_pdf_pages(file_path)
        if pdfplumber_table_bboxes is None:
            target_pages = [m["page"] for m in metrics]
            pdfplumber_table_bboxes = self._detect_internal_subtable_bboxes(file_path, target_pages)
        all_digital_spans: List[Dict[str, Any]] = []
        all_hindi_spans: List[Dict[str, Any]] = []
        all_ocr_boxes: List[Dict[str, Any]] = []
        all_subtables: List[Dict[str, Any]] = []
        all_vectors: List[Dict[str, Any]] = []
        page_summaries: List[Dict[str, Any]] = []

        low_mem = self.ocr._is_low_memory_container()
        max_tiles_per_page = 18 if low_mem else 36

        doc = fitz.open(str(file_path))
        try:
            for p_idx in range(len(doc)):
                page_no = p_idx + 1
                page = doc[p_idx]
                p_metric = next((m for m in metrics if m["page"] == page_no), {})
                w_pt = float(page.rect.width or 0.0)
                h_pt = float(page.rect.height or 0.0)

                digital_spans, hindi_spans = self._extract_digital_spans(page, page_no)
                all_digital_spans.extend(digital_spans)
                all_hindi_spans.extend(hindi_spans)
                vec_info = self._extract_vector_segments(page, page_no)
                all_vectors.append(vec_info)

                # Zoom into genuine vector sub-tables first
                subtables = self._extract_subtable_crops(
                    page, page_no, (pdfplumber_table_bboxes or {}).get(page_no, [])
                )
                all_subtables.extend(subtables)

                # Determine overlapping tile grid covering 100% of large sheets efficiently (~21 tiles on 7030x2154)
                tile_w = 1080.0 if w_pt >= 1600 else max(w_pt, 600.0)
                tile_h = 780.0 if h_pt >= 1200 else max(h_pt, 600.0)
                step_x = max(tile_w - 95.0, 500.0)
                step_y = max(tile_h - 85.0, 400.0)

                tile_rects: List[fitz.Rect] = []
                y = 0.0
                while y < h_pt:
                    y1 = min(h_pt, y + tile_h)
                    x = 0.0
                    while x < w_pt:
                        x1 = min(w_pt, x + tile_w)
                        tile_rects.append(fitz.Rect(x, y, x1, y1))
                        if x1 >= w_pt:
                            break
                        x += step_x
                    if y1 >= h_pt:
                        break
                    y += step_y

                # On low-memory 512 MB containers using slower Tesseract, focus on bottom/middle bands + evenly sampled tiles
                if len(tile_rects) > max_tiles_per_page:
                    step_pick = max(1, len(tile_rects) // max_tiles_per_page)
                    tile_rects = tile_rects[::step_pick][:max_tiles_per_page]

                page_tile_boxes: List[Dict[str, Any]] = []
                active_tiles = 0
                for rect in tile_rects:
                    _, boxes, _ = self._run_ocr_on_clip(
                        page, rect, zoom=1.75, page_no=page_no, source_tag="tiled_ocr"
                    )
                    if boxes:
                        active_tiles += 1
                    for nb in boxes:
                        # Deduplicate overlap boundary duplicates
                        is_dup = False
                        for existing in page_tile_boxes[-120:]:
                            n_ex = re.sub(r"\W+", "", existing["text"]).lower()
                            n_nb = re.sub(r"\W+", "", nb["text"]).lower()
                            if (
                                (n_ex == n_nb or (n_ex and n_nb and (n_ex in n_nb or n_nb in n_ex)))
                                and self._box_iou(existing, nb) >= 0.38
                            ):
                                if len(nb["text"]) > len(existing["text"]) and nb["confidence"] >= existing["confidence"] - 0.05:
                                    existing.update(nb)
                                is_dup = True
                                break
                        if not is_dup:
                            page_tile_boxes.append(nb)

                all_ocr_boxes.extend(page_tile_boxes)
                page_summaries.append({
                    "page": page_no,
                    "width_pt": round(w_pt, 2),
                    "height_pt": round(h_pt, 2),
                    "orientation": p_metric.get("orientation", "landscape" if w_pt >= h_pt else "portrait"),
                    "tiles_scanned": len(tile_rects),
                    "active_tiles": active_tiles,
                    "digital_spans_count": len(digital_spans),
                    "hindi_spans_count": len(hindi_spans),
                    "tiled_ocr_boxes_count": len(page_tile_boxes),
                    "subtables_count": len(subtables),
                    "red_strokes": p_metric.get("red_strokes", 0),
                    "black_strokes": p_metric.get("black_strokes", 0),
                })
                try:
                    fitz.TOOLS.store_shrink(100)
                except Exception:
                    pass
                gc.collect()
        finally:
            doc.close()

        return {
            "page_metrics": metrics,
            "page_summaries": page_summaries,
            "digital_spans": all_digital_spans,
            "hindi_spans": all_hindi_spans,
            "ocr_boxes": all_ocr_boxes,
            "subtables": all_subtables,
            "vector_segments": all_vectors,
        }
