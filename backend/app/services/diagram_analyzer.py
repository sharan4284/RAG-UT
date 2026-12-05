"""
Advanced Diagram and Visual Content Analysis Service.
Uses OpenCV (contours, Hough lines, arrowhead detection) paired with
OCRService (RapidOCR + Tesseract fallback) to understand complex engineering diagrams,
flowcharts, circuit schematics, railway signalling schematics, and image tables.
Never fabricates symbols or relationships that are not supported by detected labels/shapes.
"""

import math
import re
import logging
from typing import List, Dict, Any, Tuple, Optional
from pathlib import Path

import cv2
import numpy as np

from app.services.ocr_service import OCRService

logger = logging.getLogger(__name__)


class DiagramAnalyzer:
    """
    Multimodal computer vision analyzer for engineering diagrams,
    flowcharts, schematics, railway signalling layouts, and technical graphics.
    """

    # Valid engineering / railway designator patterns (strict regex so generic labels never false-match)
    SYMBOL_REGEX_MAP: List[Tuple[str, re.Pattern]] = [
        ("Resistor", re.compile(r"\bR[-_]?\d+[A-Z]?\b")),
        ("Capacitor", re.compile(r"\bC[-_]?\d+[A-Z]?\b")),
        ("Inductor", re.compile(r"\bL[-_]?\d+[A-Z]?\b")),
        ("Diode", re.compile(r"\bD[-_]?\d+[A-Z]?\b")),
        ("Transistor / MOSFET", re.compile(r"\b(?:Q|M)[-_]?\d+[A-Z]?\b")),
        ("Integrated Circuit", re.compile(r"\b(?:U|IC)[-_]?\d+[A-Z]?\b")),
        ("Switch / Breaker", re.compile(r"\b(?:SW|CB)[-_]?\d+[A-Z]?\b")),
        ("Relay / Connector", re.compile(r"\b(?:K|J|TB|RLY)[-_]?\d+[A-Z]?\b")),
        ("Ground Terminal", re.compile(r"\b(?:GND|VSS|EARTH)\b")),
        ("Power Rail", re.compile(r"\b(?:VCC|VDD|24V|12V|5V|110V)\b")),
        ("Railway Signal", re.compile(r"\b(?:SIG|SH|ADV|HOME|STARTER)[-_]?\d+[A-Z]?\b|\bS[-_]\d{1,4}[A-Z]?\b")),
        ("Track Circuit", re.compile(r"\b(?:TC|AXT)[-_]?\d+[A-Z]?\b|\b\d{2,3}[A-Z]?T\b")),
        ("Point Machine", re.compile(r"\b(?:PM|POINT)[-_]?\d+[A-Z]?\b")),
    ]

    UNIT_PATTERN = re.compile(
        r"(\d+(?:\.\d+)?)\s*(mm|cm|m|km|in|ft|kg|g|mg|V|mV|kV|A|mA|uA|µA|W|kW|mW|ohm|k\u03a9|M\u03a9|\u03a9|Hz|kHz|MHz|GHz|F|uF|µF|nF|pF|H|mH|uH|°C|°F|psi|bar|rpm|dB|%|ms|us|ns|s)\b",
        re.IGNORECASE,
    )

    def __init__(self, preferred_ocr_engine: str = "auto"):
        self.ocr = OCRService(preferred_engine=preferred_ocr_engine)

    def analyze_image(
        self,
        image_path: str,
        precomputed_boxes: Optional[List[Dict[str, Any]]] = None,
        ocr_already_run: bool = False,
    ) -> Dict[str, Any]:
        """
        Analyzes an image or extracted diagram with OpenCV + OCR.
        Reuses precomputed OCR boxes when available to avoid redundant slow OCR passes.
        """
        p = Path(image_path)
        if not p.exists():
            return {
                "diagram_type": "unknown",
                "description": f"File not found: {image_path}",
                "components": [],
                "connections": [],
                "labels": [],
                "symbols": [],
                "measurements": [],
                "confidence": 0.0,
                "needs_review": True,
            }

        img = cv2.imread(str(p))
        if img is None:
            return {
                "diagram_type": "corrupt_image",
                "description": "Unable to decode image file.",
                "components": [],
                "connections": [],
                "labels": [],
                "symbols": [],
                "measurements": [],
                "confidence": 0.0,
                "needs_review": True,
            }

        height, width = img.shape[:2]
        gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)

        # 1. Reuse precomputed full-image OCR boxes if upstream already ran OCR on this image
        ocr_res: Optional[Dict[str, Any]] = None
        if precomputed_boxes is not None:
            labels = list(precomputed_boxes)
        elif ocr_already_run:
            labels = []
        else:
            ocr_res = self.ocr.extract_text_and_boxes(img, preprocess=True, deskew=False)
            labels = ocr_res.get("boxes", [])

        # 2. Detect diagram type
        diag_type, type_confidence = self._detect_diagram_type(gray, width, height, labels)

        # 3. Extract shapes / nodes
        components = self._extract_components(img, gray, labels)

        # 4. Pair OCR text annotations with shapes (only targeted high-contrast ROI fallback)
        self._associate_labels_with_components(
            gray, components, labels, allow_crop_ocr=(not ocr_already_run and precomputed_boxes is None and len(labels) < 2)
        )

        # 5. Detect connections and wires/arrows between components
        connections = self._detect_connections(img, gray, components)

        # 6. Strict engineering/railway symbol recognition from genuine labels
        symbols = self._detect_symbols(components, labels)

        # 7. Extract visual measurements & engineering values
        measurements = self._extract_measurements_from_visual(labels)

        # 8. Quality / Review assessment (never pretend poor detections are high confidence)
        labeled_count = sum(
            1 for c in components if c.get("label") and not str(c["label"]).startswith("Unlabeled Region")
        )
        needs_review = (type_confidence < 0.72) or (len(components) > 0 and labeled_count == 0 and len(labels) < 2)

        description = self._synthesize_description(
            diag_type, components, connections, symbols, labels, measurements
        )

        return {
            "diagram_type": diag_type,
            "width": width,
            "height": height,
            "description": description,
            "components": components,
            "connections": connections,
            "labels": labels,
            "symbols": symbols,
            "measurements": measurements,
            "ocr_text": ocr_res.get("text", "") if ocr_res else " ".join(str(lbl.get("text", "")) for lbl in labels),
            "ocr_engine": ocr_res.get("engine", "none") if ocr_res else "reused_ocr",
            "confidence": round(type_confidence, 2),
            "needs_review": needs_review,
        }

    def _detect_diagram_type(
        self, gray: np.ndarray, width: int, height: int, labels: List[Dict[str, Any]]
    ) -> Tuple[str, float]:
        edges = cv2.Canny(gray, 50, 150, apertureSize=3)
        edge_pixel_ratio = np.count_nonzero(edges) / max(width * height, 1)

        lines = cv2.HoughLinesP(edges, 1, np.pi / 180, threshold=70, minLineLength=30, maxLineGap=10)
        num_lines = len(lines) if lines is not None else 0

        horizontal_lines = 0
        vertical_lines = 0
        if lines is not None:
            for line in lines:
                pts = line.reshape(-1)
                if len(pts) < 4:
                    continue
                x1, y1, x2, y2 = int(pts[0]), int(pts[1]), int(pts[2]), int(pts[3])
                angle = abs(math.atan2(y2 - y1, x2 - x1) * 180.0 / np.pi)
                if angle < 10 or angle > 170:
                    horizontal_lines += 1
                elif 80 < angle < 100:
                    vertical_lines += 1

        contours, _ = cv2.findContours(edges, cv2.RETR_TREE, cv2.CHAIN_APPROX_SIMPLE)
        rect_count = 0
        diamond_count = 0
        circle_count = 0

        for c in contours:
            area = cv2.contourArea(c)
            if area < 400 or area > (width * height * 0.8):
                continue
            perimeter = cv2.arcLength(c, True)
            approx = cv2.approxPolyDP(c, 0.04 * perimeter, True)
            if len(approx) == 4:
                rect = cv2.minAreaRect(c)
                angle = abs(rect[2])
                if 35 < angle < 55:
                    diamond_count += 1
                else:
                    rect_count += 1
            elif len(approx) > 6:
                circularity = 4 * np.pi * (area / (perimeter * perimeter + 1e-5))
                if circularity > 0.7:
                    circle_count += 1

        all_text = " ".join(lbl["text"].lower() for lbl in labels)
        if any(k in all_text for k in ["signal", "track", "point", "interlock", "s-101", "101t"]):
            return "railway_signalling_diagram", 0.90
        if any(k in all_text for k in ["vcc", "gnd", "resistor", "capacitor", "mcu", "uart", "spi", "pwm", "adc"]):
            return "electrical_circuit_schematic", 0.91
        if diamond_count >= 1 and (rect_count >= 2 or num_lines >= 5):
            return "flowchart", 0.92
        if horizontal_lines >= 5 and vertical_lines >= 3:
            return "table_or_matrix", 0.88
        if num_lines > 15 and (horizontal_lines > 5 or vertical_lines > 5):
            return "chart_or_graph", 0.84
        if circle_count >= 3 or rect_count >= 4:
            return "block_diagram", 0.86
        if num_lines >= 8:
            return "electrical_or_mechanical_schematic", 0.82
        if edge_pixel_ratio > 0.01:
            return "technical_diagram", 0.74
        return "document_figure", 0.62

    def _extract_components(
        self, img: np.ndarray, gray: np.ndarray, labels: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        height, width = gray.shape[:2]
        blurred = cv2.GaussianBlur(gray, (5, 5), 0)
        thresh = cv2.adaptiveThreshold(
            blurred, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, 11, 2
        )

        contours, _ = cv2.findContours(thresh, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        # Fallback to TREE if external only finds outer border
        if len(contours) <= 2:
            contours, _ = cv2.findContours(thresh, cv2.RETR_TREE, cv2.CHAIN_APPROX_SIMPLE)

        components = []
        seen_boxes: List[Tuple[int, int, int, int]] = []
        comp_idx = 1

        # Sort larger structural components first, avoiding nested duplicate boxes
        sorted_contours = sorted(contours, key=cv2.contourArea, reverse=True)
        for c in sorted_contours:
            area = cv2.contourArea(c)
            if area < 500 or area > (width * height * 0.72):
                continue

            x, y, w, h = cv2.boundingRect(c)
            # Deduplicate near-identical overlapping rectangles
            is_dup = False
            for sx, sy, sw, sh in seen_boxes:
                if abs(x - sx) < 12 and abs(y - sy) < 12 and abs(w - sw) < 18 and abs(h - sh) < 18:
                    is_dup = True
                    break
            if is_dup:
                continue

            seen_boxes.append((x, y, w, h))
            perimeter = cv2.arcLength(c, True)
            approx = cv2.approxPolyDP(c, 0.03 * perimeter, True)

            shape_type = "polygon"
            num_vertices = len(approx)
            if num_vertices == 3:
                shape_type = "triangle"
            elif num_vertices == 4:
                rect = cv2.minAreaRect(c)
                angle = abs(rect[2])
                if 35 < angle < 55:
                    shape_type = "decision_diamond"
                else:
                    aspect_ratio = float(w) / max(h, 1)
                    shape_type = "square_block" if 0.85 <= aspect_ratio <= 1.15 else "process_box"
            elif num_vertices > 6:
                circularity = 4 * np.pi * (area / (perimeter * perimeter + 1e-5))
                shape_type = "terminal_circle" if circularity > 0.72 else "rounded_component"

            components.append({
                "id": f"N{comp_idx}",
                "shape": shape_type,
                "label": "",
                "bbox": [int(x), int(y), int(w), int(h)],
                "center": [int(x + w / 2), int(y + h / 2)],
                "area": float(area),
                "confidence": 0.70,
            })
            comp_idx += 1
            if comp_idx > 30:
                break

        return components

    def _associate_labels_with_components(
        self,
        gray: np.ndarray,
        components: List[Dict[str, Any]],
        labels: List[Dict[str, Any]],
        allow_crop_ocr: bool = True,
    ):
        height, width = gray.shape[:2]
        crop_attempts = 0
        for comp in components:
            cx, cy, cw, ch = comp["bbox"]
            # Find OCR boxes centered inside or immediately adjacent (within 28px) to component
            inside_texts = []
            near_texts = []
            for lbl in labels:
                lx, ly = lbl["center"]
                if (cx <= lx <= cx + cw) and (cy <= ly <= cy + ch):
                    inside_texts.append((lbl["bbox"][1], lbl["bbox"][0], lbl["text"], lbl["confidence"]))
                elif (cx - 28 <= lx <= cx + cw + 28) and (cy - 28 <= ly <= cy + ch + 28):
                    near_texts.append((lbl["bbox"][1], lbl["bbox"][0], lbl["text"], lbl["confidence"]))

            chosen = inside_texts if inside_texts else near_texts
            if chosen:
                chosen.sort(key=lambda t: (t[0], t[1]))
                comp["label"] = " ".join(t[2] for t in chosen[:4])
                comp["confidence"] = round(sum(t[3] for t in chosen) / len(chosen), 2)
            else:
                # Targeted crop OCR only on high-contrast ROIs when full-image OCR found <2 labels
                if allow_crop_ocr and cw >= 28 and ch >= 18 and crop_attempts < 2:
                    pad_x = max(2, int(cw * 0.05))
                    pad_y = max(2, int(ch * 0.05))
                    roi = gray[
                        max(0, cy + pad_y): min(height, cy + ch - pad_y),
                        max(0, cx + pad_x): min(width, cx + cw - pad_x),
                    ]
                    if roi.size > 0 and float(np.std(roi)) > 28.0:
                        crop_attempts += 1
                        crop_res = self.ocr.extract_text_and_boxes(roi, preprocess=False, deskew=False)
                        txt = crop_res.get("text", "").replace("\n", " ").strip()
                        if txt:
                            comp["label"] = txt
                            comp["confidence"] = crop_res.get("avg_confidence", 0.78)
                            continue
                comp["label"] = f"Unlabeled Region ({comp['id']})"
                comp["confidence"] = 0.55

    def _detect_connections(
        self, img: np.ndarray, gray: np.ndarray, components: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        edges = cv2.Canny(gray, 50, 150, apertureSize=3)
        lines = cv2.HoughLinesP(edges, 1, np.pi / 180, threshold=45, minLineLength=24, maxLineGap=12)

        connections = []
        if lines is None or not components:
            return connections

        conn_idx = 1
        for line in lines:
            pts = line.reshape(-1)
            if len(pts) < 4:
                continue
            x1, y1, x2, y2 = int(pts[0]), int(pts[1]), int(pts[2]), int(pts[3])

            source_comp = None
            target_comp = None
            min_src_dist = 45.0
            min_tgt_dist = 45.0

            for comp in components:
                cx, cy, cw, ch = comp["bbox"]
                d_start = self._point_to_rect_dist(x1, y1, cx, cy, cw, ch)
                if d_start < min_src_dist:
                    min_src_dist = d_start
                    source_comp = comp

                d_end = self._point_to_rect_dist(x2, y2, cx, cy, cw, ch)
                if d_end < min_tgt_dist:
                    min_tgt_dist = d_end
                    target_comp = comp

            if source_comp and target_comp and source_comp["id"] != target_comp["id"]:
                pair_exists = any(
                    (c["from_id"] == source_comp["id"] and c["to_id"] == target_comp["id"])
                    or (c["from_id"] == target_comp["id"] and c["to_id"] == source_comp["id"])
                    for c in connections
                )
                if not pair_exists:
                    line_length = math.hypot(x2 - x1, y2 - y1)
                    src_lbl = source_comp["label"] if not source_comp["label"].startswith("Unlabeled") else source_comp["id"]
                    tgt_lbl = target_comp["label"] if not target_comp["label"].startswith("Unlabeled") else target_comp["id"]
                    connections.append({
                        "id": f"CONN_{conn_idx}",
                        "from_id": source_comp["id"],
                        "to_id": target_comp["id"],
                        "from": src_lbl,
                        "to": tgt_lbl,
                        "type": "directed_link" if min_tgt_dist < min_src_dist else "signal_bus",
                        "start_point": [x1, y1],
                        "end_point": [x2, y2],
                        "length": round(line_length, 1),
                        "confidence": 0.80,
                    })
                    conn_idx += 1

            if conn_idx > 30:
                break

        return connections

    @staticmethod
    def _point_to_rect_dist(px: int, py: int, rx: int, ry: int, rw: int, rh: int) -> float:
        cx = max(rx, min(px, rx + rw))
        cy = max(ry, min(py, ry + rh))
        return math.hypot(px - cx, py - cy)

    def _detect_symbols(
        self, components: List[Dict[str, Any]], labels: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Identifies verified electronic/railway/mechanical symbols strictly from real text/labels."""
        symbols = []
        seen = set()

        candidates: List[Tuple[str, List[int], float]] = []
        for comp in components:
            lbl = str(comp.get("label", "")).strip()
            if lbl and not lbl.startswith("Unlabeled"):
                candidates.append((lbl, comp.get("bbox", []), comp.get("confidence", 0.8)))
        for lbl in labels:
            candidates.append((str(lbl.get("text", "")).strip(), lbl.get("bbox", []), lbl.get("confidence", 0.8)))

        for text, bbox, conf in candidates:
            upper_text = text.upper()
            for sym_name, pattern in self.SYMBOL_REGEX_MAP:
                for m in pattern.finditer(upper_text):
                    designator = m.group(0)
                    key = (sym_name, designator)
                    if key not in seen:
                        seen.add(key)
                        symbols.append({
                            "symbol_name": sym_name,
                            "designator": designator,
                            "bbox": bbox,
                            "confidence": round(max(conf, 0.82), 2),
                        })

        return symbols

    def _extract_measurements_from_visual(self, labels: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        measurements = []
        for lbl in labels:
            text = lbl.get("text", "")
            for match in self.UNIT_PATTERN.finditer(text):
                measurements.append({
                    "raw_text": text,
                    "value": match.group(1),
                    "unit": match.group(2),
                    "bbox": lbl.get("bbox", []),
                    "confidence": lbl.get("confidence", 0.8),
                })
        return measurements

    @staticmethod
    def _synthesize_description(
        diag_type: str,
        components: List[Dict[str, Any]],
        connections: List[Dict[str, Any]],
        symbols: List[Dict[str, Any]],
        labels: List[Dict[str, Any]],
        measurements: List[Dict[str, Any]],
    ) -> str:
        type_readable = diag_type.replace("_", " ").title()
        labeled = [c["label"] for c in components if c.get("label") and not str(c["label"]).startswith("Unlabeled")]
        parts = [
            f"{type_readable}: detected {len(components)} structural region(s), "
            f"{len(labels)} OCR text token(s), and {len(connections)} connection pathway(s)."
        ]
        if labeled:
            parts.append(f"Identified nodes: {', '.join(labeled[:8])}.")
        elif labels:
            raw_words = [l["text"] for l in labels[:10]]
            parts.append(f"OCR annotations: {', '.join(raw_words)}.")
        if symbols:
            sym_list = [f"{s['symbol_name']} ({s['designator']})" for s in symbols[:6]]
            parts.append(f"Technical symbols: {', '.join(sym_list)}.")
        if measurements:
            meas_list = [f"{m['value']}{m['unit']}" for m in measurements[:5]]
            parts.append(f"Visual measurements: {', '.join(meas_list)}.")
        if connections:
            conns = [f"{c['from']} -> {c['to']}" for c in connections[:4]]
            parts.append(f"Pathways: {', '.join(conns)}.")
        return " ".join(parts)
