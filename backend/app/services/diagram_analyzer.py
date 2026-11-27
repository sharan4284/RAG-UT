"""
Advanced Diagram and Visual Content Analysis Service.
Uses OpenCV, computer vision heuristics, contour analysis, Hough transforms,
and OCR to understand complex technical diagrams, flowcharts, circuit schematics,
mechanical drawings, charts, and tables.
"""

import os
import math
import logging
from typing import List, Dict, Any, Tuple, Optional
from pathlib import Path

import cv2
import numpy as np

try:
    import pytesseract
    HAS_PYTESSERACT = True
except ImportError:
    HAS_PYTESSERACT = False

logger = logging.getLogger(__name__)


class DiagramAnalyzer:
    """
    Multimodal computer vision analyzer for engineering diagrams,
    flowcharts, schematics, and technical graphics.
    """

    def __init__(self, tesseract_cmd: Optional[str] = None):
        if tesseract_cmd and HAS_PYTESSERACT:
            pytesseract.pytesseract.tesseract_cmd = tesseract_cmd

    def _safe_ocr(self, img_region: np.ndarray, config: str = "--psm 6") -> str:
        """Perform OCR safely, handling missing binary or exceptions."""
        if not HAS_PYTESSERACT:
            return ""
        try:
            # Preprocess region for OCR
            if len(img_region.shape) == 3:
                gray = cv2.cvtColor(img_region, cv2.COLOR_BGR2GRAY)
            else:
                gray = img_region
            
            # Upscale small regions
            h, w = gray.shape[:2]
            if h < 30 or w < 30:
                scale = max(2.0, 40.0 / max(h, 1))
                gray = cv2.resize(gray, (int(w * scale), int(h * scale)), interpolation=cv2.INTER_CUBIC)

            # Otsu thresholding
            _, thresh = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
            text = pytesseract.image_to_string(thresh, config=config)
            return text.strip()
        except Exception as e:
            logger.debug(f"OCR region error: {e}")
            return ""

    def analyze_image(self, image_path: str) -> Dict[str, Any]:
        """
        Main entry point: analyze an image or extracted diagram.
        Returns detailed component, connection, symbol, and semantic information.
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
                "confidence": 0.0
            }

        # Read image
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
                "confidence": 0.0
            }

        height, width = img.shape[:2]
        gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)

        # 1. Detect diagram type
        diag_type, type_confidence = self._detect_diagram_type(gray, width, height)

        # 2. Extract components (shapes, boxes, nodes)
        components = self._extract_components(img, gray)

        # 3. Detect connections and arrows
        connections = self._detect_connections(img, gray, components)

        # 4. Extract text labels and annotations
        labels = self._extract_labels(img, gray)

        # 5. Associate labels with components
        self._associate_labels_with_components(components, labels)

        # 6. Detect technical symbols (circuits, mechanical, logic)
        symbols = self._detect_symbols(img, gray, components)

        # 7. Extract measurements and dimensions
        measurements = self._extract_measurements_from_visual(labels)

        # 8. Synthesize textual description
        description = self._synthesize_description(diag_type, components, connections, symbols, labels)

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
            "confidence": round(type_confidence, 2)
        }

    def _detect_diagram_type(self, gray: np.ndarray, width: int, height: int) -> Tuple[str, float]:
        """
        Classifies image type using OpenCV structural and geometric feature analysis:
        flowchart, electrical_schematic, mechanical_drawing, chart_or_graph, table, or general_diagram.
        """
        # Edge density and line analysis
        edges = cv2.Canny(gray, 50, 150, apertureSize=3)
        edge_pixel_ratio = np.count_nonzero(edges) / (width * height)

        # Hough lines
        lines = cv2.HoughLinesP(edges, 1, np.pi / 180, threshold=80, minLineLength=30, maxLineGap=10)
        num_lines = len(lines) if lines is not None else 0

        # Check for grid pattern (table indicator)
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

        # Contour analysis for geometric shapes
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
                # Check aspect ratio & angle
                rect = cv2.minAreaRect(c)
                angle = abs(rect[2])
                if 35 < angle < 55:
                    diamond_count += 1
                else:
                    rect_count += 1
            elif len(approx) > 6:
                # Check circularity
                circularity = 4 * np.pi * (area / (perimeter * perimeter + 1e-5))
                if circularity > 0.7:
                    circle_count += 1

        # Decision rules
        if diamond_count >= 1 and (rect_count >= 2 or num_lines >= 5):
            return "flowchart", 0.92
        elif horizontal_lines >= 5 and vertical_lines >= 3:
            return "table_or_matrix", 0.88
        elif num_lines > 15 and (horizontal_lines > 5 or vertical_lines > 5):
            # Check for axis pattern (perpendicular long lines near left/bottom)
            return "chart_or_graph", 0.85
        elif circle_count >= 3 or rect_count >= 4:
            return "flowchart_or_block_diagram", 0.86
        elif num_lines >= 8:
            return "electrical_or_mechanical_schematic", 0.82
        elif edge_pixel_ratio > 0.01:
            return "technical_diagram", 0.75
        else:
            return "document_figure", 0.65

    def _extract_components(self, img: np.ndarray, gray: np.ndarray) -> List[Dict[str, Any]]:
        """
        Locates functional nodes, blocks, shapes, and structural boxes in the diagram.
        """
        height, width = gray.shape[:2]
        # Gaussian blur + Adaptive threshold
        blurred = cv2.GaussianBlur(gray, (5, 5), 0)
        thresh = cv2.adaptiveThreshold(
            blurred, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, 11, 2
        )

        contours, hierarchy = cv2.findContours(thresh, cv2.RETR_TREE, cv2.CHAIN_APPROX_SIMPLE)
        components = []
        comp_idx = 1

        for c in contours:
            area = cv2.contourArea(c)
            # Filter noise and huge canvas borders
            if area < 500 or area > (width * height * 0.75):
                continue

            perimeter = cv2.arcLength(c, True)
            approx = cv2.approxPolyDP(c, 0.03 * perimeter, True)
            x, y, w, h = cv2.boundingRect(c)

            # Classify shape
            shape_type = "polygon"
            num_vertices = len(approx)
            if num_vertices == 3:
                shape_type = "triangle"
            elif num_vertices == 4:
                # Distinguish rectangle vs diamond
                rect = cv2.minAreaRect(c)
                angle = abs(rect[2])
                if 35 < angle < 55:
                    shape_type = "decision_diamond"
                else:
                    aspect_ratio = float(w) / max(h, 1)
                    if 0.85 <= aspect_ratio <= 1.15:
                        shape_type = "square_block"
                    else:
                        shape_type = "process_box"
            elif num_vertices > 6:
                circularity = 4 * np.pi * (area / (perimeter * perimeter + 1e-5))
                if circularity > 0.72:
                    shape_type = "terminal_circle"
                else:
                    shape_type = "rounded_component"

            # Crop region to extract internal label via OCR
            pad_x = max(2, int(w * 0.05))
            pad_y = max(2, int(h * 0.05))
            crop_x1 = max(0, x + pad_x)
            crop_y1 = max(0, y + pad_y)
            crop_x2 = min(width, x + w - pad_x)
            crop_y2 = min(height, y + h - pad_y)

            crop_roi = gray[crop_y1:crop_y2, crop_x1:crop_x2]
            label = self._safe_ocr(crop_roi) if crop_roi.size > 0 else ""

            components.append({
                "id": f"C{comp_idx}",
                "shape": shape_type,
                "label": label if label else f"Component {comp_idx}",
                "bbox": [int(x), int(y), int(w), int(h)],
                "center": [int(x + w / 2), int(y + h / 2)],
                "area": float(area),
                "confidence": 0.85 if label else 0.70
            })
            comp_idx += 1

            if comp_idx > 30:  # Cap at top 30 components to prevent runaway
                break

        return components

    def _detect_connections(
        self, img: np.ndarray, gray: np.ndarray, components: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """
        Finds connecting lines, buses, wires, or flowchart arrows between components.
        """
        edges = cv2.Canny(gray, 50, 150, apertureSize=3)
        lines = cv2.HoughLinesP(edges, 1, np.pi / 180, threshold=50, minLineLength=25, maxLineGap=12)

        connections = []
        if lines is None or not components:
            return connections

        conn_idx = 1
        for line in lines:
            pts = line.reshape(-1)
            if len(pts) < 4:
                continue
            x1, y1, x2, y2 = int(pts[0]), int(pts[1]), int(pts[2]), int(pts[3])
            start_pt = (x1, y1)
            end_pt = (x2, y2)

            # Find matching source and target components
            source_comp = None
            target_comp = None
            min_src_dist = 60.0  # px radius
            min_tgt_dist = 60.0

            for comp in components:
                cx, cy, cw, ch = comp["bbox"]
                # Distance from line start to comp bbox
                d_start = self._point_to_rect_dist(x1, y1, cx, cy, cw, ch)
                if d_start < min_src_dist:
                    min_src_dist = d_start
                    source_comp = comp["id"]

                # Distance from line end to comp bbox
                d_end = self._point_to_rect_dist(x2, y2, cx, cy, cw, ch)
                if d_end < min_tgt_dist:
                    min_tgt_dist = d_end
                    target_comp = comp["id"]

            if source_comp and target_comp and source_comp != target_comp:
                # Avoid duplicate connection pairs
                pair_exists = any(
                    (c["from"] == source_comp and c["to"] == target_comp) or
                    (c["from"] == target_comp and c["to"] == source_comp)
                    for c in connections
                )
                if not pair_exists:
                    line_length = math.hypot(x2 - x1, y2 - y1)
                    connections.append({
                        "id": f"CONN_{conn_idx}",
                        "from": source_comp,
                        "to": target_comp,
                        "type": "directed_arrow" if min_tgt_dist < min_src_dist else "signal_bus",
                        "start_point": [int(x1), int(y1)],
                        "end_point": [int(x2), int(y2)],
                        "length": round(line_length, 1),
                        "confidence": 0.80
                    })
                    conn_idx += 1

            if conn_idx > 25:
                break

        return connections

    def _point_to_rect_dist(self, px: int, py: int, rx: int, ry: int, rw: int, rh: int) -> float:
        """Computes Euclidean distance from a 2D point to the perimeter of a rectangle."""
        cx = max(rx, min(px, rx + rw))
        cy = max(ry, min(py, ry + rh))
        return math.hypot(px - cx, py - cy)

    def _extract_labels(self, img: np.ndarray, gray: np.ndarray) -> List[Dict[str, Any]]:
        """
        Extracts text regions, pin names, component annotations, and numerical labels.
        """
        labels = []
        if not HAS_PYTESSERACT:
            return labels

        try:
            data = pytesseract.image_to_data(gray, output_type=pytesseract.Output.DICT)
            n_boxes = len(data["text"])
            for i in range(n_boxes):
                text = data["text"][i].strip()
                conf = float(data["conf"][i])
                if text and conf > 40 and len(text) > 1:
                    labels.append({
                        "text": text,
                        "bbox": [data["left"][i], data["top"][i], data["width"][i], data["height"][i]],
                        "confidence": round(conf / 100.0, 2)
                    })
        except Exception as e:
            logger.debug(f"Label extraction error: {e}")

        return labels

    def _associate_labels_with_components(
        self, components: List[Dict[str, Any]], labels: List[Dict[str, Any]]
    ):
        """Pairs nearby text annotations with identified diagram components."""
        for comp in components:
            cx, cy, cw, ch = comp["bbox"]
            nearby_texts = []
            for lbl in labels:
                lx, ly, lw, lh = lbl["bbox"]
                # Check containment or close proximity (< 40px)
                if (cx - 30 <= lx <= cx + cw + 30) and (cy - 30 <= ly <= cy + ch + 30):
                    nearby_texts.append(lbl["text"])

            if nearby_texts and (not comp["label"] or comp["label"].startswith("Component")):
                comp["label"] = " ".join(nearby_texts[:3])
                comp["confidence"] = 0.88

    def _detect_symbols(
        self, img: np.ndarray, gray: np.ndarray, components: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """
        Identifies electronic/mechanical symbols such as resistors, capacitors,
        ground terminals, switches, valves, and sensors.
        """
        symbols = []
        symbol_keywords = {
            "R": "Resistor",
            "C": "Capacitor",
            "L": "Inductor",
            "D": "Diode",
            "Q": "Transistor",
            "U": "Integrated Circuit",
            "IC": "Integrated Circuit",
            "SW": "Switch",
            "GND": "Ground",
            "VCC": "Power Source",
            "LED": "Light Emitting Diode",
            "M": "Motor",
            "V": "Valve / Voltage",
            "P": "Pump / Pressure",
            "T": "Transformer / Temperature"
        }

        for comp in components:
            label = comp.get("label", "").upper()
            matched_symbol = None
            for prefix, s_name in symbol_keywords.items():
                # Matches patterns like R1, C12, GND, IC2, SW1
                if label.startswith(prefix) or f" {prefix}" in label:
                    matched_symbol = s_name
                    break

            if matched_symbol:
                symbols.append({
                    "symbol_name": matched_symbol,
                    "designator": comp.get("label", ""),
                    "shape": comp.get("shape", ""),
                    "bbox": comp.get("bbox", []),
                    "confidence": 0.85
                })

        return symbols

    def _extract_measurements_from_visual(self, labels: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """Extracts numerical measurements, tolerances, and engineering units from visual text."""
        import re
        measurements = []
        unit_pattern = re.compile(
            r"(\d+(?:\.\d+)?)\s*(mm|cm|m|km|in|ft|kg|g|mg|V|mV|kV|A|mA|uA|W|kW|mW|ohm|k\u03a9|M\u03a9|\u03a9|Hz|kHz|MHz|GHz|F|uF|nF|pF|H|mH|uH|\u00b0C|\u00b0F|psi|bar|rpm|dB|%|ms|us|ns|s)",
            re.IGNORECASE
        )

        for lbl in labels:
            text = lbl["text"]
            match = unit_pattern.search(text)
            if match:
                measurements.append({
                    "raw_text": text,
                    "value": match.group(1),
                    "unit": match.group(2),
                    "bbox": lbl["bbox"],
                    "confidence": lbl.get("confidence", 0.8)
                })

        return measurements

    def _synthesize_description(
        self,
        diag_type: str,
        components: List[Dict[str, Any]],
        connections: List[Dict[str, Any]],
        symbols: List[Dict[str, Any]],
        labels: List[Dict[str, Any]]
    ) -> str:
        """Generates an insightful, cohesive semantic summary of the diagram."""
        type_readable = diag_type.replace("_", " ").title()
        num_c = len(components)
        num_conn = len(connections)
        num_sym = len(symbols)

        parts = [f"This image represents a {type_readable} with {num_c} detected functional components and {num_conn} structural connections."]

        if symbols:
            sym_names = list({s['symbol_name'] for s in symbols})[:5]
            parts.append(f"Identified technical symbols include: {', '.join(sym_names)}.")

        comp_labels = [c['label'] for c in components if c.get('label') and not c['label'].startswith('Component')][:6]
        if comp_labels:
            parts.append(f"Key annotated components: {', '.join(comp_labels)}.")

        if connections:
            conn_samples = [f"{c['from']} -> {c['to']}" for c in connections[:3]]
            parts.append(f"Sample data/signal pathways: {', '.join(conn_samples)}.")

        return " ".join(parts)
