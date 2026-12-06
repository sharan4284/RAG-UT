"""
Dedicated Railway Signal Image Understanding Module (Phase 4 & Phase 5).
Combines physics-grounded OpenCV HSV/luminance/glare lens inspection with
OCR mast-label reading and optional Multimodal AI Vision fusion.

SAFETY CONTRACT:
- Reports ONLY visually observable properties (colors, positions, illumination).
- NEVER infers train movement authorization, route clearance, or interlocking safety.
- NEVER fabricates unreadable Signal IDs (returns None when absent).
- ALWAYS initializes verification_status = "REVIEW_REQUIRED".
"""

import logging
import math
import re
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import cv2
import numpy as np
from PIL import Image

from app.services.document_classifier import SpecializedDomainExtractor
from app.services.ocr_service import OCRService
from app.services.vision_service import VisionService

logger = logging.getLogger(__name__)

RAILWAY_CONTEXT_KEYWORDS = (
    "railway signal", "rail signal", "signalling", "signaling", "interlock",
    "semaphor", "shunt signal", "starter signal", "home signal",
    "calling-on", "calling_on", "track circuit", "point machine", "axle counter",
    "signal mast", "signal head", "signal aspect",
)

NON_RAILWAY_SUPPRESSION_KEYWORDS = (
    "attendance", "atten (%)", "assessment report", "register no", "name of the student",
    "semester", "academic year", "class advisor", "mark details", "marks (out of",
    "invoice", "gstin", "subtotal", "grand total", "balance", "debit", "credit",
    "expense", "reimbursement", "payroll", "inventory", "warehouse",
    "patient", "hemoglobin", "cholesterol", "pathology", "agreement", "hereby",
    "governing law", "payslip", "salary", "balance sheet", "income statement", "resume",
)

SAFETY_NOTICE = (
    "Visual observation only; automated railway signal extraction requires "
    "human verification and must NOT be relied upon for train movement authority."
)

# Color Hue bounds in OpenCV HSV (H: 0..179, S: 0..255, V: 0..255)
_COLOR_ORDER = ("RED", "YELLOW", "GREEN", "BLUE")


class RailwaySignalAnalyzer:
    """Computer-vision + Multimodal Vision analyzer dedicated to railway signal heads."""

    @staticmethod
    def _load_bgr(image_path: Path) -> Optional[np.ndarray]:
        img = cv2.imread(str(image_path))
        if img is not None:
            return img
        try:
            with Image.open(str(image_path)) as pil_img:
                rgb = pil_img.convert("RGB")
                return cv2.cvtColor(np.array(rgb), cv2.COLOR_RGB2BGR)
        except Exception as exc:
            logger.warning(f"Failed to load image {image_path}: {exc}")
            return None

    @staticmethod
    def _preprocess_for_analysis(bgr: np.ndarray) -> Tuple[np.ndarray, np.ndarray, Dict[str, Any]]:
        """
        Prepares:
        - color_bgr: mild bilateral noise reduction preserving true luminance/hue
        - ocr_bgr: CLAHE + sharpened contrast version strictly for OCR label text
        """
        h, w = bgr.shape[:2]
        scale = 1.0
        work = bgr
        if min(h, w) < 320:
            scale = 2.0
            work = cv2.resize(work, None, fx=2.0, fy=2.0, interpolation=cv2.INTER_CUBIC)
        elif max(h, w) > 1600:
            scale = 1600.0 / float(max(h, w))
            work = cv2.resize(
                work,
                (max(1, int(w * scale)), max(1, int(h * scale))),
                interpolation=cv2.INTER_AREA,
            )

        gray = cv2.cvtColor(work, cv2.COLOR_BGR2GRAY)
        sharpness = float(cv2.Laplacian(gray, cv2.CV_64F).var())
        is_blurry = sharpness < 55.0

        color_bgr = cv2.bilateralFilter(work, 5, 30, 30)

        # Build sharper OCR version without altering luminance fed to HSV lens detector
        blur = cv2.GaussianBlur(work, (0, 0), 1.5)
        unsharp = cv2.addWeighted(work, 1.55, blur, -0.55, 0)
        lab = cv2.cvtColor(unsharp, cv2.COLOR_BGR2LAB)
        l_ch, a_ch, b_ch = cv2.split(lab)
        clahe = cv2.createCLAHE(clipLimit=2.2, tileGridSize=(8, 8))
        ocr_bgr = cv2.cvtColor(cv2.merge((clahe.apply(l_ch), a_ch, b_ch)), cv2.COLOR_LAB2BGR)

        hsv = cv2.cvtColor(color_bgr, cv2.COLOR_BGR2HSV)
        s_ch = hsv[:, :, 1]
        v_ch = hsv[:, :, 2]
        mean_v = float(np.mean(v_ch))
        glare_ratio = float(np.mean((v_ch >= 242) & (s_ch <= 38)))

        metrics = {
            "width": int(work.shape[1]),
            "height": int(work.shape[0]),
            "scale": round(scale, 3),
            "sharpness": round(sharpness, 2),
            "is_blurry": is_blurry,
            "mean_brightness": round(mean_v, 2),
            "glare_ratio": round(glare_ratio, 4),
        }
        return color_bgr, ocr_bgr, metrics

    @staticmethod
    def _detect_housings(hsv: np.ndarray, w: int, h: int) -> List[Tuple[int, int, int, int]]:
        """Detects dark signal head housings (excluding full night backgrounds)."""
        v = hsv[:, :, 2]
        frame_area = float(w * h)
        dark_mask = (v <= 85).astype(np.uint8) * 255
        kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (7, 7))
        dark_mask = cv2.morphologyEx(dark_mask, cv2.MORPH_CLOSE, kernel)
        contours, _ = cv2.findContours(dark_mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        housings: List[Tuple[int, int, int, int]] = []
        for cnt in contours:
            area = cv2.contourArea(cnt)
            if area < max(160.0, frame_area * 0.004) or area > frame_area * 0.62:
                continue
            x, y, bw, bh = cv2.boundingRect(cnt)
            if bw < 16 or bh < 16:
                continue
            aspect = bw / float(max(1, bh))
            if 0.16 <= aspect <= 5.5:
                housings.append((x, y, bw, bh))
        return housings

    @staticmethod
    def _detect_candidate_circles(
        color_bgr: np.ndarray, hsv: np.ndarray
    ) -> List[Tuple[float, float, float]]:
        """Finds candidate signal lens circles via chromatic/bright blobs + HoughCircles."""
        h_img, w_img = hsv.shape[:2]
        frame_area = float(h_img * w_img)
        h_ch, s_ch, v_ch = hsv[:, :, 0], hsv[:, :, 1], hsv[:, :, 2]

        # Candidate pixels: either bright lamp cores or saturated colored glass lenses
        bright_mask = (v_ch >= 175).astype(np.uint8) * 255
        chroma_mask = ((s_ch >= 68) & (v_ch >= 48)).astype(np.uint8) * 255
        # Red/green/yellow specific booster masks so saturated mid-tone lenses show clearly
        red_mask = (((h_ch <= 13) | (h_ch >= 165)) & (s_ch >= 70) & (v_ch >= 45)).astype(np.uint8) * 255
        green_mask = ((h_ch >= 35) & (h_ch <= 95) & (s_ch >= 62) & (v_ch >= 45)).astype(np.uint8) * 255
        yellow_mask = ((h_ch >= 14) & (h_ch <= 34) & (s_ch >= 75) & (v_ch >= 55)).astype(np.uint8) * 255

        combined = cv2.bitwise_or(bright_mask, chroma_mask)
        combined = cv2.bitwise_or(combined, red_mask)
        combined = cv2.bitwise_or(combined, cv2.bitwise_or(green_mask, yellow_mask))
        kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
        combined = cv2.morphologyEx(combined, cv2.MORPH_OPEN, kernel)
        combined = cv2.morphologyEx(combined, cv2.MORPH_CLOSE, kernel)

        candidates: List[Tuple[float, float, float, float]] = []  # (cx, cy, r, score)

        contours, _ = cv2.findContours(combined, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        min_area = max(36.0, frame_area * 0.00022)
        for cnt in contours:
            area = cv2.contourArea(cnt)
            if area < min_area or area > frame_area * 0.18:
                continue
            perim = cv2.arcLength(cnt, True)
            if perim <= 0:
                continue
            circularity = 4.0 * math.pi * area / (perim * perim)
            x, y, bw, bh = cv2.boundingRect(cnt)
            aspect = bw / float(max(1, bh))
            if not (0.48 <= aspect <= 2.1):
                continue
            if circularity < 0.36:
                continue
            (cx, cy), radius = cv2.minEnclosingCircle(cnt)
            if radius < 4.5 or radius > min(h_img, w_img) * 0.25:
                continue
            fill_ratio = area / max(1.0, math.pi * radius * radius)
            if fill_ratio < 0.38:
                continue
            candidates.append((float(cx), float(cy), float(radius), circularity * 2.0 + fill_ratio))

        # Complementary HoughCircles for smooth/blurry or subtle circular lenses
        signal_response = cv2.addWeighted(v_ch, 0.65, s_ch, 0.35, 0)
        blurred = cv2.GaussianBlur(signal_response, (7, 7), 1.5)
        min_r = max(6, min(h_img, w_img) // 80)
        max_r = max(min_r + 12, min(h_img, w_img) // 5)
        circles = cv2.HoughCircles(
            blurred,
            cv2.HOUGH_GRADIENT,
            dp=1.2,
            minDist=max(12, min_r * 2),
            param1=85,
            param2=24,
            minRadius=min_r,
            maxRadius=max_r,
        )
        if circles is not None:
            for c in np.round(circles[0, :]).astype(int):
                cx, cy, r = float(c[0]), float(c[1]), float(c[2])
                if 0 <= cx < w_img and 0 <= cy < h_img:
                    candidates.append((cx, cy, r, 1.0))

        # Non-max suppression: keep stronger non-overlapping detections
        candidates.sort(key=lambda item: item[3], reverse=True)
        merged: List[Tuple[float, float, float]] = []
        for cx, cy, r, _score in candidates:
            duplicate = False
            for mx, my, mr in merged:
                dist = math.hypot(cx - mx, cy - my)
                if dist < max(r, mr) * 0.90:
                    duplicate = True
                    break
            if not duplicate:
                merged.append((cx, cy, r))
        return merged

    @staticmethod
    def _inspect_lens(
        hsv: np.ndarray,
        cx: float,
        cy: float,
        r: float,
        global_metrics: Dict[str, Any],
        in_housing: bool,
    ) -> Optional[Dict[str, Any]]:
        """Classifies one circular lens candidate by true HSV chroma, core luminance, and bezel contrast."""
        h_img, w_img = hsv.shape[:2]
        pad = int(math.ceil(r * 2.2)) + 2
        x0 = max(0, int(cx) - pad)
        y0 = max(0, int(cy) - pad)
        x1 = min(w_img, int(cx) + pad)
        y1 = min(h_img, int(cy) + pad)
        if x1 - x0 < 6 or y1 - y0 < 6:
            return None

        patch = hsv[y0:y1, x0:x1]
        yy, xx = np.ogrid[y0:y1, x0:x1]
        dist_sq = (xx - cx) ** 2 + (yy - cy) ** 2

        core_mask = dist_sq <= (0.58 * r) ** 2
        lens_mask = dist_sq <= (0.92 * r) ** 2
        halo_mask = (dist_sq >= (0.90 * r) ** 2) & (dist_sq <= (1.55 * r) ** 2)
        bezel_mask = (dist_sq >= (1.35 * r) ** 2) & (dist_sq <= (2.15 * r) ** 2)
        sample_mask = dist_sq <= (1.45 * r) ** 2

        if not np.any(core_mask) or not np.any(lens_mask):
            return None

        H = patch[:, :, 0].astype(np.float32)
        S = patch[:, :, 1].astype(np.float32)
        V = patch[:, :, 2].astype(np.float32)

        v_core_peak = float(np.percentile(V[core_mask], 95))
        v_core_mean = float(np.mean(V[core_mask]))
        v_lens_mean = float(np.mean(V[lens_mask]))
        v_bezel_mean = float(np.mean(V[bezel_mask])) if np.any(bezel_mask) else float(global_metrics["mean_brightness"])
        s_lens_mean = float(np.mean(S[lens_mask]))
        s_halo_p90 = float(np.percentile(S[halo_mask], 90)) if np.any(halo_mask) else s_lens_mean
        s_lens_p90 = float(np.percentile(S[lens_mask], 90))

        # Chromatic weighted voting across lens + tight bloom halo
        sat_pixels = sample_mask & (S >= 52) & (V >= 35)
        color_weights = {"RED": 0.0, "YELLOW": 0.0, "GREEN": 0.0, "BLUE": 0.0}
        if np.any(sat_pixels):
            hs = H[sat_pixels]
            ws = S[sat_pixels] * np.maximum(V[sat_pixels], 60.0)
            color_weights["RED"] = float(np.sum(ws[(hs <= 13) | (hs >= 165)]))
            color_weights["YELLOW"] = float(np.sum(ws[(hs >= 14) & (hs <= 34)]))
            color_weights["GREEN"] = float(np.sum(ws[(hs >= 35) & (hs <= 95)]))
            color_weights["BLUE"] = float(np.sum(ws[(hs >= 96) & (hs <= 135)]))

        total_chroma_weight = sum(color_weights.values())
        best_color = max(_COLOR_ORDER, key=lambda c: color_weights[c])
        chroma_ratio = (color_weights[best_color] / total_chroma_weight) if total_chroma_weight > 0 else 0.0
        chromatic_frac = float(np.mean(sat_pixels[lens_mask])) if np.any(lens_mask) else 0.0

        detected_color = "UNKNOWN"
        if total_chroma_weight > 0 and chroma_ratio >= 0.45 and max(s_lens_mean, s_halo_p90) >= 60 and chromatic_frac >= 0.14:
            detected_color = best_color
        elif (
            v_core_peak >= 210
            and v_core_mean >= 175
            and v_bezel_mean < 95
            and s_lens_mean < 55
            and s_halo_p90 < 62
            and in_housing
        ):
            detected_color = "WHITE"

        # Filter out flat neutral/white artifacts (e.g. mast nameplates) outside signal housings
        contrast = v_core_peak - v_bezel_mean
        mean_contrast = v_core_mean - v_bezel_mean
        if detected_color == "UNKNOWN" and (not in_housing or contrast < 60):
            return None

        # Illumination vs. Unlit vs. Glare discrimination
        glare_frame = global_metrics["glare_ratio"] >= 0.14
        local_white_wash = v_bezel_mean >= 180 and mean_contrast < 40

        if detected_color == "UNKNOWN" and glare_frame:
            illumination = "PARTIAL_GLARE"
            conf = 0.35
        elif v_core_peak >= 185 and v_core_mean >= 152 and (contrast >= 48 or (v_core_peak >= 225 and max(s_lens_p90, s_halo_p90) >= 95)):
            if local_white_wash and glare_frame:
                illumination = "PARTIAL_GLARE"
                conf = 0.56
            else:
                illumination = "ILLUMINATED"
                conf = min(0.96, 0.72 + (contrast / 255.0) * 0.2 + (max(s_lens_p90, s_halo_p90) / 255.0) * 0.12)
        elif detected_color in ("RED", "YELLOW", "GREEN", "BLUE") and v_core_peak < 170 and v_core_mean < 142:
            # Saturated colored lens with dark/unpowered luminance profile -> UNLIT glass lens!
            illumination = "UNLIT"
            conf = 0.64 if in_housing else 0.52
        elif local_white_wash:
            illumination = "PARTIAL_GLARE"
            conf = 0.42
        elif contrast < 30 and not in_housing:
            # Subtle ambient texture without housing/contrast
            return None
        else:
            illumination = "UNKNOWN"
            conf = 0.46

        if global_metrics["is_blurry"]:
            conf = max(0.35, conf - 0.12)

        return {
            "cx": round(cx, 1),
            "cy": round(cy, 1),
            "r": round(r, 1),
            "color": detected_color,
            "illumination": illumination,
            "v_core_peak": round(v_core_peak, 1),
            "v_core_mean": round(v_core_mean, 1),
            "v_bezel_mean": round(v_bezel_mean, 1),
            "s_lens_p90": round(s_lens_p90, 1),
            "s_halo_p90": round(s_halo_p90, 1),
            "contrast": round(contrast, 1),
            "confidence": round(float(conf), 3),
            "in_housing": in_housing,
        }

    @staticmethod
    def _assign_light_positions(head_lenses: List[Dict[str, Any]], housing: Optional[Tuple[int, int, int, int]]) -> str:
        if not head_lenses:
            return "UNKNOWN"
        n = len(head_lenses)
        if n == 1:
            if housing:
                _, hy, hw, hh = housing
                rel_y = (head_lenses[0]["cy"] - hy) / float(max(1, hh))
                if hh >= hw * 1.25:
                    if rel_y < 0.36:
                        return "TOP"
                    if rel_y > 0.64:
                        return "BOTTOM"
                    return "MIDDLE"
            return "SINGLE_CENTER"

        xs = [l["cx"] for l in head_lenses]
        ys = [l["cy"] for l in head_lenses]
        vertical = (max(ys) - min(ys)) >= (max(xs) - min(xs)) * 0.9

        ordered = sorted(head_lenses, key=lambda l: l["cy"] if vertical else l["cx"])
        if vertical:
            labels = ["TOP", "BOTTOM"] if n == 2 else (["TOP", "MIDDLE", "BOTTOM"] if n == 3 else [f"POS_{i+1}" for i in range(n)])
        else:
            labels = ["LEFT", "RIGHT"] if n == 2 else (["LEFT", "CENTER", "RIGHT"] if n == 3 else [f"POS_{i+1}" for i in range(n)])

        parts: List[str] = []
        for idx, l in enumerate(ordered):
            l["position_label"] = labels[idx]
            if l["illumination"] in ("ILLUMINATED", "PARTIAL_GLARE", "UNLIT"):
                parts.append(f"{labels[idx]} ({l['color']}/{l['illumination']})")
        return ", ".join(parts) if parts else ", ".join(l.get("position_label", "UNKNOWN") for l in ordered)

    @staticmethod
    def _group_into_heads(
        lenses: List[Dict[str, Any]], housings: List[Tuple[int, int, int, int]]
    ) -> List[Dict[str, Any]]:
        if not lenses:
            return []

        housing_buckets: Dict[int, List[Dict[str, Any]]] = {i: [] for i in range(len(housings))}
        free_lenses: List[Dict[str, Any]] = []
        for lens in lenses:
            assigned = False
            for h_idx, (hx, hy, hw, hh) in enumerate(housings):
                pad_x = hw * 0.25
                pad_y = hh * 0.25
                if (hx - pad_x) <= lens["cx"] <= (hx + hw + pad_x) and (hy - pad_y) <= lens["cy"] <= (hy + hh + pad_y):
                    housing_buckets[h_idx].append(lens)
                    assigned = True
                    break
            if not assigned:
                free_lenses.append(lens)

        groups: List[Tuple[Optional[Tuple[int, int, int, int]], List[Dict[str, Any]]]] = []
        for h_idx, bucket in housing_buckets.items():
            if bucket:
                groups.append((housings[h_idx], bucket))

        # Spatial clustering for un-housed / night-background lights
        used = [False] * len(free_lenses)
        for i, base in enumerate(free_lenses):
            if used[i]:
                continue
            used[i] = True
            cluster = [base]
            changed = True
            while changed:
                changed = False
                for j, cand in enumerate(free_lenses):
                    if used[j]:
                        continue
                    for member in cluster:
                        max_r = max(member["r"], cand["r"], 8.0)
                        dx = abs(member["cx"] - cand["cx"])
                        dy = abs(member["cy"] - cand["cy"])
                        same_vertical_mast = dx <= max_r * 2.8 and dy <= max_r * 7.5
                        same_horizontal_bar = dy <= max_r * 2.2 and dx <= max_r * 6.0
                        if same_vertical_mast or same_horizontal_bar:
                            used[j] = True
                            cluster.append(cand)
                            changed = True
                            break
            groups.append((None, cluster))

        # Sort heads left-to-right, top-to-bottom
        def _head_center(grp):
            _, ls = grp
            return (sum(l["cx"] for l in ls) / len(ls), sum(l["cy"] for l in ls) / len(ls))

        groups.sort(key=_head_center)

        heads: List[Dict[str, Any]] = []
        for head_num, (housing, ls) in enumerate(groups, start=1):
            position_str = RailwaySignalAnalyzer._assign_light_positions(ls, housing)
            illuminated = [l for l in ls if l["illumination"] == "ILLUMINATED"]
            glare_only = [l for l in ls if l["illumination"] == "PARTIAL_GLARE"]
            unlit = [l for l in ls if l["illumination"] == "UNLIT"]

            if illuminated:
                ordered_lit = sorted(illuminated, key=lambda x: (x["cy"], x["cx"]))
                lit_colors = [l["color"] for l in ordered_lit]
                yellow_count = sum(1 for c in lit_colors if c == "YELLOW")
                if yellow_count >= 2 and all(c == "YELLOW" for c in lit_colors):
                    visible_color = "DOUBLE YELLOW"
                else:
                    seen_cols: List[str] = []
                    for c in lit_colors:
                        if c not in seen_cols:
                            seen_cols.append(c)
                    visible_color = " + ".join(seen_cols)
                illum_status = "ILLUMINATED"
                avg_conf = sum(l["confidence"] for l in illuminated) / len(illuminated)
                active_count = len(illuminated)
            elif glare_only:
                visible_color = glare_only[0]["color"] if glare_only[0]["color"] != "UNKNOWN" else "UNKNOWN"
                illum_status = "PARTIAL_GLARE"
                avg_conf = sum(l["confidence"] for l in glare_only) / len(glare_only)
                active_count = len(glare_only)
            elif unlit:
                seen_cols = []
                for l in unlit:
                    if l["color"] not in seen_cols:
                        seen_cols.append(l["color"])
                visible_color = " + ".join(seen_cols) if seen_cols else "DARK"
                illum_status = "UNLIT"
                avg_conf = sum(l["confidence"] for l in unlit) / len(unlit)
                active_count = len(unlit)
            else:
                visible_color = "UNKNOWN"
                illum_status = "UNKNOWN"
                avg_conf = 0.40
                active_count = len(ls)

            aspect_count = max(len(ls), active_count)
            if visible_color == "WHITE" and aspect_count >= 2:
                sig_type = "SHUNT_SIGNAL"
            elif aspect_count >= 3:
                sig_type = "MULTI_ASPECT_SIGNAL"
            elif aspect_count == 2:
                sig_type = "TWO_ASPECT_SIGNAL"
            elif aspect_count == 1:
                sig_type = "SINGLE_ASPECT_SIGNAL"
            else:
                sig_type = "UNKNOWN"

            heads.append({
                "signal_head_number": head_num,
                "signal_type": sig_type,
                "visible_light_color": visible_color,
                "illumination_status": illum_status,
                "light_position": position_str,
                "number_of_visible_aspects": aspect_count,
                "confidence_score": round(avg_conf, 3),
                "lenses": ls,
                "cx": round(sum(l["cx"] for l in ls) / len(ls), 1),
                "cy": round(sum(l["cy"] for l in ls) / len(ls), 1),
            })
        return heads

    @staticmethod
    def _detect_signal_boards(hsv: np.ndarray, w: int, h: int) -> List[Dict[str, Any]]:
        """Detects rectangular/diamond railway caution, speed-limit, and whistle boards."""
        frame_area = float(max(1, w * h))
        h_ch, s_ch, v_ch = hsv[:, :, 0], hsv[:, :, 1], hsv[:, :, 2]
        # Yellow caution/speed boards or red/white stop/whistle boards
        board_mask = (((h_ch >= 14) & (h_ch <= 34) & (s_ch >= 80) & (v_ch >= 110)) |
                      (((h_ch <= 12) | (h_ch >= 168)) & (s_ch >= 85) & (v_ch >= 100))).astype(np.uint8) * 255
        kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5))
        board_mask = cv2.morphologyEx(board_mask, cv2.MORPH_CLOSE, kernel)
        contours, _ = cv2.findContours(board_mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        boards: List[Dict[str, Any]] = []
        for cnt in contours:
            area = cv2.contourArea(cnt)
            if area < max(450.0, frame_area * 0.005) or area > frame_area * 0.45:
                continue
            peri = cv2.arcLength(cnt, True)
            if peri <= 0:
                continue
            approx = cv2.approxPolyDP(cnt, 0.04 * peri, True)
            if len(approx) in (3, 4):
                x, y, bw, bh = cv2.boundingRect(approx)
                aspect = bw / float(max(1, bh))
                if 0.4 <= aspect <= 3.2:
                    roi_h = h_ch[y:y + bh, x:x + bw]
                    med_h = float(np.median(roi_h)) if roi_h.size else 22.0
                    b_color = "YELLOW" if 14 <= med_h <= 34 else "RED"
                    boards.append({
                        "shape": "TRIANGLE_BOARD" if len(approx) == 3 else "RECT_OR_DIAMOND_BOARD",
                        "color": b_color,
                        "bbox": [int(x), int(y), int(bw), int(bh)],
                    })
        return boards[:6]

    @classmethod
    def should_analyze(
        cls,
        filename: str = "",
        domain: str = "",
        text_hint: str = "",
        image_path: Optional[Path] = None,
        has_tables: bool = False,
        is_image_file: Optional[bool] = None,
    ) -> bool:
        """Determines whether an image or diagram page warrants full Railway Signal CV/Vision inspection."""
        non_rail_domains = {
            "academic_attendance",
            "spreadsheet_tabular",
            "financial_invoice",
            "financial_statement",
            "banking_statement",
            "expense_report",
            "inventory_stock",
            "medical_lab",
            "legal_contract",
            "hr_payroll",
            "form_application",
            "report_narrative",
            "government_academic",
        }
        if domain in non_rail_domains:
            return False
        if domain == "railway_signalling":
            return True

        low_meta = re.sub(r"[_\-]+", " ", f"{filename} {text_hint[:1500]}").lower()
        has_explicit_railway = (
            any(kw in low_meta for kw in RAILWAY_CONTEXT_KEYWORDS)
            or ("railway" in low_meta and "signal" in low_meta)
            or (is_image_file is True and any(w in filename.lower() for w in ("signal", "railway", "mast", "semaphor")))
        )
        # Never activate Railway Signal CV on tabular/business/academic PDF logos or non-signal documents
        if any(kw in low_meta for kw in NON_RAILWAY_SUPPRESSION_KEYWORDS) and not has_explicit_railway:
            return False
        if has_tables and not has_explicit_railway:
            return False
        if is_image_file is False and not has_explicit_railway:
            return False

        if has_explicit_railway:
            return True
        if image_path and image_path.exists():
            bgr = cls._load_bgr(image_path)
            if bgr is not None:
                hsv = cv2.cvtColor(cv2.bilateralFilter(bgr, 5, 30, 30), cv2.COLOR_BGR2HSV)
                h, w = hsv.shape[:2]
                housings = cls._detect_housings(hsv, w, h)
                circles = cls._detect_candidate_circles(bgr, hsv)
                if housings and circles:
                    return True
        return False

    @classmethod
    async def analyze_image(
        cls,
        image_path: Path,
        document_id: int,
        image_filename: str,
        image_reference: str,
        vision_service: Optional[VisionService] = None,
        ocr_hint: str = "",
        skip_redundant_ocr: bool = False,
    ) -> List[Dict[str, Any]]:
        """
        Runs full local OpenCV + OCR analysis on one image (zero external AI APIs).
        Always returns >= 1 Phase 5 record with verification_status='REVIEW_REQUIRED'.
        """
        ts = datetime.now(timezone.utc).isoformat()
        bgr = cls._load_bgr(image_path)
        if bgr is None:
            return [{
                "document_id": document_id,
                "image_filename": image_filename,
                "signal_id": None,
                "signal_type": "UNKNOWN",
                "signal_head_number": 1,
                "visible_light_color": "UNKNOWN",
                "illumination_status": "UNKNOWN",
                "light_position": "UNKNOWN",
                "number_of_visible_aspects": 0,
                "extracted_text": ocr_hint[:400],
                "confidence_score": 0.0,
                "verification_status": "REVIEW_REQUIRED",
                "safety_notice": SAFETY_NOTICE,
                "image_reference": image_reference,
                "extraction_timestamp": ts,
                "metadata": {"error": "Unable to decode image bytes"},
            }]

        color_bgr, ocr_bgr, gmetrics = cls._preprocess_for_analysis(bgr)
        hsv = cv2.cvtColor(color_bgr, cv2.COLOR_BGR2HSV)
        h_img, w_img = hsv.shape[:2]

        housings = cls._detect_housings(hsv, w_img, h_img)
        circles = cls._detect_candidate_circles(color_bgr, hsv)
        detected_boards = cls._detect_signal_boards(hsv, w_img, h_img)

        inspected_lenses: List[Dict[str, Any]] = []
        for cx, cy, r in circles:
            in_housing = any(
                (hx - hw * 0.25) <= cx <= (hx + hw * 1.25) and (hy - hh * 0.25) <= cy <= (hy + hh * 1.25)
                for hx, hy, hw, hh in housings
            )
            lens = cls._inspect_lens(hsv, cx, cy, r, gmetrics, in_housing=in_housing)
            if lens is not None:
                inspected_lenses.append(lens)

        chromatic_lenses = [l for l in inspected_lenses if l["color"] != "UNKNOWN"]
        if chromatic_lenses:
            valid_lenses = chromatic_lenses
        else:
            valid_lenses = [
                l for l in inspected_lenses
                if l["in_housing"] or l["illumination"] == "PARTIAL_GLARE"
            ]
        heads = cls._group_into_heads(valid_lenses, housings)

        # OCR pass for mast plate / board labels (reuse upstream OCR when already performed)
        ocr_text = ocr_hint or ""
        if not skip_redundant_ocr or not ocr_text.strip():
            try:
                ocr_res = OCRService().extract_text_and_boxes(ocr_bgr)
                raw_ocr = (ocr_res.get("text") or "").strip()
                if raw_ocr:
                    ocr_text = f"{raw_ocr}\n{ocr_text}".strip()
            except Exception as ocr_exc:
                logger.debug(f"Railway signal OCR pass note: {ocr_exc}")

        matched_ids: List[str] = []
        for m in SpecializedDomainExtractor.SIGNAL_ID_REGEX.finditer(ocr_text):
            tok = m.group(1).strip()
            if tok and tok not in matched_ids:
                matched_ids.append(tok)

        vision_heads: List[Dict[str, Any]] = []
        vision_provider = "local_cv_opencv"
        if not heads and detected_boards:
            for b_idx, bd in enumerate(detected_boards, start=1):
                bx, by, bw, bh = bd["bbox"]
                heads.append({
                    "signal_head_number": b_idx,
                    "signal_type": "SIGNAL_BOARD",
                    "visible_light_color": bd["color"],
                    "illumination_status": "REFLECTIVE_BOARD",
                    "light_position": bd["shape"],
                    "number_of_visible_aspects": 1,
                    "confidence_score": 0.72,
                    "lenses": [{"cx": bx + bw / 2.0, "cy": by + bh / 2.0, "r": max(bw, bh) / 2.0, "color": bd["color"], "illumination": "REFLECTIVE_BOARD"}],
                    "cx": bx + bw / 2.0,
                    "cy": by + bh / 2.0,
                })

        records: List[Dict[str, Any]] = []

        # No clear signal head / dark / obstructed frame handling
        if not heads and not vision_heads:
            notes = ["No clear signal head or illuminated aspect detected."]
            if gmetrics["mean_brightness"] < 28:
                notes.append("Image appears too dark / obstructed.")
            elif gmetrics["glare_ratio"] > 0.14:
                notes.append("Strong white glare / reflection obscures signal lens.")
            elif gmetrics["is_blurry"]:
                notes.append("Low sharpness / blurry frame.")
            records.append({
                "document_id": document_id,
                "image_filename": image_filename,
                "signal_id": matched_ids[0] if matched_ids else None,
                "signal_type": "UNKNOWN",
                "signal_head_number": 1,
                "visible_light_color": "UNKNOWN",
                "illumination_status": "PARTIAL_GLARE" if gmetrics["glare_ratio"] > 0.18 else "UNKNOWN",
                "light_position": "UNKNOWN",
                "number_of_visible_aspects": 0,
                "extracted_text": (ocr_text[:400] if ocr_text else " ".join(notes)),
                "confidence_score": 0.25 if matched_ids else 0.18,
                "verification_status": "REVIEW_REQUIRED",
                "safety_notice": SAFETY_NOTICE,
                "image_reference": image_reference,
                "extraction_timestamp": ts,
                "metadata": {
                    **gmetrics,
                    "provider": vision_provider,
                    "notes": " ".join(notes),
                },
            })
            return records

        # Merge CV heads with Vision heads when Vision provided results
        if not heads and vision_heads:
            for idx_v, vh in enumerate(vision_heads, start=1):
                raw_sid = vh.get("signal_id")
                sid_clean = str(raw_sid).strip() if raw_sid and str(raw_sid).strip().lower() not in ("null", "none", "unknown", "n/a") else (matched_ids[idx_v - 1] if idx_v - 1 < len(matched_ids) else None)
                records.append({
                    "document_id": document_id,
                    "image_filename": image_filename,
                    "signal_id": sid_clean,
                    "signal_type": str(vh.get("signal_type") or "UNKNOWN").upper(),
                    "signal_head_number": int(vh.get("signal_head_number") or idx_v),
                    "visible_light_color": str(vh.get("visible_light_color") or "UNKNOWN").upper(),
                    "illumination_status": str(vh.get("illumination_status") or "UNKNOWN").upper(),
                    "light_position": str(vh.get("light_position") or "UNKNOWN"),
                    "number_of_visible_aspects": int(vh.get("number_of_visible_aspects") or 0),
                    "extracted_text": (str(vh.get("extracted_text") or "") or ocr_text)[:400],
                    "confidence_score": round(float(vh.get("confidence", 0.65)), 3),
                    "verification_status": "REVIEW_REQUIRED",
                    "safety_notice": SAFETY_NOTICE,
                    "image_reference": image_reference,
                    "extraction_timestamp": ts,
                    "metadata": {
                        **gmetrics,
                        "provider": vision_provider,
                        "uncertain_notes": vh.get("uncertain_notes"),
                    },
                })
            return records

        # Primary path: CV heads anchored by geometry & photometry, cross-checked against Vision if present
        for idx_h, hd in enumerate(heads):
            v_match = vision_heads[idx_h] if idx_h < len(vision_heads) else None
            vis_sid = None
            disagreement_note = ""
            if v_match:
                raw_sid = v_match.get("signal_id")
                if raw_sid and str(raw_sid).strip().lower() not in ("null", "none", "unknown", "n/a"):
                    vis_sid = str(raw_sid).strip()
                v_col = str(v_match.get("visible_light_color") or "").upper()
                if v_col and v_col != "UNKNOWN" and v_col != hd["visible_light_color"]:
                    disagreement_note = f"CV observed {hd['visible_light_color']}, Vision observed {v_col} (flagged for review)."
                    hd["confidence_score"] = round(min(hd["confidence_score"], 0.62), 3)

            signal_id_val = vis_sid or (matched_ids[idx_h] if idx_h < len(matched_ids) else (matched_ids[0] if len(matched_ids) == 1 and len(heads) == 1 else None))
            notes_parts: List[str] = []
            if gmetrics["is_blurry"]:
                notes_parts.append("Blurry/low-res source enhanced")
            if hd["illumination_status"] == "UNLIT":
                notes_parts.append("Colored lens detected without active illumination (UNLIT)")
            elif hd["illumination_status"] == "PARTIAL_GLARE":
                notes_parts.append("Glare/reflection affects lens visibility")
            if disagreement_note:
                notes_parts.append(disagreement_note)

            ext_text = ocr_text[:300]
            if notes_parts:
                note_str = "; ".join(notes_parts)
                ext_text = f"{ext_text} | {note_str}".strip(" |")

            records.append({
                "document_id": document_id,
                "image_filename": image_filename,
                "signal_id": signal_id_val,
                "signal_type": hd["signal_type"],
                "signal_head_number": hd["signal_head_number"],
                "visible_light_color": hd["visible_light_color"],
                "illumination_status": hd["illumination_status"],
                "light_position": hd["light_position"],
                "number_of_visible_aspects": hd["number_of_visible_aspects"],
                "extracted_text": ext_text[:450],
                "confidence_score": hd["confidence_score"],
                "verification_status": "REVIEW_REQUIRED",
                "safety_notice": SAFETY_NOTICE,
                "image_reference": image_reference,
                "extraction_timestamp": ts,
                "metadata": {
                    **gmetrics,
                    "provider": vision_provider,
                    "head_center": {"cx": hd["cx"], "cy": hd["cy"]},
                    "lenses": hd["lenses"],
                    "notes": "; ".join(notes_parts) if notes_parts else None,
                },
            })

        return records

    @staticmethod
    def to_excel_structured_row(rec: Dict[str, Any]) -> Dict[str, Any]:
        """Formats a Phase 5 Railway Signal record using the exact Phase 6 14-column Excel schema."""
        return {
            "Document ID": int(rec.get("document_id")) if str(rec.get("document_id") or "").isdigit() else rec.get("document_id"),
            "Image Filename": str(rec.get("image_filename") or "").strip(),
            "Signal ID": str(rec.get("signal_id") or "").strip(),
            "Signal Type": str(rec.get("signal_type") or "UNKNOWN").strip().upper(),
            "Signal Head Number": int(rec.get("signal_head_number") or 1),
            "Visible Light Color": str(rec.get("visible_light_color") or "UNKNOWN").strip().upper(),
            "Illumination Status": str(rec.get("illumination_status") or "UNKNOWN").strip().upper(),
            "Light Position": str(rec.get("light_position") or "UNKNOWN").strip().upper(),
            "Number of Visible Aspects": int(rec.get("number_of_visible_aspects") or 0),
            "Extracted Text": " ".join(str(rec.get("extracted_text") or "").split()),
            "Confidence Score": round(float(rec.get("confidence_score") or 0.0), 3),
            "Verification Status": str(rec.get("verification_status") or "REVIEW_REQUIRED").strip().upper(),
            "Image Reference": str(rec.get("image_reference") or "").strip(),
            "Extraction Timestamp": str(rec.get("extraction_timestamp") or "").strip(),
        }
