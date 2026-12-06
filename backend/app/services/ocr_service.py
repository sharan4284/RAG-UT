"""
Enterprise OCR & Image Preprocessing Service.
Uses OpenCV preprocessing (deskewing, denoising, contrast CLAHE, upscaling)
paired with RapidOCR (ONNX Runtime PaddleOCR) as primary engine and
Tesseract OCR as optional fallback. Zero external binary requirement on Windows.
"""

import importlib.util
import logging
import os
import re
import shutil
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import cv2
import numpy as np

HAS_RAPIDOCR = importlib.util.find_spec("rapidocr_onnxruntime") is not None
RapidOCR = None

try:
    import pytesseract
    HAS_PYTESSERACT_PKG = True
except Exception:
    pytesseract = None
    HAS_PYTESSERACT_PKG = False

logger = logging.getLogger(__name__)


class OCRService:
    """Thread-safe lazy singleton wrapper around RapidOCR + OpenCV + Tesseract."""

    _rapid_instance = None

    @staticmethod
    def _is_low_memory_container() -> bool:
        if os.environ.get("RENDER") or os.environ.get("RENDER_SERVICE_ID"):
            return True
        if os.name == "posix":
            for cg in ("/sys/fs/cgroup/memory.max", "/sys/fs/cgroup/memory/memory.limit_in_bytes"):
                try:
                    raw = Path(cg).read_text().strip()
                    if raw.isdigit() and int(raw) <= 1024 * 1024 * 1024:
                        return True
                except Exception:
                    pass
        return False

    def __init__(self, preferred_engine: str = "auto"):
        pref = (preferred_engine or "auto").strip().lower()
        if pref == "auto":
            env_pref = os.environ.get("OCR_ENGINE", "").strip().lower()
            if env_pref:
                pref = env_pref
            elif self._is_low_memory_container() and self.has_tesseract_binary():
                # 512MB-1GB containers (e.g. Render) run Tesseract subprocesses cleanly without keeping PaddleOCR ONNX models in RAM
                pref = "tesseract"
        self.preferred_engine = pref

    @classmethod
    def _get_rapidocr(cls) -> Optional[Any]:
        if not HAS_RAPIDOCR or cls._is_low_memory_container():
            return None
        if cls._rapid_instance is None:
            try:
                try:
                    cv2.setNumThreads(1)
                except Exception:
                    pass
                from rapidocr_onnxruntime import RapidOCR as _RapidOCRCls
                cls._rapid_instance = _RapidOCRCls()
                logger.info("Initialized RapidOCR ONNX runtime engine.")
            except Exception as e:
                logger.warning(f"Failed to initialize RapidOCR: {e}")
                cls._rapid_instance = False
        return cls._rapid_instance if cls._rapid_instance else None

    @staticmethod
    def has_tesseract_binary() -> bool:
        if not HAS_PYTESSERACT_PKG:
            return False
        if shutil.which("tesseract"):
            return True
        for candidate in (
            r"C:\Program Files\Tesseract-OCR\tesseract.exe",
            r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        ):
            if Path(candidate).exists():
                pytesseract.pytesseract.tesseract_cmd = candidate
                return True
        return False

    @classmethod
    def get_health(cls) -> Dict[str, Any]:
        # Report availability cleanly without eagerly instantiating ~250MB ONNX OCR weights during health probes
        pref = os.environ.get("OCR_ENGINE", "auto").strip().lower()
        tess_ok = cls.has_tesseract_binary()
        if pref == "auto" and cls._is_low_memory_container() and tess_ok:
            pref = "tesseract"
        rapid_ok = (pref != "tesseract") and bool(HAS_RAPIDOCR and cls._rapid_instance is not False)
        if rapid_ok:
            return {
                "status": "READY",
                "engine": "RapidOCR (ONNX PaddleOCR)" + (" + Tesseract" if tess_ok else ""),
                "rapidocr_available": True,
                "tesseract_available": tess_ok,
            }
        if tess_ok:
            return {
                "status": "READY",
                "engine": "Tesseract OCR",
                "rapidocr_available": False,
                "tesseract_available": True,
            }
        return {
            "status": "ERROR",
            "engine": "None",
            "rapidocr_available": False,
            "tesseract_available": False,
        }

    def preprocess_image(self, img: np.ndarray, deskew: bool = True) -> np.ndarray:
        """
        Enhances scanned documents & low-contrast images before OCR:
        upscales small inputs, applies CLAHE contrast enhancement, mild denoising, and deskewing.
        """
        if img is None or img.size == 0:
            return img

        work = img.copy()
        h, w = work.shape[:2]

        # Downscale oversized scans so intermediate buffers stay bounded on 512MB hosts
        max_dim = 1200 if self._is_low_memory_container() else 1800
        if max(h, w) > max_dim:
            scale = float(max_dim) / max(h, w)
            work = cv2.resize(work, (max(1, int(w * scale)), max(1, int(h * scale))), interpolation=cv2.INTER_AREA)
            h, w = work.shape[:2]

        # Upscale low-resolution crops
        if min(h, w) < 40:
            scale = max(2.5, 64.0 / max(min(h, w), 1))
            work = cv2.resize(work, (int(w * scale), int(h * scale)), interpolation=cv2.INTER_CUBIC)
        elif max(h, w) < 900:
            # Moderate upscale for small screenshots/scans without bloating large pages
            scale = min(1.5, 1100.0 / max(h, w))
            if scale > 1.05:
                work = cv2.resize(work, (int(w * scale), int(h * scale)), interpolation=cv2.INTER_CUBIC)

        if deskew:
            work = self._deskew(work)

        # Apply bilateral denoising selectively only when local variance indicates scan noise
        try:
            gray_check = cv2.cvtColor(work, cv2.COLOR_BGR2GRAY) if len(work.shape) == 3 else work
            contrast_std = float(np.std(gray_check))
            if contrast_std < 52.0:
                work = cv2.bilateralFilter(work, d=5, sigmaColor=25, sigmaSpace=25)
        except Exception:
            pass

        if len(work.shape) == 3:
            lab = cv2.cvtColor(work, cv2.COLOR_BGR2LAB)
            l, a, b = cv2.split(lab)
            clahe = cv2.createCLAHE(clipLimit=1.8, tileGridSize=(8, 8))
            cl = clahe.apply(l)
            work = cv2.cvtColor(cv2.merge((cl, a, b)), cv2.COLOR_LAB2BGR)
        else:
            clahe = cv2.createCLAHE(clipLimit=1.8, tileGridSize=(8, 8))
            work = clahe.apply(work)

        return work

    @staticmethod
    def _detect_osd_rotation(img: np.ndarray) -> int:
        if OCRService._is_low_memory_container() or not OCRService.has_tesseract_binary():
            return 0
        try:
            osd = pytesseract.image_to_osd(img)
            for line in osd.splitlines():
                if line.lower().startswith("rotate:"):
                    deg = int(line.split(":", 1)[1].strip())
                    if deg in (90, 180, 270):
                        return deg
        except Exception:
            pass
        return 0

    @staticmethod
    def _rotate_degrees(img: np.ndarray, deg: int) -> np.ndarray:
        if deg == 90:
            return cv2.rotate(img, cv2.ROTATE_90_CLOCKWISE)
        if deg == 180:
            return cv2.rotate(img, cv2.ROTATE_180)
        if deg == 270:
            return cv2.rotate(img, cv2.ROTATE_90_COUNTERCLOCKWISE)
        return img

    @staticmethod
    def _deskew(img: np.ndarray) -> np.ndarray:
        """Corrects minor scan tilt angles (-15° to +15°)."""
        try:
            gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY) if len(img.shape) == 3 else img
            inv = cv2.bitwise_not(gray)
            _, thresh = cv2.threshold(inv, 0, 255, cv2.THRESH_BINARY | cv2.THRESH_OTSU)
            coords = np.column_stack(np.where(thresh > 0))
            if len(coords) < 200:
                return img
            angle = cv2.minAreaRect(coords)[-1]
            if angle < -45:
                angle = -(90 + angle)
            else:
                angle = -angle
            # Only apply deskew for modest realistic skew angles
            if abs(angle) < 0.5 or abs(angle) > 15.0:
                return img
            h, w = img.shape[:2]
            center = (w // 2, h // 2)
            mat = cv2.getRotationMatrix2D(center, angle, 1.0)
            return cv2.warpAffine(
                img, mat, (w, h), flags=cv2.INTER_CUBIC, borderMode=cv2.BORDER_REPLICATE
            )
        except Exception:
            return img

    @staticmethod
    def _needs_rotation_retry(boxes: List[Dict[str, Any]], avg_conf: float) -> bool:
        if len(boxes) < 2 or avg_conf < 0.65:
            return True
        long_boxes = [b for b in boxes if len(str(b.get("text") or "").strip()) >= 3]
        if len(long_boxes) >= 3:
            vert = sum(1 for b in long_boxes if b["bbox"][3] > b["bbox"][2] * 1.35)
            if vert / len(long_boxes) >= 0.45:
                return True
        return False

    @staticmethod
    def _ocr_readability_score(boxes: List[Dict[str, Any]]) -> float:
        score = 0.0
        for b in boxes:
            txt = str(b.get("text") or "").strip()
            conf = float(b.get("confidence", 0.5))
            bw, bh = b["bbox"][2], max(b["bbox"][3], 1)
            horiz_bonus = 1.15 if bw >= bh else 0.65
            alnum_len = sum(1 for ch in txt if ch.isalnum())
            score += conf * max(alnum_len, 1) * horiz_bonus
        return score

    @staticmethod
    def _parse_rapidocr_result(raw_res: Any) -> List[Dict[str, Any]]:
        boxes: List[Dict[str, Any]] = []
        if not raw_res:
            return boxes
        for item in raw_res:
            pts, txt, conf = item[0], str(item[1]).strip(), float(item[2])
            if not txt:
                continue
            xs = [int(p[0]) for p in pts]
            ys = [int(p[1]) for p in pts]
            x1, y1, x2, y2 = min(xs), min(ys), max(xs), max(ys)
            boxes.append({
                "text": txt,
                "bbox": [x1, y1, max(1, x2 - x1), max(1, y2 - y1)],
                "center": [int((x1 + x2) / 2), int((y1 + y2) / 2)],
                "confidence": round(conf, 3),
            })
        return boxes

    @staticmethod
    def _run_tesseract_once(proc_img: np.ndarray) -> Tuple[List[Dict[str, Any]], str, float]:
        gray = cv2.cvtColor(proc_img, cv2.COLOR_BGR2GRAY) if len(proc_img.shape) == 3 else proc_img
        _, thresh = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
        data = pytesseract.image_to_data(thresh, output_type=pytesseract.Output.DICT)
        boxes: List[Dict[str, Any]] = []
        line_buckets: Dict[Tuple[int, int, int], List[str]] = {}
        for i in range(len(data["text"])):
            txt = str(data["text"][i]).strip()
            conf_raw = float(data["conf"][i])
            if txt and conf_raw > 30:
                x, y, w, h = (
                    int(data["left"][i]),
                    int(data["top"][i]),
                    int(data["width"][i]),
                    int(data["height"][i]),
                )
                boxes.append({
                    "text": txt,
                    "bbox": [x, y, w, h],
                    "center": [x + w // 2, y + h // 2],
                    "confidence": round(conf_raw / 100.0, 3),
                })
                key = (
                    int(data.get("block_num", [0])[i]),
                    int(data.get("par_num", [0])[i]),
                    int(data.get("line_num", [0])[i]),
                )
                line_buckets.setdefault(key, []).append(txt)
        text_str = "\n".join(" ".join(words) for words in line_buckets.values()).strip()
        avg_conf = round(sum(b["confidence"] for b in boxes) / len(boxes), 3) if boxes else 0.0
        return boxes, text_str, avg_conf

    def extract_text_and_boxes(
        self,
        image_input: Any,
        preprocess: bool = True,
        deskew: bool = True,
    ) -> Dict[str, Any]:
        """
        Runs OCR on a file path or OpenCV numpy ndarray.
        Returns full ordered reading text, individual text boxes, average confidence, and engine name.
        """
        img = None
        if isinstance(image_input, (str, Path)):
            img = cv2.imread(str(image_input))
        elif isinstance(image_input, np.ndarray):
            img = image_input

        if img is None or img.size == 0:
            return {"text": "", "boxes": [], "avg_confidence": 0.0, "engine": "none"}

        proc_img = self.preprocess_image(img, deskew=deskew) if preprocess else img

        use_tesseract_only = self.preferred_engine == "tesseract" and self.has_tesseract_binary()
        if not use_tesseract_only:
            rapid = self._get_rapidocr()
            if rapid is not None:
                try:
                    result, _ = rapid(proc_img)
                    boxes = self._parse_rapidocr_result(result)
                    text_str = self._reconstruct_reading_order(boxes)
                    avg_conf = (
                        round(sum(b["confidence"] for b in boxes) / len(boxes), 3)
                        if boxes
                        else 0.0
                    )
                    rotation_applied = 0

                    # Auto-rotation recovery if upright OCR is weak or landscape-rotated (90/180/270 deg scan)
                    if preprocess and min(proc_img.shape[:2]) > 80 and self._needs_rotation_retry(boxes, avg_conf):
                        best_score = self._ocr_readability_score(boxes)
                        osd_deg = self._detect_osd_rotation(proc_img)
                        cand_degs = [osd_deg] if osd_deg in (90, 180, 270) else [90, 180, 270]
                        for deg in cand_degs:
                            rot_img = self._rotate_degrees(proc_img, deg)
                            rot_raw, _ = rapid(rot_img)
                            rot_boxes = self._parse_rapidocr_result(rot_raw)
                            rot_score = self._ocr_readability_score(rot_boxes)
                            if rot_score > best_score * 1.15 and rot_boxes:
                                best_score = rot_score
                                boxes = rot_boxes
                                text_str = self._reconstruct_reading_order(boxes)
                                avg_conf = round(sum(b["confidence"] for b in boxes) / len(boxes), 3)
                                rotation_applied = deg

                    return {
                        "text": text_str,
                        "boxes": boxes,
                        "avg_confidence": avg_conf,
                        "engine": "rapidocr",
                        "rotation_applied": rotation_applied,
                    }
                except Exception as e:
                    logger.warning(f"RapidOCR execution error: {e}")

        # Tesseract fallback (with automatic OSD/landscape rotation recovery)
        if self.has_tesseract_binary():
            try:
                if self._is_low_memory_container():
                    os.environ.setdefault("OMP_THREAD_LIMIT", "1")
                boxes, text_str, avg_conf = self._run_tesseract_once(proc_img)
                rotation_applied = 0
                if preprocess and min(proc_img.shape[:2]) > 80 and self._needs_rotation_retry(boxes, avg_conf):
                    best_score = self._ocr_readability_score(boxes)
                    osd_deg = self._detect_osd_rotation(proc_img)
                    cand_degs = [osd_deg] if osd_deg in (90, 180, 270) else [90, 270, 180]
                    for deg in cand_degs:
                        rot_img = self._rotate_degrees(proc_img, deg)
                        r_boxes, r_text, r_conf = self._run_tesseract_once(rot_img)
                        r_score = self._ocr_readability_score(r_boxes)
                        if r_score > best_score * 1.15 and r_boxes:
                            best_score = r_score
                            boxes, text_str, avg_conf = r_boxes, r_text, r_conf
                            rotation_applied = deg
                return {
                    "text": text_str,
                    "boxes": boxes,
                    "avg_confidence": avg_conf,
                    "engine": "tesseract",
                    "rotation_applied": rotation_applied,
                }
            except Exception as e:
                logger.warning(f"Tesseract OCR error: {e}")

        return {"text": "", "boxes": [], "avg_confidence": 0.0, "engine": "unavailable"}

    @staticmethod
    def _reconstruct_reading_order(boxes: List[Dict[str, Any]]) -> str:
        """Groups OCR bounding boxes into horizontal lines so tables and multi-column layouts remain readable."""
        if not boxes:
            return ""
        sorted_by_y = sorted(boxes, key=lambda b: b["bbox"][1])
        lines: List[List[Dict[str, Any]]] = []
        for b in sorted_by_y:
            cy = b["center"][1]
            bh = max(b["bbox"][3], 12)
            placed = False
            for line in lines:
                ref_y = sum(item["center"][1] for item in line) / len(line)
                if abs(cy - ref_y) <= max(10, bh * 0.6):
                    line.append(b)
                    placed = True
                    break
            if not placed:
                lines.append([b])

        rendered_lines = []
        for line in lines:
            line.sort(key=lambda item: item["bbox"][0])
            rendered_lines.append("  ".join(item["text"] for item in line))
        return "\n".join(rendered_lines)

    @staticmethod
    def reconstruct_table_from_boxes(
        boxes: List[Dict[str, Any]], min_rows: int = 3, min_cols: int = 2
    ) -> Optional[Dict[str, Any]]:
        """
        Detects columnar tabular alignment inside OCR bounding boxes (for scanned images/PNG tables)
        and converts them into structured headers & rows.
        """
        if len(boxes) < min_rows * min_cols:
            return None

        # Cluster into horizontal rows
        sorted_y = sorted(boxes, key=lambda b: b["center"][1])
        rows_raw: List[List[Dict[str, Any]]] = []
        for b in sorted_y:
            cy = b["center"][1]
            bh = max(b["bbox"][3], 12)
            matched = False
            for r in rows_raw:
                avg_y = sum(x["center"][1] for x in r) / len(r)
                if abs(cy - avg_y) <= max(10, bh * 0.6):
                    r.append(b)
                    matched = True
                    break
            if not matched:
                rows_raw.append([b])

        # Merge single-space adjacent word boxes into logical multi-word cell spans BEFORE counting columns
        def _is_pure_num_tok(txt: str) -> bool:
            return bool(re.fullmatch(r"[+-]?[$€£₹]?\d[\d,]*(?:\.\d+)?%?", txt.strip()))

        merged_rows_raw: List[List[Dict[str, Any]]] = []
        for r in rows_raw:
            sr = sorted(r, key=lambda x: x["bbox"][0])
            merged: List[Dict[str, Any]] = [dict(sr[0])]
            for nxt in sr[1:]:
                prev = merged[-1]
                px0, py0, pw, ph = prev["bbox"]
                nx0, ny0, nw, nh = nxt["bbox"]
                gap = nx0 - (px0 + pw)
                avg_h = max(10.0, (ph + nh) / 2.0)
                both_num = _is_pure_num_tok(prev["text"]) and _is_pure_num_tok(nxt["text"])
                if gap <= max(7.5, avg_h * 0.78) and not (both_num and gap > avg_h * 0.35):
                    nx1 = max(px0 + pw, nx0 + nw)
                    ny1 = max(py0 + ph, ny0 + nh)
                    new_x0 = min(px0, nx0)
                    new_y0 = min(py0, ny0)
                    merged[-1] = {
                        "text": f"{prev['text']} {nxt['text']}".strip(),
                        "bbox": [new_x0, new_y0, max(1, nx1 - new_x0), max(1, ny1 - new_y0)],
                        "center": [int((new_x0 + nx1) / 2), int((new_y0 + ny1) / 2)],
                        "confidence": min(prev.get("confidence", 0.9), nxt.get("confidence", 0.9)),
                    }
                else:
                    merged.append(dict(nxt))
            merged_rows_raw.append(merged)

        # Filter to multi-cell rows
        multi_rows = [sorted(r, key=lambda x: x["bbox"][0]) for r in merged_rows_raw if len(r) >= min_cols]
        if len(multi_rows) < min_rows:
            return None

        # Check column consistency: at least half of multi_rows share similar column count
        col_counts = [len(r) for r in multi_rows]
        target_cols = max(set(col_counts), key=col_counts.count)
        aligned_rows = [r for r in multi_rows if abs(len(r) - target_cols) <= 1]
        if len(aligned_rows) < min_rows or target_cols < min_cols:
            return None

        # Determine column X-centers from the most populated row matching target_cols
        template_rows = [r for r in aligned_rows if len(r) == target_cols]
        if not template_rows:
            return None
        col_centers = [
            sum(r[c]["center"][0] for r in template_rows) / len(template_rows)
            for c in range(target_cols)
        ]

        matrix: List[List[str]] = []
        for r in aligned_rows:
            row_cells = [""] * target_cols
            for cell in r:
                # Assign to nearest column center
                nearest_c = min(
                    range(target_cols), key=lambda idx: abs(cell["center"][0] - col_centers[idx])
                )
                row_cells[nearest_c] = (
                    f"{row_cells[nearest_c]} {cell['text']}".strip()
                    if row_cells[nearest_c]
                    else cell["text"]
                )
            matrix.append(row_cells)

        if len(matrix) < min_rows:
            return None

        return {
            "headers": matrix[0],
            "rows": matrix[1:],
        }
