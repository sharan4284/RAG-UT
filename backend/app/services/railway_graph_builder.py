"""
Real-Time Railway Track Graph Extraction & Topology Preservation Engine (Phases 3, 4, 6 & 9).

Converts CAD vector geometry (horizontal track corridors, turnout diagonals, non-connected
perpendicular crossings) + spatial OCR/digital text boxes + EngineeringDrawingReport entities
into an interactive, coordinate-traceable railway topology graph and 11 categorized tables.
"""

from __future__ import annotations

import logging
import math
import re
from typing import Any, Dict, List, Optional, Tuple

from app.models.engineering_schemas import NOT_FOUND_VALUE, EngineeringDrawingReport
from app.models.railway_graph_schemas import (
    NEEDS_VERIFICATION,
    SAFETY_DISCLAIMER,
    RailwayGraphEdge,
    RailwayGraphExtractionResult,
    RailwayGraphNode,
)

logger = logging.getLogger(__name__)


def _norm(s: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", (s or "").upper())


def _pct(val: float, total: float) -> float:
    if total <= 0:
        return 0.0
    return round(max(0.0, min(100.0, (val / total) * 100.0)), 3)


class RailwayGraphBuilder:
    """Builds coordinate-preserving railway topology graphs and 11 structured tables."""

    POINT_RE = re.compile(
        r"\b(?:PTS?\.?\s*(?:No\.?|Nos\.?)?\s*|PT\.?\s*(?:No\.?|Nos\.?)?\s*)(10[1-9][AB]?)\b|\b(10[1-9][AB]?)\s*(?:NORMAL|REVERSE)\b",
        re.IGNORECASE,
    )
    TC_RE = re.compile(r"\b(O[ABD][12][T]?|10[1-6][AB]?T|4[67][AX]?T|C46T|T\.?C\.?\s*\d+[A-Z]?)\b", re.IGNORECASE)

    def build_graph(
        self,
        document_id: int,
        filename: str,
        eng_report: EngineeringDrawingReport,
        inspector_payload: Dict[str, Any],
    ) -> RailwayGraphExtractionResult:
        page_metrics = inspector_payload.get("page_metrics") or []
        p1 = page_metrics[0] if page_metrics else {}
        page_w = float(p1.get("width_pt") or 5000.0)
        page_h = float(p1.get("height_pt") or 1700.0)

        evidence = list(inspector_payload.get("digital_spans") or []) + list(inspector_payload.get("ocr_boxes") or [])
        vectors_all = inspector_payload.get("vector_segments") or []
        vec_p1 = vectors_all[0] if vectors_all else {}
        corridors = list(vec_p1.get("track_corridors") or [])
        turnouts_diag = list(vec_p1.get("turnout_diagonals") or [])
        crossings_vert = list(vec_p1.get("crossings") or [])

        nodes: List[RailwayGraphNode] = []
        edges: List[RailwayGraphEdge] = []
        seen_node_ids = set()

        def _add_node(node: RailwayGraphNode) -> None:
            if node.id not in seen_node_ids:
                seen_node_ids.add(node.id)
                nodes.append(node)

        ov = eng_report.overview
        # 1. Station central entity node (locate station building or center of yard)
        stn_anchor = next(
            (b for b in evidence if "STN. BLDG" in str(b.get("text") or "").upper() or ov.railway_station_name in str(b.get("text") or "").upper()),
            None,
        )
        sx = float(stn_anchor["cx"]) if stn_anchor else page_w * 0.48
        sy = float(stn_anchor["cy"]) if stn_anchor else page_h * 0.48
        _add_node(
            RailwayGraphNode(
                id="STN_MAIN",
                component_type="station",
                label=f"{ov.railway_station_name} ({ov.station_code})" if ov.station_code != NOT_FOUND_VALUE else ov.railway_station_name,
                normalized_value=ov.railway_station_name,
                page=1,
                x=round(sx, 1),
                y=round(sy, 1),
                width=float(stn_anchor.get("width", 140)) if stn_anchor else 140.0,
                height=float(stn_anchor.get("height", 28)) if stn_anchor else 28.0,
                x_pct=_pct(sx, page_w),
                y_pct=_pct(sy, page_h),
                direction="COMMON",
                confidence=ov.overall_confidence or 0.95,
                source_ref=f"{filename} · Page 1",
                verification_status="VERIFIED" if ov.railway_station_name != NOT_FOUND_VALUE else NEEDS_VERIFICATION,
                attributes={"drawing_number": ov.drawing_number, "division": ov.division, "zone": ov.railway_zone},
            )
        )

        # 2. Vector Track Corridors -> Track Junction Nodes + Main/Loop Edges
        corridor_meta: List[Dict[str, Any]] = []
        track_line_labels = [
            b for b in evidence
            if re.search(r"\b(?:MAIN\s*LINE|LOOP\s*LINE|GOODS\s*CUM\s*PASSENGER\s*LINE|NO\s*STABLING\s*LINE|STR\s*L/[12])\b", str(b.get("text") or ""), re.I)
        ]

        # Ensure at least top corridors exist even if vector strokes were sparse on a scanned drawing
        if not corridors and eng_report.tracks:
            for idx, tr in enumerate([t for t in eng_report.tracks if t.track_layout == "Track Line"][:6]):
                ty = page_h * (0.36 + idx * 0.055)
                corridors.append({
                    "page": 1,
                    "y": round(ty, 1),
                    "x_start": round(page_w * 0.12, 1),
                    "x_end": round(page_w * 0.88, 1),
                    "total_length": round(page_w * 0.76, 1),
                    "segments": 1,
                    "red_segments": 1,
                    "black_segments": 0,
                    "green_segments": 0,
                })

        # Keep primary distinct track corridors separated by at least 9 pt vertically
        distinct_corridors: List[Dict[str, Any]] = []
        for c in sorted(corridors, key=lambda x: x["total_length"], reverse=True):
            if not any(abs(c["y"] - ex["y"]) <= 9.0 for ex in distinct_corridors):
                distinct_corridors.append(c)
            if len(distinct_corridors) >= 14:
                break
        distinct_corridors.sort(key=lambda c: c["y"])

        for idx, c in enumerate(distinct_corridors, start=1):
            cy = float(c["y"])
            x0, x1 = float(c["x_start"]), float(c["x_end"])
            # Find nearest explicit Track Line label to this Y-corridor
            near_lbls = [
                lb for lb in track_line_labels
                if abs(float(lb.get("cy", 0)) - cy) <= 38.0
                and x0 - 150 <= float(lb.get("cx", 0)) <= x1 + 150
            ]
            if near_lbls:
                raw_lbl = str(near_lbls[0]["text"]).strip()
                m_trk_only = re.search(
                    r"\b((?:UP|DN|DOWN|COMMON)?\s*(?:MAIN|LOOP|GOODS|PASSENGER|STABLING|SIDING)\s*(?:LINE)?(?:\s*(?:NO\.?\s*)?\d+)?)\b",
                    raw_lbl,
                    re.I,
                )
                lbl_text = re.sub(r"\s+", " ", m_trk_only.group(1)).strip().upper() if (m_trk_only and len(raw_lbl) > 36) else raw_lbl
            else:
                lbl_text = f"Track Corridor #{idx}"
            is_loop = "LOOP" in lbl_text.upper() or "STABLING" in lbl_text.upper() or "GOODS" in lbl_text.upper()
            is_main = "MAIN" in lbl_text.upper() or (not is_loop and (x1 - x0) >= 0.45 * page_w)
            edge_kind = "loop_line" if is_loop else ("main_track" if is_main else "loop_line")
            direction = "UP" if "UP" in lbl_text.upper() else ("DN" if "DN" in lbl_text.upper() else ("COMMON" if not is_loop else "LOOP"))
            l_col = "red" if c.get("red_segments", 0) > c.get("black_segments", 0) else ("green" if c.get("green_segments", 0) > c.get("black_segments", 0) else "black")

            n_left_id = f"TRK_{idx}_L"
            n_right_id = f"TRK_{idx}_R"
            _add_node(RailwayGraphNode(
                id=n_left_id,
                component_type="track_junction",
                label=f"{lbl_text} (Start)",
                normalized_value=lbl_text,
                page=1,
                x=x0, y=cy, width=16, height=16,
                x_pct=_pct(x0, page_w), y_pct=_pct(cy, page_h),
                direction=direction,
                track_ref=lbl_text,
                confidence=0.94 if near_lbls else 0.78,
                source_ref=f"{filename} · Vector Y={int(cy)}",
                verification_status="VERIFIED" if near_lbls else NEEDS_VERIFICATION,
            ))
            _add_node(RailwayGraphNode(
                id=n_right_id,
                component_type="track_junction",
                label=f"{lbl_text} (End)",
                normalized_value=lbl_text,
                page=1,
                x=x1, y=cy, width=16, height=16,
                x_pct=_pct(x1, page_w), y_pct=_pct(cy, page_h),
                direction=direction,
                track_ref=lbl_text,
                confidence=0.94 if near_lbls else 0.78,
                source_ref=f"{filename} · Vector Y={int(cy)}",
                verification_status="VERIFIED" if near_lbls else NEEDS_VERIFICATION,
            ))
            edges.append(RailwayGraphEdge(
                id=f"E_TRK_{idx}",
                source=n_left_id,
                target=n_right_id,
                edge_type=edge_kind,
                label=lbl_text,
                direction=direction,
                line_color=l_col,
                track_ref=lbl_text,
                crossing_only=False,
                uncertain=not bool(near_lbls),
                confidence=0.95 if near_lbls else 0.76,
                source_ref=f"{filename} · Vector Corridor #{idx}",
                verification_status="VERIFIED" if near_lbls else NEEDS_VERIFICATION,
            ))
            corridor_meta.append({"idx": idx, "y": cy, "x_start": x0, "x_end": x1, "label": lbl_text, "left_id": n_left_id, "right_id": n_right_id, "dir": direction})

        def _nearest_corridor(px: float, py: float, max_dy: float = 55.0) -> Tuple[Optional[Dict[str, Any]], bool]:
            if not corridor_meta:
                return None, True
            in_x = [cm for cm in corridor_meta if cm["x_start"] - 120 <= px <= cm["x_end"] + 120] or corridor_meta
            best = min(in_x, key=lambda cm: abs(cm["y"] - py))
            dy = abs(best["y"] - py)
            return (best, dy > max_dy)

        # 3. Signals -> Signal Nodes + Track Attachment Edges (never fabricating unverified track links)
        for s in eng_report.signals:
            bb = s.position_bbox
            bx = float(bb.x) if bb else page_w * 0.5
            by = float(bb.y) if bb else page_h * 0.45
            in_yard_band = (0.12 * page_h) <= by <= (0.76 * page_h)
            corr, uncertain_trk = _nearest_corridor(bx, by) if in_yard_band else (None, True)
            trk_name = corr["label"] if corr and not uncertain_trk else (s.associated_line if s.associated_line != NOT_FOUND_VALUE else NEEDS_VERIFICATION)

            nid = f"SIG_{_norm(s.signal_id)}"
            _add_node(RailwayGraphNode(
                id=nid,
                component_type="signal",
                label=f"{s.signal_id} ({s.signal_category})",
                normalized_value=s.signal_id,
                page=s.page_number,
                x=bx, y=by,
                width=float(bb.width) if bb else 24.0,
                height=float(bb.height) if bb else 16.0,
                x_pct=_pct(bx, page_w), y_pct=_pct(by, page_h),
                direction=s.signal_direction,
                track_ref=trk_name,
                chainage=s.associated_chainage,
                confidence=s.confidence,
                source_ref=f"{filename} · P{s.page_number}",
                verification_status="VERIFIED" if (s.verification_status == "valid" and s.signal_direction != NOT_FOUND_VALUE) else NEEDS_VERIFICATION,
                attributes={"category": s.signal_category, "annotations": s.associated_annotations},
            ))
            if corr and in_yard_band:
                edges.append(RailwayGraphEdge(
                    id=f"E_{nid}_{corr['left_id']}",
                    source=nid,
                    target=corr["left_id"] if abs(bx - corr["x_start"]) <= abs(bx - corr["x_end"]) else corr["right_id"],
                    edge_type="uncertain_connection" if uncertain_trk else "route_link",
                    label=f"{s.signal_id} on {corr['label']}" if not uncertain_trk else f"{s.signal_id} (proximity uncertain)",
                    direction=s.signal_direction,
                    line_color="dashed" if uncertain_trk else "black",
                    track_ref=corr["label"],
                    chainage=s.associated_chainage,
                    uncertain=uncertain_trk,
                    confidence=round(s.confidence * (0.65 if uncertain_trk else 0.92), 3),
                    source_ref=f"{filename} · Spatial Association",
                    verification_status=NEEDS_VERIFICATION if uncertain_trk else "VERIFIED",
                ))

        # 4. Points / Turnouts / Crossovers (Distinguished strictly from non-connected crossings)
        point_boxes: Dict[str, List[Dict[str, Any]]] = {}
        for b in evidence:
            txt = str(b.get("text") or "")
            for m in self.POINT_RE.finditer(txt):
                pid = (m.group(1) or m.group(2) or "").upper()
                if pid:
                    point_boxes.setdefault(pid, []).append(b)
            # Also catch compound "FOR PTS. 101", "PTS. 102, 104"
            if re.search(r"\bPTS?\.?", txt, re.I):
                for num in re.findall(r"\b(10[1-9][AB]?)\b", txt.upper()):
                    point_boxes.setdefault(num, []).append(b)

        # 4a. Enrich Points & Crossings from structured bordered tables (pdfplumber raw rows)
        pt_table_meta: Dict[str, Dict[str, Any]] = {}
        tc_table_meta: Dict[str, Dict[str, Any]] = {}
        for st in (inspector_payload.get("subtables") or []):
            raw_rows = st.get("raw_pdfplumber_rows") or []
            if len(raw_rows) < 2:
                continue
            hdrs_list = [" ".join(str(c or "").split()).upper() for c in raw_rows[0]]
            hdr_blob = " ".join(hdrs_list)
            if "POINT" in hdr_blob and any(k in hdr_blob for k in ("MACHINE", "ANGLE", "CHAIN", "TRACK LINK", "STATUS")):
                for r in raw_rows[1:]:
                    cells = [" ".join(str(c or "").split()) for c in r]
                    if not any(cells):
                        continue
                    rm = {hdrs_list[i]: cells[i] for i in range(min(len(hdrs_list), len(cells)))}
                    p_raw = next((v for k, v in rm.items() if "POINT NO" in k or k == "POINT" or ("POINT" in k and "MACHINE" not in k)), "")
                    m_pid = re.search(r"(\d{3}[AB]?)", p_raw.upper())
                    if not m_pid:
                        continue
                    pt_table_meta[m_pid.group(1)] = {
                        "point_machine": next((v for k, v in rm.items() if "MACHINE" in k and v), NOT_FOUND_VALUE),
                        "crossing_angle": next((v for k, v in rm.items() if "ANGLE" in k and v), NOT_FOUND_VALUE),
                        "chainage": next((v for k, v in rm.items() if "CHAIN" in k and v), NOT_FOUND_VALUE),
                        "track_link": next((v for k, v in rm.items() if "TRACK" in k and v), NOT_FOUND_VALUE),
                        "status": next((v for k, v in rm.items() if "STATUS" in k and v), NOT_FOUND_VALUE),
                    }
            elif "TRACK CIRCUIT" in hdr_blob or ("TC" in hdrs_list and any(k in hdr_blob for k in ("START", "END", "TRACK"))):
                for r in raw_rows[1:]:
                    cells = [" ".join(str(c or "").split()) for c in r]
                    if not any(cells):
                        continue
                    rm = {hdrs_list[i]: cells[i] for i in range(min(len(hdrs_list), len(cells)))}
                    tid_raw = next((v.strip().upper() for k, v in rm.items() if ("CIRCUIT" in k or k in ("TC", "TC ID")) and v), "")
                    if not tid_raw:
                        continue
                    tc_table_meta[tid_raw] = {
                        "track_ref": next((v for k, v in rm.items() if "TRACK NAME" in k or (k == "TRACK") and v), NOT_FOUND_VALUE),
                        "start_ch": next((v for k, v in rm.items() if "START" in k and v), NOT_FOUND_VALUE),
                        "end_ch": next((v for k, v in rm.items() if "END" in k and v), NOT_FOUND_VALUE),
                        "tc_type": next((v for k, v in rm.items() if "TYPE" in k and v), "Track Circuit"),
                    }

        point_rows: List[Dict[str, Any]] = []
        for pid, pboxes in sorted(point_boxes.items()):
            best = max(pboxes, key=lambda x: float(x.get("confidence", 0.0)))
            px, py = float(best.get("cx", page_w * 0.5)), float(best.get("cy", page_h * 0.5))
            # Check if any turnout diagonal lies near this point
            has_diag = any(
                min(abs(px - d["x1"]), abs(px - d["x2"])) <= 140.0 and abs(py - ((d["y1"] + d["y2"]) / 2.0)) <= 90.0
                for d in turnouts_diag
            )
            corr, unc = _nearest_corridor(px, py)
            tmeta = pt_table_meta.get(pid) or {}
            t_ref = tmeta.get("track_link") if (tmeta.get("track_link") and tmeta.get("track_link") != NOT_FOUND_VALUE) else (corr["label"] if corr and not unc else NEEDS_VERIFICATION)
            p_ch = tmeta.get("chainage") or NOT_FOUND_VALUE
            nid = f"PT_{pid}"
            _add_node(RailwayGraphNode(
                id=nid,
                component_type="point",
                label=f"Point {pid}",
                normalized_value=pid,
                page=int(best.get("page", 1)),
                x=round(px, 1), y=round(py, 1),
                width=float(best.get("width", 28)), height=float(best.get("height", 16)),
                x_pct=_pct(px, page_w), y_pct=_pct(py, page_h),
                direction=corr["dir"] if corr else "COMMON",
                track_ref=t_ref,
                chainage=p_ch,
                confidence=round(float(best.get("confidence", 0.88)), 3),
                source_ref=f"{filename} · P{best.get('page', 1)}",
                verification_status="VERIFIED" if (has_diag or len(pboxes) >= 2 or bool(tmeta)) else NEEDS_VERIFICATION,
                attributes={"mentions": len(pboxes), "has_turnout_geometry": has_diag, "context": str(best.get("text", ""))[:120], **tmeta},
            ))
            point_rows.append({
                "document_id": document_id,
                "page_number": int(best.get("page", 1)),
                "component_id": pid,
                "original_text": str(best.get("text") or "").strip(),
                "normalized_value": f"PT {pid}",
                "track_ref": t_ref,
                "chainage": p_ch,
                "direction": corr["dir"] if corr else "COMMON",
                "point_machine": tmeta.get("point_machine", NOT_FOUND_VALUE),
                "crossing_angle": tmeta.get("crossing_angle", NOT_FOUND_VALUE),
                "status": tmeta.get("status", NOT_FOUND_VALUE),
                "has_turnout_geometry": has_diag,
                "confidence": round(float(best.get("confidence", 0.88)), 3),
                "verification_status": "VERIFIED" if (has_diag or len(pboxes) >= 2 or bool(tmeta)) else NEEDS_VERIFICATION,
            })

        # Add Turnout / Crossover topology edges ONLY where real diagonal vector segments connect corridor y_a -> y_b
        turnout_idx = 0
        for d in turnouts_diag[:45]:
            y_lo, y_hi = min(d["y1"], d["y2"]), max(d["y1"], d["y2"])
            if abs(y_hi - y_lo) < 10.0:
                continue
            c_top = min(corridor_meta, key=lambda c: abs(c["y"] - y_lo)) if corridor_meta else None
            c_bot = min(corridor_meta, key=lambda c: abs(c["y"] - y_hi)) if corridor_meta else None
            if not c_top or not c_bot or c_top["idx"] == c_bot["idx"]:
                continue
            if abs(c_top["y"] - y_lo) > 22.0 or abs(c_bot["y"] - y_hi) > 22.0:
                continue
            turnout_idx += 1
            tn_id = f"TO_{turnout_idx}"
            tx = (d["x1"] + d["x2"]) / 2.0
            ty = (d["y1"] + d["y2"]) / 2.0
            _add_node(RailwayGraphNode(
                id=tn_id,
                component_type="turnout",
                label=f"Turnout {c_top['idx']}↔{c_bot['idx']}",
                normalized_value=f"T{turnout_idx}",
                page=1,
                x=round(tx, 1), y=round(ty, 1), width=22, height=22,
                x_pct=_pct(tx, page_w), y_pct=_pct(ty, page_h),
                track_ref=f"{c_top['label']} <-> {c_bot['label']}",
                confidence=0.91,
                source_ref=f"{filename} · Vector Turnout ({d['angle']}°)",
                verification_status="VERIFIED",
            ))
            edges.append(RailwayGraphEdge(
                id=f"E_TO_{turnout_idx}_A",
                source=c_top["left_id"],
                target=tn_id,
                edge_type="turnout_branch",
                label=f"Turnout Branch ({d['angle']}°)",
                line_color=d.get("color", "black"),
                track_ref=c_top["label"],
                confidence=0.91,
                source_ref=f"{filename} · Vector Diagonal",
                verification_status="VERIFIED",
            ))
            edges.append(RailwayGraphEdge(
                id=f"E_TO_{turnout_idx}_B",
                source=tn_id,
                target=c_bot["right_id"],
                edge_type="crossover" if d["length"] >= 55.0 else "turnout_branch",
                label="Crossover / Turnout Link",
                line_color=d.get("color", "black"),
                track_ref=c_bot["label"],
                confidence=0.90,
                source_ref=f"{filename} · Vector Diagonal",
                verification_status="VERIFIED",
            ))
            if turnout_idx >= 18:
                break

        # 5. Track Circuits, Platforms, Level Crossings, Chainages, Curves -> Nodes + Crossing Edges
        tc_rows: List[Dict[str, Any]] = []
        plat_rows: List[Dict[str, Any]] = []
        for tr in eng_report.tracks:
            bb = tr.position_bbox
            tx = float(bb.x) if bb else page_w * 0.45
            ty = float(bb.y) if bb else page_h * 0.5
            corr, unc = _nearest_corridor(tx, ty)
            if tr.track_layout == "Track Circuit":
                nid = f"TC_{_norm(tr.track_id)}"
                tc_meta = tc_table_meta.get(tr.track_id.upper()) or {}
                tc_trk = tc_meta.get("track_ref") if (tc_meta.get("track_ref") and tc_meta.get("track_ref") != NOT_FOUND_VALUE) else (corr["label"] if corr else NOT_FOUND_VALUE)
                if len(tc_trk) > 36:
                    m_tr = re.search(r"\b((?:UP|DN|DOWN|COMMON)?\s*(?:MAIN|LOOP|GOODS|PASSENGER|STABLING|SIDING)\s*(?:LINE)?(?:\s*(?:NO\.?\s*)?\d+)?)\b", tc_trk, re.I)
                    if m_tr:
                        tc_trk = re.sub(r"\s+", " ", m_tr.group(1)).strip().upper()
                _add_node(RailwayGraphNode(
                    id=nid, component_type="track_circuit", label=tr.track_id,
                    normalized_value=tr.track_id, page=tr.page_number,
                    x=tx, y=ty, width=30, height=16,
                    x_pct=_pct(tx, page_w), y_pct=_pct(ty, page_h),
                    direction=tr.direction, track_ref=tc_trk,
                    chainage=tc_meta.get("start_ch", NOT_FOUND_VALUE),
                    confidence=tr.confidence, source_ref=f"{filename} · P{tr.page_number}",
                    verification_status="VERIFIED",
                ))
                tc_rows.append({
                    "document_id": document_id, "page_number": tr.page_number,
                    "component_id": tr.track_id, "original_text": tr.track_relationships,
                    "normalized_value": tr.track_id, "track_ref": tc_trk,
                    "start_ch": tc_meta.get("start_ch", NOT_FOUND_VALUE),
                    "end_ch": tc_meta.get("end_ch", NOT_FOUND_VALUE),
                    "tc_type": tc_meta.get("tc_type", "Track Circuit"),
                    "confidence": tr.confidence, "verification_status": "VERIFIED",
                })
            elif "Platform" in tr.track_layout or "AREA" in tr.track_id.upper() or "FOB" in tr.track_id.upper():
                nid = f"PLT_{_norm(tr.track_id)[:18]}"
                _add_node(RailwayGraphNode(
                    id=nid, component_type="platform", label=tr.track_id,
                    normalized_value=tr.measurements if tr.measurements != NOT_FOUND_VALUE else tr.track_id,
                    page=tr.page_number, x=tx, y=ty, width=90, height=20,
                    x_pct=_pct(tx, page_w), y_pct=_pct(ty, page_h),
                    track_ref=corr["label"] if corr else tr.track_id,
                    confidence=tr.confidence, source_ref=f"{filename} · P{tr.page_number}",
                    verification_status="VERIFIED",
                ))
                plat_rows.append({
                    "document_id": document_id, "page_number": tr.page_number,
                    "component_id": nid, "original_text": tr.track_relationships,
                    "normalized_value": tr.track_id, "dimensions": tr.measurements,
                    "confidence": tr.confidence, "verification_status": "VERIFIED",
                })

        # Non-connected Crossings (Level Crossings + Perpendicular Bridges/Roads)
        for lc in eng_report.level_crossings:
            bb = lc.position_bbox
            lx = float(bb.x) if bb else page_w * 0.25
            ly = float(bb.y) if bb else page_h * 0.45
            nid = f"LC_{_norm(lc.lc_number)}"
            _add_node(RailwayGraphNode(
                id=nid, component_type="level_crossing", label=f"LC {lc.lc_number} ({lc.classification})",
                normalized_value=lc.lc_number, page=lc.page_number,
                x=lx, y=ly, width=42, height=22,
                x_pct=_pct(lx, page_w), y_pct=_pct(ly, page_h),
                chainage=lc.chainage, confidence=lc.confidence,
                source_ref=f"{filename} · P{lc.page_number}",
                verification_status="VERIFIED" if lc.verification_status == "valid" else NEEDS_VERIFICATION,
                attributes={"class": lc.classification, "km": lc.km_reference, "tvu": lc.tvu_details},
            ))
            # Mark perpendicular road/L-xing strictly as non_connected_crossing (never a rail turnout!)
            corr, _ = _nearest_corridor(lx, ly, max_dy=260.0)
            if corr:
                edges.append(RailwayGraphEdge(
                    id=f"E_XING_{_norm(lc.lc_number)}",
                    source=nid,
                    target=corr["left_id"],
                    edge_type="non_connected_crossing",
                    label=f"Non-connected L-Xing {lc.lc_number}",
                    line_color="dashed",
                    crossing_only=True,
                    uncertain=False,
                    confidence=lc.confidence,
                    source_ref=f"{filename} · Road/Rail Non-Connected Crossing",
                    verification_status="VERIFIED",
                ))

        # Chainage & Curve nodes (capped reasonably for crisp visual graph readability while keeping ALL in 11 tables!)
        chainage_meas = [m for m in eng_report.measurements if m.measurement_type == "Chainage Reference"]
        curve_meas = [m for m in eng_report.measurements if m.measurement_type == "Track Curve Geometry"]

        for ch_m in chainage_meas[:35]:
            bb = ch_m.position_bbox
            cx, cy = (float(bb.x), float(bb.y)) if bb else (page_w * 0.5, page_h * 0.65)
            nid = f"CH_{_norm(ch_m.raw_value)[:18]}"
            _add_node(RailwayGraphNode(
                id=nid, component_type="chainage", label=ch_m.raw_value,
                normalized_value=f"{ch_m.numeric_value} {ch_m.unit}", page=ch_m.page_number,
                x=cx, y=cy, width=55, height=14,
                x_pct=_pct(cx, page_w), y_pct=_pct(cy, page_h),
                chainage=ch_m.raw_value, confidence=ch_m.confidence,
                source_ref=f"{filename} · P{ch_m.page_number}", verification_status="VERIFIED",
            ))

        for cv_m in curve_meas:
            bb = cv_m.position_bbox
            cx, cy = (float(bb.x), float(bb.y)) if bb else (page_w * 0.5, page_h * 0.35)
            nid = f"CRV_{_norm(cv_m.raw_value)[:16]}"
            _add_node(RailwayGraphNode(
                id=nid, component_type="curve", label=cv_m.raw_value,
                normalized_value=f"R={cv_m.numeric_value}m" if cv_m.numeric_value != NOT_FOUND_VALUE else cv_m.raw_value,
                page=cv_m.page_number, x=cx, y=cy, width=60, height=22,
                x_pct=_pct(cx, page_w), y_pct=_pct(cy, page_h),
                confidence=cv_m.confidence, source_ref=f"{filename} · P{cv_m.page_number}",
                verification_status="VERIFIED" if cv_m.numeric_value != NOT_FOUND_VALUE else NEEDS_VERIFICATION,
                attributes={"details": cv_m.context_label},
            ))

        # 6. Build all 11 Categorized Structured Tables (Section 6)
        categorized_tables: Dict[str, List[Dict[str, Any]]] = {
            "station_information": [
                {
                    "document_id": document_id,
                    "page_number": 1,
                    "component_id": f"STN_{ov.station_code}",
                    "original_text": f"{ov.railway_station_name} | {ov.drawing_title}",
                    "normalized_value": ov.railway_station_name,
                    "drawing_number": ov.drawing_number,
                    "division": ov.division,
                    "railway_zone": ov.railway_zone,
                    "approval_status": ov.approval_status,
                    "confidence": ov.overall_confidence or 0.95,
                    "verification_status": "VERIFIED" if ov.railway_station_name != NOT_FOUND_VALUE else NEEDS_VERIFICATION,
                }
            ],
            "track_information": [
                {
                    "document_id": document_id,
                    "page_number": t.page_number,
                    "component_id": t.track_id,
                    "original_text": t.track_relationships,
                    "normalized_value": t.track_id,
                    "direction": t.direction,
                    "layout_type": t.track_layout,
                    "measurements": t.measurements,
                    "confidence": t.confidence,
                    "verification_status": "VERIFIED",
                }
                for t in eng_report.tracks
            ],
            "signal_information": [
                {
                    "document_id": document_id,
                    "page_number": s.page_number,
                    "component_id": s.signal_id,
                    "original_text": s.associated_annotations or s.signal_id,
                    "normalized_value": f"{s.signal_id} ({s.signal_category})",
                    "direction": s.signal_direction,
                    "associated_line": s.associated_line,
                    "chainage": s.associated_chainage,
                    "confidence": s.confidence,
                    "verification_status": "VERIFIED" if s.verification_status == "valid" else NEEDS_VERIFICATION,
                }
                for s in eng_report.signals
            ],
            "route_information": [
                {
                    "document_id": document_id,
                    "page_number": r.page_number,
                    "component_id": r.route_id,
                    "original_text": r.destination_or_overlap,
                    "normalized_value": r.route_id,
                    "source_signal": r.source_signal,
                    "exit_signal": r.exit_signal,
                    "direction": r.section_mapping,
                    "points_conditions": r.points_and_conditions,
                    "track_circuits": r.track_circuits,
                    "overlap": r.overlap,
                    "confidence": r.confidence,
                    "verification_status": "VERIFIED" if r.verification_status == "valid" else NEEDS_VERIFICATION,
                }
                for r in eng_report.routes
            ],
            "point_information": point_rows,
            "track_circuit_information": tc_rows,
            "chainage_information": [
                {
                    "document_id": document_id,
                    "page_number": m.page_number,
                    "component_id": f"CH_{_norm(m.raw_value)[:14]}",
                    "original_text": m.raw_value,
                    "normalized_value": f"{m.numeric_value} {m.unit}",
                    "context": m.context_label,
                    "confidence": m.confidence,
                    "verification_status": "VERIFIED",
                }
                for m in chainage_meas
            ],
            "curve_information": [
                {
                    "document_id": document_id,
                    "page_number": m.page_number,
                    "component_id": m.raw_value,
                    "original_text": m.context_label,
                    "normalized_value": f"R={m.numeric_value} m" if m.numeric_value != NOT_FOUND_VALUE else m.raw_value,
                    "confidence": m.confidence,
                    "verification_status": "VERIFIED" if m.numeric_value != NOT_FOUND_VALUE else NEEDS_VERIFICATION,
                }
                for m in curve_meas
            ],
            "platform_information": plat_rows,
            "level_crossing_information": [
                {
                    "document_id": document_id,
                    "page_number": lc.page_number,
                    "component_id": lc.lc_number,
                    "original_text": lc.associated_annotations,
                    "normalized_value": f"{lc.lc_number} ({lc.classification})",
                    "chainage": lc.chainage,
                    "km_reference": lc.km_reference,
                    "tvu": lc.tvu_details,
                    "confidence": lc.confidence,
                    "verification_status": "VERIFIED" if lc.verification_status == "valid" else NEEDS_VERIFICATION,
                }
                for lc in eng_report.level_crossings
            ],
            "interlocking_information": [
                {
                    "document_id": document_id,
                    "page_number": c.page_number,
                    "component_id": f"{c.direction}_L{c.line_no}",
                    "original_text": c.raw_row_text,
                    "normalized_value": ", ".join(f"{k}:{v}" for k, v in c.signal_columns.items() if v),
                    "chart_name": c.chart_name,
                    "direction": c.direction,
                    "confidence": c.confidence,
                    "verification_status": "VERIFIED" if c.verification_status == "valid" else NEEDS_VERIFICATION,
                }
                for c in eng_report.aspect_charts
            ] + [
                {
                    "document_id": document_id,
                    "page_number": ap.page_number,
                    "component_id": ap.designation,
                    "original_text": ap.digital_signature_text,
                    "normalized_value": f"{ap.name} ({ap.signature_date})",
                    "chart_name": "Approval / Digital Signature",
                    "direction": "SIGNATORY",
                    "confidence": ap.confidence,
                    "verification_status": "VERIFIED" if ap.verification_status == "valid" else NEEDS_VERIFICATION,
                }
                for ap in eng_report.approvals
            ],
        }

        uncertain_n = sum(1 for n in nodes if n.verification_status == NEEDS_VERIFICATION)
        uncertain_e = sum(1 for e in edges if e.uncertain or e.verification_status == NEEDS_VERIFICATION)
        node_confs = [n.confidence for n in nodes if n.confidence > 0]
        avg_conf = round(sum(node_confs) / len(node_confs), 3) if node_confs else eng_report.overall_confidence

        val_summary = {
            "total_nodes": len(nodes),
            "total_edges": len(edges),
            "track_corridors": len(corridor_meta),
            "turnouts_detected": turnout_idx,
            "non_connected_crossings": sum(1 for e in edges if e.crossing_only),
            "uncertain_nodes": uncertain_n,
            "uncertain_edges": uncertain_e,
            "signals": len(eng_report.signals),
            "routes": len(eng_report.routes),
            "points": len(point_rows),
            "track_circuits": len(tc_rows),
            "chainages": len(chainage_meas),
            "curves": len(curve_meas),
            "platforms": len(plat_rows),
            "level_crossings": len(eng_report.level_crossings),
            "aspect_chart_rows": len(eng_report.aspect_charts),
            "approvals": len(eng_report.approvals),
            "overall_confidence": avg_conf,
        }

        return RailwayGraphExtractionResult(
            document_id=document_id,
            filename=filename,
            drawing_category=eng_report.document_type,
            drawing_title=ov.drawing_title,
            drawing_number=ov.drawing_number,
            station_name=ov.railway_station_name,
            station_code=ov.station_code,
            page_count=int(ov.page_count or 1),
            page_width_pt=round(page_w, 2),
            page_height_pt=round(page_h, 2),
            safety_notice=SAFETY_DISCLAIMER,
            nodes=nodes,
            edges=edges,
            categorized_tables=categorized_tables,
            aspect_charts=[c.model_dump() for c in eng_report.aspect_charts],
            validation_summary=val_summary,
            overall_confidence=avg_conf,
            uncertain_count=uncertain_n + uncertain_e,
        )

    @staticmethod
    def compare_graphs(
        graph_a: Dict[str, Any],
        graph_b: Dict[str, Any],
    ) -> Dict[str, Any]:
        """
        Compares two extracted railway graphs (e.g. Station Remodeling Plan vs EI SIP Approved Plan),
        identifying shared entities and document-unique differences strictly from extracted data.
        """
        def _extract_sets(g: Dict[str, Any]) -> Dict[str, set]:
            t = g.get("categorized_tables") or {}
            return {
                "signals": {r["component_id"].upper() for r in t.get("signal_information", []) if r.get("component_id")},
                "level_crossings": {r["component_id"].upper() for r in t.get("level_crossing_information", []) if r.get("component_id")},
                "points": {r["component_id"].upper() for r in t.get("point_information", []) if r.get("component_id")},
                "track_circuits": {r["component_id"].upper() for r in t.get("track_circuit_information", []) if r.get("component_id")},
                "chainages": {r["normalized_value"].upper() for r in t.get("chainage_information", []) if r.get("normalized_value")},
                "curves": {r["component_id"].upper() for r in t.get("curve_information", []) if r.get("component_id")},
                "platforms": {r["normalized_value"].upper() for r in t.get("platform_information", []) if r.get("normalized_value")},
                "routes": {r["component_id"].upper() for r in t.get("route_information", []) if r.get("component_id")},
                "tracks": {r["component_id"].upper() for r in t.get("track_information", []) if r.get("component_id") and not str(r.get("component_id")).startswith("CAD_VECTOR")},
            }

        sets_a = _extract_sets(graph_a)
        sets_b = _extract_sets(graph_b)

        categories = sorted(sets_a.keys())
        comparison: Dict[str, Any] = {}
        total_shared = 0
        for cat in categories:
            sa, sb = sets_a[cat], sets_b[cat]
            shared = sorted(sa & sb)
            only_a = sorted(sa - sb)
            only_b = sorted(sb - sa)
            total_shared += len(shared)
            comparison[cat] = {
                "shared_count": len(shared),
                "shared": shared[:40],
                "only_in_doc_a_count": len(only_a),
                "only_in_doc_a": only_a[:30],
                "only_in_doc_b_count": len(only_b),
                "only_in_doc_b": only_b[:30],
            }

        return {
            "doc_a": {
                "document_id": graph_a.get("document_id"),
                "filename": graph_a.get("filename"),
                "drawing_number": graph_a.get("drawing_number"),
                "station_name": graph_a.get("station_name"),
            },
            "doc_b": {
                "document_id": graph_b.get("document_id"),
                "filename": graph_b.get("filename"),
                "drawing_number": graph_b.get("drawing_number"),
                "station_name": graph_b.get("station_name"),
            },
            "total_shared_components": total_shared,
            "categories": comparison,
        }

    @staticmethod
    def to_railway_excel_records(
        graph: RailwayGraphExtractionResult,
        eng_report: EngineeringDrawingReport,
        doc_name: str = "",
    ) -> List[Dict[str, Any]]:
        """
        Combines Section 9's 10 canonical Railway Graph worksheets:
          1. Station Information
          2. Track Details
          3. Signal Details
          4. Route Details
          5. Point Details
          6. Chainage Details
          7. Curve Details
          8. Platform Details
          9. Track Circuits
         10. Extraction Confidence
        plus Level Crossing Information, Signal Aspect Control Chart, and Approval Information
        so neither SIP engineering detail nor Railway Graph topology is ever lost.
        """
        recs: List[Dict[str, Any]] = []
        ov = eng_report.overview
        ct = graph.categorized_tables

        def _push(ws_name: str, sheet_kind: str, category: str, field: str, value: str, row_dict: Dict[str, Any], conf: float = 0.95, status: str = "valid", page: int = 1):
            sr = {"_worksheet": ws_name[:31], "_sheet_kind": sheet_kind, **row_dict}
            recs.append({
                "category": category,
                "field_name": field,
                "value": value,
                "unit": None,
                "confidence": float(conf or 0.0),
                "page_number": int(page or 1),
                "source_type": "railway_graph",
                "validation_status": status,
                "structured_row": sr,
            })

        # 1. Station Information
        for k, v in [
            ("Station Name", ov.railway_station_name),
            ("Station Code", ov.station_code),
            ("Railway Zone", ov.railway_zone),
            ("Division", ov.division),
            ("Drawing Title", ov.drawing_title),
            ("Drawing Number", ov.drawing_number),
            ("Revision Number", ov.revision_number),
            ("Project / Scope", ov.project_name),
            ("Department", ov.department),
            ("Approval Status", ov.approval_status),
            ("Latest Signature Date", ov.date),
            ("Scale / Location", ov.location_info),
            ("Page Dimensions", ov.page_dimensions),
        ]:
            _push(
                "Station Information", "railway_station", "Station Information", k, v,
                {"Field": k, "Extracted Value": v, "Document ID": graph.document_id, "Source Document": doc_name, "Page": 1, "Verification Status": "VERIFIED" if v != NOT_FOUND_VALUE else NEEDS_VERIFICATION},
                conf=ov.overall_confidence or 0.95,
                status="valid" if v != NOT_FOUND_VALUE else "needs_review",
            )

        # 2. Track Details
        for r in ct.get("track_information", []):
            _push(
                "Track Details", "railway_tracks", "Track Details", r["component_id"], r["original_text"],
                {"Track ID": r["component_id"], "Direction": r.get("direction", ""), "Layout Type": r.get("layout_type", ""), "Details": r["original_text"], "Measurements / CSL": r.get("measurements", ""), "Page": r["page_number"], "Confidence": r["confidence"], "Verification Status": r["verification_status"]},
                conf=r["confidence"], page=r["page_number"],
            )

        # 3. Signal Details
        for r in ct.get("signal_information", []):
            st_ok = r["verification_status"] == "VERIFIED"
            _push(
                "Signal Details", "railway_signals", "Signal Details", f"Signal {r['component_id']}", r["normalized_value"],
                {"Signal ID": r["component_id"], "Normalized": r["normalized_value"], "Direction": r.get("direction", ""), "Associated Line": r.get("associated_line", ""), "Chainage": r.get("chainage", ""), "Page": r["page_number"], "Confidence": r["confidence"], "Verification Status": r["verification_status"]},
                conf=r["confidence"], status="valid" if st_ok else "needs_review", page=r["page_number"],
            )

        # 4. Route Details
        for r in ct.get("route_information", []):
            _push(
                "Route Details", "railway_routes", "Route Details", f"Route {r['component_id']}", r["original_text"],
                {"Route ID": r["component_id"], "Source Signal": r.get("source_signal", ""), "Direction": r.get("direction", ""), "Overlap / Route Description": r["original_text"], "Point Conditions": r.get("points_conditions", ""), "Page": r["page_number"], "Confidence": r["confidence"], "Verification Status": r["verification_status"]},
                conf=r["confidence"], page=r["page_number"],
            )

        # 5. Point Details
        pt_rows = ct.get("point_information", [])
        if not pt_rows:
            _push("Point Details", "railway_points", "Point Details", "Point Summary", "None Detected",
                  {"Point ID": "NONE DETECTED", "Track Reference": NOT_FOUND_VALUE, "Turnout Geometry": False, "Original Text": NOT_FOUND_VALUE, "Page": 1, "Confidence": 0.0, "Verification Status": NEEDS_VERIFICATION}, conf=0.0, status="needs_review")
        for r in pt_rows:
            _push(
                "Point Details", "railway_points", "Point Details", f"Point {r['component_id']}", r["normalized_value"],
                {"Point ID": r["component_id"], "Normalized": r["normalized_value"], "Track Reference": r.get("track_ref", ""), "Turnout Geometry": r.get("has_turnout_geometry", False), "Original Text": r["original_text"], "Page": r["page_number"], "Confidence": r["confidence"], "Verification Status": r["verification_status"]},
                conf=r["confidence"], status="valid" if r["verification_status"] == "VERIFIED" else "needs_review", page=r["page_number"],
            )

        # 6. Chainage Details
        for r in ct.get("chainage_information", []):
            _push(
                "Chainage Details", "railway_chainages", "Chainage Details", r["normalized_value"], r["original_text"],
                {"Chainage ID": r["component_id"], "Original Text": r["original_text"], "Normalized Value": r["normalized_value"], "Drawing Context": r.get("context", ""), "Page": r["page_number"], "Confidence": r["confidence"], "Verification Status": r["verification_status"]},
                conf=r["confidence"], page=r["page_number"],
            )

        # 7. Curve Details
        crv_rows = ct.get("curve_information", [])
        if not crv_rows:
            _push("Curve Details", "railway_curves", "Curve Details", "Curve Summary", "Not Present in Plan",
                  {"Curve ID": "N/A", "Radius / Normalized": "Not Present in Plan", "Original Spec": NOT_FOUND_VALUE, "Page": 1, "Confidence": 1.0, "Verification Status": "VERIFIED"}, conf=1.0)
        for r in crv_rows:
            _push(
                "Curve Details", "railway_curves", "Curve Details", r["component_id"], r["normalized_value"],
                {"Curve ID": r["component_id"], "Radius / Normalized": r["normalized_value"], "Original Spec": r["original_text"], "Page": r["page_number"], "Confidence": r["confidence"], "Verification Status": r["verification_status"]},
                conf=r["confidence"], page=r["page_number"],
            )

        # 8. Platform Details
        plt_rows = ct.get("platform_information", [])
        if not plt_rows:
            _push("Platform Details", "railway_platforms", "Platform Details", "Platform Summary", "None Detected",
                  {"Platform ID": "NONE", "Normalized Name": NOT_FOUND_VALUE, "Dimensions": NOT_FOUND_VALUE, "Page": 1, "Confidence": 0.0, "Verification Status": NEEDS_VERIFICATION}, conf=0.0, status="needs_review")
        for r in plt_rows:
            _push(
                "Platform Details", "railway_platforms", "Platform Details", r["normalized_value"], r.get("dimensions", ""),
                {"Platform ID": r["component_id"], "Normalized Name": r["normalized_value"], "Dimensions": r.get("dimensions", ""), "Original Text": r["original_text"], "Page": r["page_number"], "Confidence": r["confidence"], "Verification Status": r["verification_status"]},
                conf=r["confidence"], page=r["page_number"],
            )

        # 9. Track Circuits
        tc_list = ct.get("track_circuit_information", [])
        if not tc_list:
            _push("Track Circuits", "railway_tc", "Track Circuits", "Track Circuit Summary", "None Labeled in Plan",
                  {"Track Circuit ID": "NONE LABELED", "Track Reference": NOT_FOUND_VALUE, "Original Text": NOT_FOUND_VALUE, "Page": 1, "Confidence": 0.0, "Verification Status": NEEDS_VERIFICATION}, conf=0.0, status="needs_review")
        for r in tc_list:
            _push(
                "Track Circuits", "railway_tc", "Track Circuits", r["component_id"], r.get("track_ref", ""),
                {"Track Circuit ID": r["component_id"], "Track Reference": r.get("track_ref", ""), "Original Text": r["original_text"], "Page": r["page_number"], "Confidence": r["confidence"], "Verification Status": r["verification_status"]},
                conf=r["confidence"], page=r["page_number"],
            )

        # 10. Extraction Confidence (+ Verification Summary)
        for k, val in graph.validation_summary.items():
            _push(
                "Extraction Confidence", "railway_confidence", "Extraction Confidence", k, str(val),
                {"Metric": k.replace("_", " ").title(), "Value": str(val), "Document ID": graph.document_id, "Overall Confidence": graph.overall_confidence, "Safety Notice": "Requires Human Verification"},
                conf=graph.overall_confidence,
            )
        for vr in eng_report.verification_items:
            _push(
                "Extraction Confidence", "railway_confidence", "Extraction Confidence", f"{vr.section} :: {vr.item_key}", vr.status,
                {"Metric": f"{vr.section} - {vr.item_key}", "Value": vr.status, "Document ID": graph.document_id, "Overall Confidence": vr.confidence, "Safety Notice": vr.reason},
                conf=vr.confidence, status="valid" if vr.status == "VERIFIED" else "needs_review", page=vr.page_number,
            )

        # Preserve specialized SIP sheets too (Level Crossings, Signal Aspect Control Chart, Approval Information)
        for lc in eng_report.level_crossings:
            lc_ann = str(lc.associated_annotations or "")
            if re.search(r"\bNON[-\s]*INTER[-\s]*LOCKED\b", lc_ann, re.I):
                lc_il_status = "NON-INTERLOCKED"
            elif re.search(r"\bINTER[-\s]*LOCKED\b", lc_ann, re.I):
                lc_il_status = "INTERLOCKED"
            else:
                lc_il_status = NOT_FOUND_VALUE
            has_conflict = "CONFLICT:" in lc_ann.upper()
            lc_ver_status = "needs_review" if (has_conflict or lc.verification_status != "valid") else "valid"
            lc_ver_label = NEEDS_VERIFICATION if lc_ver_status != "valid" else "VERIFIED"
            _push(
                "Level Crossing Information", "engineering_level_crossings", "Level Crossing Information", f"LC {lc.lc_number}", f"{lc.classification} {lc.chainage}",
                {
                    "LC Number": lc.lc_number,
                    "Classification": lc.classification,
                    "Manning": lc.manning_status,
                    "Interlocking Status": lc_il_status,
                    "Chainage": lc.chainage,
                    "KM Ref": lc.km_reference,
                    "OHE Mast": lc.ohe_mast_ref,
                    "TVU Details": lc.tvu_details,
                    "Remarks / Conflict": lc_ann or NOT_FOUND_VALUE,
                    "Verification Status": lc_ver_label,
                },
                conf=lc.confidence, status=lc_ver_status, page=lc.page_number,
            )
        for ch in eng_report.aspect_charts:
            row_d: Dict[str, Any] = {"Chart Name": ch.chart_name, "Direction": ch.direction, "Line No.": ch.line_no}
            for sc, sv in ch.signal_columns.items():
                row_d[sc] = sv if sv else "-"
            row_d["Confidence"] = round(ch.confidence, 2)
            _push("Signal Aspect Control Chart", "engineering_aspect_chart", "Signal Aspect Control Chart", f"{ch.direction} Line {ch.line_no}", ch.raw_row_text, row_d, conf=ch.confidence, page=ch.page_number)
        for ap in eng_report.approvals:
            _push(
                "Approval Information", "engineering_approvals", "Approval Information", ap.designation, f"{ap.name} ({ap.signature_date})",
                {"Designation": ap.designation, "Signatory Name": ap.name, "Digital Signature Text": ap.digital_signature_text, "Signature Date": ap.signature_date, "Verification Status": "VERIFIED" if ap.verification_status == "valid" else NEEDS_VERIFICATION},
                conf=ap.confidence, page=ap.page_number,
            )

        return recs
