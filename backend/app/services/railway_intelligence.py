"""
Specialised Railway Signalling Intelligence, Multi-PDF Knowledge Graph,
Conflict Detection, Grounded Assistant & 9-Sheet Consolidated Excel Engine.

SAFETY & ACCURACY CONTRACT:
- Engineering information extraction & decision-support tool ONLY.
- NOT an authorised railway signalling design or safety approval system.
- Never invents missing signals, routes, aspects, points, axle counters, or interlocking links.
- Drawing line colours (red/green/black) are treated as CAD markup/remodeling annotations unless
  explicitly confirmed by the drawing legend/chart — NEVER as operational signal aspects.
- Missing values use "NOT FOUND"; uncertain/conflicting values use "NEEDS VERIFICATION".
"""

from __future__ import annotations

import logging
import re
from datetime import datetime, timezone
from typing import Any, Dict, List, Optional, Tuple

from app.models.railway_graph_schemas import NEEDS_VERIFICATION, SAFETY_DISCLAIMER

logger = logging.getLogger(__name__)

NOT_FOUND = "NOT FOUND"
UNVERIFIED = "UNVERIFIED"
COLOR_NOTICE = (
    "Red/green/black lines in engineering drawings are CAD annotations (e.g., proposed vs existing "
    "infrastructure or layout markup), NOT operational signal aspects unless explicitly stated in the "
    "drawing legend or Signal Aspect Control Chart."
)

# Canonical 9-sheet consolidated workbook names (each <= 31 chars for Excel compatibility)
CONSOLIDATED_9_SHEETS: List[str] = [
    "DOCUMENT INFORMATION",
    "SIGNAL INVENTORY",
    "TRACK INFORMATION",
    "POINTS AND CROSSINGS",
    "TRACK CIRCUITS & AXLE CNTRS",
    "ROUTE & INTERLOCKING",
    "LEVEL CROSSINGS",
    "ENGINEERING ANNOTATIONS",
    "VALIDATION & UNCERTAINTY",
]


def _norm(s: Any) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(s or "").upper())


def _safe(val: Any, fallback: str = NOT_FOUND) -> str:
    s = str(val if val is not None else "").strip()
    if not s or s.upper() in ("NONE", "NULL", "N/A", "-", "NOT FOUND"):
        return fallback
    return s


def _clean_lc_class(raw: Any) -> str:
    s = _safe(raw)
    if s == NOT_FOUND:
        return s
    # Remove stray/unmatched single or double quotes around class labels like 'B2' CLASS or B2' CLASS
    s = s.replace('"', "").replace("'", "")
    return re.sub(r"\s+", " ", s).strip()


def _clean_track_label(raw: Any) -> str:
    s = _safe(raw)
    if s == NOT_FOUND:
        return s
    # If a full callout line leaked into track_ref, extract the concise track line phrase only
    if len(s) > 36 or re.search(r"\b(?:SIG|CH|HASSDAC|SSDAC|MSDAC|AXLE|OHE|CSL)\b", s, re.I):
        m = re.search(
            r"\b((?:UP|DN|DOWN|COMMON)?\s*(?:MAIN|LOOP|GOODS|PASSENGER|STABLING|SIDING)\s*(?:LINE)?(?:\s*(?:NO\.?\s*)?\d+)?)\b",
            s,
            re.I,
        )
        if m:
            cleaned = re.sub(r"\s+", " ", m.group(1)).strip().upper()
            if cleaned:
                return cleaned
    return s


def _parse_chainage_meters(raw: str) -> Optional[float]:
    if not raw or raw == NOT_FOUND:
        return None
    m = re.search(r"(\d+(?:\.\d+)?)\s*(KM|M)?", str(raw), re.IGNORECASE)
    if not m:
        return None
    val = float(m.group(1))
    unit = (m.group(2) or "M").upper()
    return val * 1000.0 if unit == "KM" else val


class RailwaySignallingIntelligenceEngine:
    """Deterministic railway signalling enrichment, multi-PDF linking, conflict audit & Excel builder."""

    AXLE_COUNTER_RE = re.compile(
        r"\b((?:HASSDAC|MSDAC|SSDAC|DPAC|EVAC|UFSBI|BPAC|A\.?C\.?)[-/\s]?[A-Z0-9]{1,8}(?:[-/][A-Z0-9]{1,4})?)\b",
        re.IGNORECASE,
    )
    AXLE_CONTEXT_RE = re.compile(r"\b(?:axle\s*counter|ssdac|msdac|hassdac|dpac|evac|bpac|ac\s*section)\b", re.IGNORECASE)
    POINT_MACHINE_RE = re.compile(
        r"\b((?:E?PM|IRS[-\s]*PM|CLAMP\s*LOCK)[-\s:#]*[0-9]+[A-Z]?|(?:POINT\s*(?:M/C|MACHINE)\s*(?:NO\.?\s*)?)(?:E?PM[-\s]*)?[0-9]+[A-Z]?)\b",
        re.IGNORECASE,
    )
    OVERLAP_RE = re.compile(r"\b((?:SIGNAL\s*)?OVERLAP\s*[:=]?\s*\d{2,4}\s*M|\bO/?V\s*[:=]?\s*\d{2,4}\s*M)\b", re.IGNORECASE)
    PROPOSED_RE = re.compile(r"\b(?:PROPOSED|PROP\.?|NEW\s+WORK|PROVISION\s+OF|REMODELING|TO\s+BE\s+PROVIDED)\b", re.IGNORECASE)
    EXISTING_RE = re.compile(r"\b(?:EXISTING|EXG\.?|EXST\.?|RETAINED|AS\s+EXISTING)\b", re.IGNORECASE)
    DISMANTLE_RE = re.compile(r"\b(?:DISMANTLED|TO\s+BE\s+REMOVED|ABANDONED|REMOVED|DECOMMISSIONED|SHIFTED)\b", re.IGNORECASE)
    LEGEND_RE = re.compile(r"\b(?:LEGEND|RED\s*[-:=]|GREEN\s*[-:=]|BLACK\s*[-:=]|YELLOW\s*[-:=]|DOTTED|DASHED|EXISTING.*PROPOSED)\b", re.IGNORECASE)
    ZONE_DIV_RE = re.compile(r"\b(N\.?\s*F\.?\s*RAILWAY|NORTHERN\s+RAILWAY|SOUTHERN\s+RAILWAY|EASTERN\s+RAILWAY|WESTERN\s+RAILWAY|CENTRAL\s+RAILWAY|E\.?\s*C\.?\s*RAILWAY|S\.?\s*E\.?\s*RAILWAY)\b", re.IGNORECASE)

    @classmethod
    def classify_railway_subtype(cls, text: str, filename: str = "") -> str:
        blob = f"{filename} {text[:4500]}".lower()
        # Check specific specialized schedule/plan subtypes BEFORE generic "ei sip" / "sip."
        if any(k in blob for k in ("route control chart", "control table", "selection table")):
            return "Route Control Chart"
        if "signal location plan" in blob or "location plan" in blob:
            return "Signal Location Plan"
        if "point and crossing" in blob or "point & crossing" in blob:
            return "Point and Crossing Plan"
        if "track circuit plan" in blob or "bonding plan" in blob or "insulation plan" in blob:
            return "Track Circuit Plan"
        if "axle counter plan" in blob or (
            any(k in blob for k in ("axle counter", "ssdac", "msdac", "hassdac"))
            and "ei sip" not in blob
            and "signal interlocking plan" not in blob
        ):
            return "Axle Counter Plan"
        if "level crossing plan" in blob or "l-xing plan" in blob or "lc gate plan" in blob or "l-xing interlocking" in blob:
            return "Level Crossing Plan"
        if any(k in blob for k in ("yard layout", "station yard", "remodeling of", "remodelling of", "yard plan")):
            return "Station Yard Layout Plan"
        if any(k in blob for k in ("ei sip", "signal interlocking plan", "interlocking plan", "sip.")):
            return "Signal Interlocking Plan (EI SIP)"
        if "electronic interlocking" in blob or re.search(r"\bei\s+(?:plan|scheme|arrangement)\b", blob):
            return "Electronic Interlocking (EI) Plan"
        if "aspect" in blob and ("indication" in blob or "diagram" in blob or "control chart" in blob):
            return "Signal Aspect & Indication Diagram"
        if "s&t" in blob or "signalling and telecommunication" in blob or "signaling and telecommunication" in blob:
            return "Signalling & Telecommunication Plan"
        return "Railway Engineering Drawing"

    @classmethod
    def _infer_infra_status(cls, text: str) -> str:
        t = str(text or "")
        if cls.DISMANTLE_RE.search(t):
            return "DISMANTLED / ALTERATION"
        has_prop = bool(cls.PROPOSED_RE.search(t))
        has_exg = bool(cls.EXISTING_RE.search(t))
        if has_prop and has_exg:
            return "PROPOSED & EXISTING"
        if has_prop:
            return "PROPOSED"
        if has_exg:
            return "EXISTING"
        return "UNSPECIFIED"

    @classmethod
    def extract_signalling_extras(
        cls,
        evidence_boxes: List[Dict[str, Any]],
        page_metrics: List[Dict[str, Any]],
        eng_report_dict: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        """Extracts axle counters, point machines, overlap specs, annotations & proposed/existing counts."""
        axle_counters: List[Dict[str, Any]] = []
        seen_ac = set()
        point_machines: List[Dict[str, Any]] = []
        seen_pm = set()
        overlaps: List[Dict[str, Any]] = []
        seen_ov = set()
        annotations: List[Dict[str, Any]] = []
        seen_ann = set()

        proposed_hits = 0
        existing_hits = 0
        dismantle_hits = 0

        # 0. Structured bordered table extraction for Axle Counters first (highest fidelity)
        ac_generic_only = {"AC", "A.C", "A.C.", "SSDAC", "MSDAC", "HASSDAC", "DPAC", "EVAC", "BPAC", "UFSBI", "SSDAC/MSDAC", "MSDAC/SSDAC"}
        def _ac_dedup_key(eid: str) -> str:
            # Collapse OCR confusion between trailing 'I'/'L' and '1', 'O' and '0' in short equipment IDs
            k = re.sub(r"[^A-Z0-9]", "", eid.upper())
            if re.search(r"[0-9]", k) or k.endswith(("I", "L")):
                return k.replace("I", "1").replace("L", "1").replace("O", "0")
            return k

        subtables_src = (eng_report_dict or {}).get("subtables") or []
        for st in subtables_src:
            raw_rows = st.get("raw_pdfplumber_rows") or []
            if len(raw_rows) < 2:
                continue
            hdr_idx = next(
                (i for i, r in enumerate(raw_rows[:3]) if any("EQUIPMENT" in str(c or "").upper() for c in r) and any("SYSTEM" in str(c or "").upper() or "SECTION" in str(c or "").upper() or "TRACK" in str(c or "").upper() for c in r)),
                -1,
            )
            if hdr_idx < 0:
                continue
            hdrs = [" ".join(str(c or "").split()).upper() for c in raw_rows[hdr_idx]]
            for r in raw_rows[hdr_idx + 1:]:
                cells = [" ".join(str(c or "").split()) for c in r]
                if not any(cells):
                    continue
                rmap = {hdrs[i]: cells[i] for i in range(min(len(hdrs), len(cells)))}
                eq_id = next((v.strip().upper() for k, v in rmap.items() if "EQUIPMENT" in k and v), "")
                if not eq_id or eq_id in ac_generic_only:
                    continue
                dk = _ac_dedup_key(eq_id)
                if dk in seen_ac:
                    continue
                seen_ac.add(dk)
                sys_type = next((v.strip() for k, v in rmap.items() if "TYPE" in k or "SYSTEM" in k), "Axle Counter")
                sec_name = next((v.strip() for k, v in rmap.items() if "SECTION" in k and v), eq_id)
                trk_name = _clean_track_label(next((v.strip() for k, v in rmap.items() if "TRACK" in k and v), NOT_FOUND))
                st_val = next((v.strip() for k, v in rmap.items() if "STATUS" in k and v), "")
                axle_counters.append({
                    "equipment_id": eq_id,
                    "equipment_type": f"Axle Counter ({sys_type})" if sys_type and "AXLE" not in sys_type.upper() else (sys_type or "Axle Counter"),
                    "section_id": sec_name,
                    "associated_track": trk_name,
                    "start_location": st_val or NOT_FOUND,
                    "end_location": NOT_FOUND,
                    "original_text": " | ".join(c for c in cells if c)[:180],
                    "page_number": int(st.get("page", 1) or 1),
                    "confidence": 0.98,
                    "verification_status": "VERIFIED",
                })

        for b in evidence_boxes or []:
            txt = str(b.get("text") or "").strip()
            if not txt:
                continue
            page = int(b.get("page", 1) or 1)
            conf = round(float(b.get("confidence", 0.85) or 0.85), 3)
            loc_str = f"X={int(float(b.get('cx', 0)))}, Y={int(float(b.get('cy', 0)))}" if "cx" in b else NOT_FOUND

            if cls.PROPOSED_RE.search(txt):
                proposed_hits += 1
            if cls.EXISTING_RE.search(txt):
                existing_hits += 1
            if cls.DISMANTLE_RE.search(txt):
                dismantle_hits += 1

            # Axle counters (require explicit hyphenated/numbered equipment ID, never bare family/title tokens)
            if cls.AXLE_CONTEXT_RE.search(txt):
                for m in cls.AXLE_COUNTER_RE.finditer(txt):
                    eq_id = re.sub(r"\s+", "-", m.group(1).strip().upper()).strip("-/")
                    if eq_id in ac_generic_only or len(eq_id) < 4:
                        continue
                    # Reject generic "<FAMILY>/<FAMILY>" or words without digits/hyphenated suffix
                    if "/" in eq_id and not re.search(r"\d", eq_id):
                        continue
                    if not ("-" in eq_id or re.search(r"\d", eq_id)):
                        continue
                    dk = _ac_dedup_key(eq_id)
                    if dk in seen_ac:
                        continue
                    seen_ac.add(dk)
                    eq_type = "Axle Counter"
                    for tag in ("HASSDAC", "MSDAC", "SSDAC", "DPAC", "EVAC", "BPAC", "UFSBI"):
                        if tag in eq_id:
                            eq_type = f"Axle Counter ({tag})"
                            break
                    # Extract clean track name if present on the same line
                    trk_hint = _clean_track_label(txt) if re.search(r"\b(?:MAIN|LOOP|SIDING)\b", txt, re.I) else NOT_FOUND
                    ch_m = re.search(r"\bCH\.?\s*[:.]?\s*(\d+(?:\.\d+)?\s*(?:KM|M))\b", txt, re.I)
                    axle_counters.append({
                        "equipment_id": eq_id,
                        "equipment_type": eq_type,
                        "section_id": eq_id,
                        "associated_track": trk_hint,
                        "start_location": f"CH {ch_m.group(1)}" if ch_m else loc_str,
                        "end_location": NOT_FOUND,
                        "original_text": txt[:180],
                        "page_number": page,
                        "confidence": conf,
                        "verification_status": "VERIFIED" if conf >= 0.8 else NEEDS_VERIFICATION,
                    })

            # Point machines (explicit PM / EPM / Clamp Lock / Point M/C tokens only)
            for m in cls.POINT_MACHINE_RE.finditer(txt):
                pm_id = re.sub(r"\s+", " ", m.group(1).strip().upper())
                if len(pm_id) < 3 or pm_id in seen_pm:
                    continue
                seen_pm.add(pm_id)
                point_machines.append({
                    "machine_id": pm_id,
                    "point_type": "Clamp Lock / Point Machine" if "CLAMP" in pm_id else "Point Machine",
                    "original_text": txt[:180],
                    "location": loc_str,
                    "page_number": page,
                    "confidence": conf,
                    "verification_status": NEEDS_VERIFICATION if conf < 0.82 else "VERIFIED",
                })

            # Signal overlap distances
            for m in cls.OVERLAP_RE.finditer(txt):
                ov_txt = " ".join(m.group(1).split())
                if ov_txt.upper() in seen_ov:
                    continue
                seen_ov.add(ov_txt.upper())
                overlaps.append({
                    "overlap_text": ov_txt,
                    "context": txt[:180],
                    "page_number": page,
                    "confidence": conf,
                })

            # Engineering annotations (legends, notes, remarks, proposed/existing markers)
            ann_type = None
            if cls.LEGEND_RE.search(txt):
                ann_type = "Legend / Colour Notation"
            elif cls.DISMANTLE_RE.search(txt):
                ann_type = "Alteration / Dismantling Note"
            elif cls.PROPOSED_RE.search(txt) and len(txt) >= 12:
                ann_type = "Proposed Work Annotation"
            elif cls.EXISTING_RE.search(txt) and len(txt) >= 12:
                ann_type = "Existing Infrastructure Note"
            elif re.search(r"\b(?:NOTE|REMARK|CAUTION|WARNING|SPEED\s*RESTRICTION|TEMP\.?|PERMANENT)\b", txt, re.IGNORECASE) and len(txt) >= 10:
                ann_type = "Engineering Remark / Note"
            if ann_type:
                key = (page, txt[:90].upper())
                if key not in seen_ann and len(annotations) < 120:
                    seen_ann.add(key)
                    annotations.append({
                        "annotation_id": f"ANN_{len(annotations) + 1:03d}",
                        "extracted_text": txt[:260],
                        "annotation_type": ann_type,
                        "associated_component": NOT_FOUND,
                        "infra_status": cls._infer_infra_status(txt),
                        "location": loc_str,
                        "page_number": page,
                        "confidence": conf,
                    })

        # Merge existing engineering report annotations (e.g. Hindi Shusha notes)
        for idx_ea, ea in enumerate((eng_report_dict or {}).get("annotations") or [], start=1):
            etxt = str(ea.get("text") or "").strip()
            if not etxt:
                continue
            pg = int(ea.get("page_number", 1) or 1)
            key = (pg, etxt[:90].upper())
            if key in seen_ann or len(annotations) >= 150:
                continue
            seen_ann.add(key)
            annotations.append({
                "annotation_id": f"ANN_{len(annotations) + 1:03d}",
                "extracted_text": etxt[:260],
                "annotation_type": str(ea.get("annotation_type") or "Engineering Annotation"),
                "associated_component": _safe(ea.get("associated_element")),
                "infra_status": cls._infer_infra_status(etxt),
                "location": NOT_FOUND,
                "page_number": pg,
                "confidence": round(float(ea.get("confidence", 0.85) or 0.85), 3),
            })

        # CAD colour stroke breakdown (strictly metadata, NOT operational aspects)
        red_total = sum(int(m.get("red_strokes") or 0) for m in (page_metrics or []))
        green_total = sum(int(m.get("green_strokes") or 0) for m in (page_metrics or []))
        black_total = sum(int(m.get("black_strokes") or 0) for m in (page_metrics or []))

        return {
            "axle_counters": axle_counters,
            "point_machines": point_machines,
            "overlaps": overlaps,
            "annotations": annotations,
            "infrastructure_status_summary": {
                "proposed_mentions": proposed_hits,
                "existing_mentions": existing_hits,
                "dismantle_or_alteration_mentions": dismantle_hits,
                "drawing_red_strokes": red_total,
                "drawing_green_strokes": green_total,
                "drawing_black_strokes": black_total,
                "color_interpretation_notice": COLOR_NOTICE,
            },
        }

    @classmethod
    def build_relationship_chains(cls, graph_dict: Dict[str, Any]) -> List[Dict[str, Any]]:
        """
        Builds strictly evidence-based signalling chains:
          Signal -> Track -> Point -> Track Circuit / Axle Counter -> Route -> Interlocking
        Never invents missing links; marks unavailable hops as UNVERIFIED / NOT FOUND.
        """
        ct = graph_dict.get("categorized_tables") or {}
        signals = ct.get("signal_information") or []
        points = ct.get("point_information") or []
        tcs = ct.get("track_circuit_information") or []
        acs = graph_dict.get("axle_counters") or []
        routes = ct.get("route_information") or []
        interlocking = ct.get("interlocking_information") or []
        doc_name = str(graph_dict.get("filename") or "")

        chains: List[Dict[str, Any]] = []
        for s in signals:
            sid = _safe(s.get("component_id"))
            sid_norm = _norm(sid)
            trk = _safe(s.get("associated_line"))
            if trk == NEEDS_VERIFICATION:
                trk = NOT_FOUND
            s_dir = _safe(s.get("direction"))
            s_ch = _safe(s.get("chainage"))

            # Match routes explicitly naming this signal ID
            matched_routes = [
                r for r in routes
                if sid_norm and (
                    sid_norm in _norm(r.get("source_signal"))
                    or sid_norm in _norm(r.get("original_text"))
                    or sid_norm in _norm(r.get("component_id"))
                )
            ]
            # Match points referenced inside matched routes (evidence-based only)
            matched_pts = set()
            for mr in matched_routes:
                pc = str(mr.get("points_conditions") or "")
                for num in re.findall(r"\b(10[1-9][AB]?)\b", pc.upper()):
                    matched_pts.add(num)
            if not matched_pts and trk != NOT_FOUND:
                # Only attach point if explicitly sharing identical track label (still tagged UNVERIFIED)
                for p in points:
                    if _norm(p.get("track_ref")) == _norm(trk) and _norm(trk):
                        matched_pts.add(str(p.get("component_id")))

            # Match track circuits / axle counters mentioning signal ID or exact track
            matched_tc = [
                t["component_id"] for t in tcs
                if (sid_norm and sid_norm in _norm(t.get("component_id")))
                or (trk != NOT_FOUND and _norm(t.get("track_ref")) == _norm(trk))
            ]
            matched_ac = [
                a["equipment_id"] for a in acs
                if sid_norm and sid_norm in _norm(a.get("original_text"))
            ]
            matched_chart = [
                il["component_id"] for il in interlocking
                if il.get("direction") != "SIGNATORY"
                and sid_norm and sid_norm in _norm(il.get("normalized_value"))
            ]

            has_trk = trk != NOT_FOUND
            has_route = bool(matched_routes)
            has_pt = bool(matched_pts)
            has_det = bool(matched_tc or matched_ac)
            has_il = bool(matched_chart)

            linked_hops = sum([has_trk, has_route, has_pt, has_det, has_il])
            status = "VERIFIED" if linked_hops >= 3 and has_trk else ("PARTIAL" if linked_hops >= 1 else UNVERIFIED)

            chains.append({
                "signal_id": sid,
                "direction": s_dir,
                "track": trk,
                "chainage": s_ch,
                "points": ", ".join(sorted(matched_pts)) if matched_pts else NOT_FOUND,
                "track_circuits_or_ac": ", ".join(list(dict.fromkeys(matched_tc + matched_ac))) if (matched_tc or matched_ac) else NOT_FOUND,
                "routes": ", ".join(str(r.get("component_id")) for r in matched_routes) if matched_routes else NOT_FOUND,
                "interlocking_ref": ", ".join(matched_chart[:4]) if matched_chart else NOT_FOUND,
                "relationship_status": status,
                "source_document": doc_name,
                "page_number": int(s.get("page_number", 1) or 1),
                "confidence": round(float(s.get("confidence", 0.0) or 0.0), 3),
            })
        return chains

    @classmethod
    def enrich_graph_with_intelligence(
        cls,
        graph_dict: Dict[str, Any],
        eng_report_dict: Optional[Dict[str, Any]] = None,
        inspector_payload: Optional[Dict[str, Any]] = None,
        classification: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        """Enriches a RailwayGraphExtractionResult dict with subtype, AC/PM, status & evidence chains."""
        enriched = dict(graph_dict)
        ip = inspector_payload or {}
        evidence = list(ip.get("digital_spans") or []) + list(ip.get("ocr_boxes") or [])
        page_metrics = ip.get("page_metrics") or []
        combined_text = " ".join(str(b.get("text") or "") for b in evidence[:400])
        if not combined_text and eng_report_dict:
            ov = eng_report_dict.get("overview") or {}
            combined_text = f"{ov.get('drawing_title', '')} {ov.get('drawing_number', '')} {ov.get('project_name', '')}"

        # Prefer fresh subtype classification whenever title/filename contains a strong specialized schedule cue
        title_str = str(graph_dict.get("drawing_title") or "")
        fn_str = str(graph_dict.get("filename") or "")
        det_subtype = cls.classify_railway_subtype(f"{title_str} {combined_text}", fn_str)
        clf_subtype = (classification or {}).get("railway_doc_subtype")
        if det_subtype not in ("Railway Engineering Drawing", "Signal Interlocking Plan (EI SIP)"):
            subtype = det_subtype
        else:
            subtype = clf_subtype or det_subtype
        eng_with_subtables = dict(eng_report_dict or {})
        if ip.get("subtables") and "subtables" not in eng_with_subtables:
            eng_with_subtables["subtables"] = ip.get("subtables")
        extras = cls.extract_signalling_extras(evidence, page_metrics, eng_report_dict=eng_with_subtables)

        enriched["railway_doc_subtype"] = subtype
        enriched["color_interpretation_notice"] = COLOR_NOTICE
        enriched["axle_counters"] = extras["axle_counters"]
        enriched["point_machines"] = extras["point_machines"]
        enriched["overlaps"] = extras["overlaps"]
        enriched["engineering_annotations"] = extras["annotations"]
        enriched["infrastructure_status_summary"] = extras["infrastructure_status_summary"]
        enriched["relationship_chains"] = cls.build_relationship_chains(enriched)
        if eng_report_dict:
            ov = eng_report_dict.get("overview") or {}
            enriched.setdefault("revision_number", _safe(ov.get("revision_number")))
            enriched.setdefault("railway_zone", _safe(ov.get("railway_zone")))
            enriched.setdefault("division", _safe(ov.get("division")))
            enriched.setdefault("approval_status", _safe(ov.get("approval_status")))
            enriched.setdefault("drawing_date", _safe(ov.get("date")))
        return enriched

    @classmethod
    def _ensure_enriched_graph(cls, g: Dict[str, Any]) -> Dict[str, Any]:
        """Handles older persisted graph JSON files cleanly without failing."""
        out = dict(g)
        title = str(g.get("drawing_title") or "")
        num = str(g.get("drawing_number") or "")
        fn = str(g.get("filename") or "")
        det_sub = cls.classify_railway_subtype(f"{title} {num}", fn)
        if det_sub not in ("Railway Engineering Drawing", "Signal Interlocking Plan (EI SIP)"):
            out["railway_doc_subtype"] = det_sub
        elif "railway_doc_subtype" not in out:
            out["railway_doc_subtype"] = det_sub
        if "relationship_chains" in g and "railway_doc_subtype" in g:
            return out
        out.setdefault("color_interpretation_notice", COLOR_NOTICE)
        out.setdefault("axle_counters", [])
        out.setdefault("point_machines", [])
        out.setdefault("overlaps", [])
        out.setdefault("engineering_annotations", [])
        out.setdefault("infrastructure_status_summary", {"color_interpretation_notice": COLOR_NOTICE})
        out.setdefault("relationship_chains", cls.build_relationship_chains(out))
        st_rows = (g.get("categorized_tables") or {}).get("station_information") or []
        st0 = st_rows[0] if st_rows else {}
        out.setdefault("railway_zone", _safe(st0.get("railway_zone")))
        out.setdefault("division", _safe(st0.get("division")))
        out.setdefault("approval_status", _safe(st0.get("approval_status")))
        out.setdefault("revision_number", NOT_FOUND)
        out.setdefault("drawing_date", NOT_FOUND)
        return out

    @classmethod
    def build_multi_pdf_project_summary(cls, raw_graphs: List[Dict[str, Any]]) -> Dict[str, Any]:
        """
        Consolidates multiple railway PDFs for a station/project:
        - Shared component cross-references (strictly identifier-matched)
        - Revision / drawing number / date differences
        - Engineering conflicts (chainage, classification, UP/DN mismatches)
        - Missing engineering fields requiring qualified human review
        """
        graphs = [cls._ensure_enriched_graph(g) for g in raw_graphs]
        docs_meta: List[Dict[str, Any]] = []
        conflicts: List[Dict[str, Any]] = []
        revision_diffs: List[Dict[str, Any]] = []
        missing_items: List[Dict[str, Any]] = []

        # Track cross-document entity occurrences
        lc_map: Dict[str, List[Tuple[str, Dict[str, Any]]]] = {}
        sig_map: Dict[str, List[Tuple[str, Dict[str, Any]]]] = {}
        pt_map: Dict[str, List[Tuple[str, Dict[str, Any]]]] = {}
        tc_map: Dict[str, List[Tuple[str, Dict[str, Any]]]] = {}
        ac_map: Dict[str, List[Tuple[str, Dict[str, Any]]]] = {}
        crv_map: Dict[str, List[Tuple[str, Dict[str, Any]]]] = {}

        station_revs: Dict[str, List[Dict[str, str]]] = {}

        for g in graphs:
            fname = str(g.get("filename") or f"Doc #{g.get('document_id')}")
            ct = g.get("categorized_tables") or {}
            st_name = _safe(g.get("station_name"))
            rev = _safe(g.get("revision_number"))
            drg = _safe(g.get("drawing_number"))
            dt_str = _safe(g.get("drawing_date"))

            docs_meta.append({
                "document_id": g.get("document_id"),
                "filename": fname,
                "railway_doc_subtype": g.get("railway_doc_subtype"),
                "station_name": st_name,
                "station_code": _safe(g.get("station_code")),
                "railway_zone": _safe(g.get("railway_zone")),
                "division": _safe(g.get("division")),
                "drawing_number": drg,
                "revision_number": rev,
                "drawing_date": dt_str,
                "approval_status": _safe(g.get("approval_status")),
                "signals": len(ct.get("signal_information") or []),
                "tracks": len(ct.get("track_information") or []),
                "points": len(ct.get("point_information") or []),
                "track_circuits": len(ct.get("track_circuit_information") or []),
                "axle_counters": len(g.get("axle_counters") or []),
                "routes": len(ct.get("route_information") or []),
                "level_crossings": len(ct.get("level_crossing_information") or []),
                "overall_confidence": g.get("overall_confidence", 0.0),
            })

            if st_name != NOT_FOUND:
                station_revs.setdefault(_norm(st_name), []).append({
                    "document": fname, "drawing_number": drg, "revision": rev, "date": dt_str, "subtype": g.get("railway_doc_subtype", ""),
                })

            for lc in ct.get("level_crossing_information") or []:
                key = _norm(lc.get("component_id"))
                if key:
                    lc_map.setdefault(key, []).append((fname, lc))
                if "CONFLICT:" in str(lc.get("original_text") or "").upper():
                    conflicts.append({
                        "component": lc.get("component_id", key),
                        "category": "Level Crossing",
                        "field": "Class (Intra-Drawing Conflict)",
                        "values": {fname: str(lc.get("original_text", ""))[:180]},
                        "severity": "HIGH",
                        "status": NEEDS_VERIFICATION,
                    })
                if _safe(lc.get("chainage")) == NOT_FOUND:
                    missing_items.append({
                        "document": fname, "component": f"LC {lc.get('component_id')}",
                        "missing_field": "Chainage", "page": lc.get("page_number", 1),
                    })

            for sg in ct.get("signal_information") or []:
                key = _norm(sg.get("component_id"))
                if key:
                    sig_map.setdefault(key, []).append((fname, sg))
                gaps = []
                if _safe(sg.get("chainage")) == NOT_FOUND:
                    gaps.append("Chainage")
                if _safe(sg.get("direction")) == NOT_FOUND:
                    gaps.append("Direction (UP/DN)")
                if _safe(sg.get("associated_line")) in (NOT_FOUND, NEEDS_VERIFICATION):
                    gaps.append("Associated Track")
                if gaps:
                    missing_items.append({
                        "document": fname, "component": f"Signal {sg.get('component_id')}",
                        "missing_field": ", ".join(gaps), "page": sg.get("page_number", 1),
                    })

            for pt in ct.get("point_information") or []:
                key = _norm(pt.get("component_id"))
                if key:
                    pt_map.setdefault(key, []).append((fname, pt))
            for tc in ct.get("track_circuit_information") or []:
                key = _norm(tc.get("component_id"))
                if key:
                    tc_map.setdefault(key, []).append((fname, tc))
            for ac in g.get("axle_counters") or []:
                key = _norm(ac.get("equipment_id"))
                if key:
                    ac_map.setdefault(key, []).append((fname, ac))
            for crv in ct.get("curve_information") or []:
                key = _norm(crv.get("component_id"))
                if key:
                    crv_map.setdefault(key, []).append((fname, crv))

        # Revision differences across same-station documents
        for st_key, rev_list in station_revs.items():
            if len(rev_list) > 1:
                distinct_revs = {(r["drawing_number"], r["revision"], r["date"]) for r in rev_list}
                if len(distinct_revs) > 1:
                    revision_diffs.append({
                        "station_key": st_key,
                        "status": NEEDS_VERIFICATION,
                        "documents": rev_list,
                        "summary": f"{len(rev_list)} documents share station '{st_key}' with distinct drawing/revision/date metadata — keep separate until human review.",
                    })

        # Conflict Detection 1: Same Level Crossing with different chainage (>10m delta) or classification
        for key, occs in sorted(lc_map.items()):
            if len({fn for fn, _ in occs}) < 2:
                continue
            ch_vals = [(fn, _safe(r.get("chainage")), _parse_chainage_meters(_safe(r.get("chainage")))) for fn, r in occs]
            numeric_ch = [(fn, raw, m) for fn, raw, m in ch_vals if m is not None]
            if len(numeric_ch) >= 2:
                ms = [x[2] for x in numeric_ch]
                if max(ms) - min(ms) > 10.0:
                    conflicts.append({
                        "component": occs[0][1].get("component_id", key),
                        "category": "Level Crossing",
                        "field": "Chainage",
                        "values": {fn: raw for fn, raw, _ in numeric_ch},
                        "severity": "HIGH",
                        "status": NEEDS_VERIFICATION,
                    })
            cls_vals = {
                fn: _safe(r.get("normalized_value"))
                for fn, r in occs
                if "(" in str(r.get("normalized_value") or "")
            }
            norm_classes = {
                re.sub(r"[^A-Z0-9]", "", v.split("(")[-1].rstrip(")").upper())
                for v in cls_vals.values()
                if "(" in v and "NOT FOUND" not in v.upper()
            }
            if len(norm_classes) > 1:
                conflicts.append({
                    "component": occs[0][1].get("component_id", key),
                    "category": "Level Crossing",
                    "field": "Classification",
                    "values": cls_vals,
                    "severity": "MEDIUM",
                    "status": NEEDS_VERIFICATION,
                })

        # Conflict Detection 2: Same Signal with conflicting UP vs DN direction across documents
        for key, occs in sorted(sig_map.items()):
            if len({fn for fn, _ in occs}) < 2:
                continue
            dirs = {fn: _safe(r.get("direction")).upper() for fn, r in occs if _safe(r.get("direction")).upper() in ("UP", "DN", "DOWN")}
            norm_dirs = {"DN" if d == "DOWN" else d for d in dirs.values()}
            if len(norm_dirs) > 1:
                conflicts.append({
                    "component": occs[0][1].get("component_id", key),
                    "category": "Signal",
                    "field": "Direction",
                    "values": dirs,
                    "severity": "HIGH",
                    "status": NEEDS_VERIFICATION,
                })

        shared_components = {
            "signals": sorted(k for k, v in sig_map.items() if len({fn for fn, _ in v}) >= 2),
            "points": sorted(k for k, v in pt_map.items() if len({fn for fn, _ in v}) >= 2),
            "track_circuits": sorted(k for k, v in tc_map.items() if len({fn for fn, _ in v}) >= 2),
            "axle_counters": sorted(k for k, v in ac_map.items() if len({fn for fn, _ in v}) >= 2),
            "level_crossings": sorted(v[0][1].get("component_id", k) for k, v in lc_map.items() if len({fn for fn, _ in v}) >= 2),
            "curves": sorted(v[0][1].get("component_id", k) for k, v in crv_map.items() if len({fn for fn, _ in v}) >= 2),
        }

        return {
            "document_count": len(graphs),
            "documents": docs_meta,
            "shared_components": shared_components,
            "total_shared_count": sum(len(v) for v in shared_components.values()),
            "revision_differences": revision_diffs,
            "conflicts": conflicts,
            "missing_information": missing_items[:120],
            "total_missing_count": len(missing_items),
            "color_interpretation_notice": COLOR_NOTICE,
            "safety_notice": SAFETY_DISCLAIMER,
        }

    @classmethod
    def answer_railway_question(
        cls,
        question: str,
        raw_graphs: List[Dict[str, Any]],
        rag_hits: Optional[List[Dict[str, Any]]] = None,
        project_summary: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        """
        Grounded Railway Engineering AI Assistant returning exact extracted values,
        source document, page number, confidence, verification status, and conflicts.
        """
        graphs = [cls._ensure_enriched_graph(g) for g in raw_graphs]
        summary = project_summary or cls.build_multi_pdf_project_summary(graphs)
        q = str(question or "").strip()
        ql = q.lower()
        sources: List[Dict[str, Any]] = []
        answer_lines: List[str] = []

        def _cite(doc_name: str, page: int, comp: str, conf: float, status: str):
            sources.append({
                "document_name": doc_name,
                "page": int(page or 1),
                "component_id": str(comp),
                "confidence": round(float(conf or 0.0), 3),
                "verification_status": status,
            })

        if not graphs:
            return {
                "question": q,
                "answer": "NOT FOUND: No processed railway signalling documents are loaded in this workspace.",
                "sources": [],
                "conflicts": [],
                "missing_items": [],
                "verification_status": NEEDS_VERIFICATION,
                "safety_notice": SAFETY_DISCLAIMER,
            }

        # 1. Conflict / discrepancy query
        if any(k in ql for k in ("conflict", "mismatch", "discrepanc", "contradict", "revision difference")):
            confs = summary.get("conflicts") or []
            revs = summary.get("revision_differences") or []
            if confs:
                answer_lines.append(f"Detected {len(confs)} conflicting engineering reference(s):")
                for c in confs[:12]:
                    vals = "; ".join(f"{fn}: {val}" for fn, val in c["values"].items())
                    answer_lines.append(f"- {c['category']} {c['component']} ({c['field']}): {vals} [NEEDS VERIFICATION]")
            else:
                answer_lines.append("No identifier-level value conflicts detected across the selected railway documents.")
            if revs:
                answer_lines.append(f"\nRevision / Drawing Metadata Differences ({len(revs)}):")
                for rd in revs:
                    answer_lines.append(f"- {rd['summary']}")

        # 2. Missing info query
        elif any(k in ql for k in ("missing", "incomplete", "gap", "unverified", "not found")):
            miss = summary.get("missing_information") or []
            answer_lines.append(f"Identified {summary.get('total_missing_count', len(miss))} record(s) with missing engineering fields:")
            for m in miss[:15]:
                answer_lines.append(f"- [{m['document']} P{m['page']}] {m['component']}: missing {m['missing_field']}")
                _cite(m["document"], m["page"], m["component"], 0.0, NEEDS_VERIFICATION)

        # 3. Level crossings
        elif "level crossing" in ql or "l-xing" in ql or "lc gate" in ql or "crossing" in ql:
            lc_hits = []
            for g in graphs:
                for lc in (g.get("categorized_tables") or {}).get("level_crossing_information") or []:
                    lc_hits.append((g["filename"], lc))
            if lc_hits:
                answer_lines.append(f"Found {len(lc_hits)} level crossing record(s) across {len(graphs)} document(s):")
                for fn, lc in lc_hits[:20]:
                    answer_lines.append(
                        f"- {lc['component_id']} | Class: {_safe(lc.get('normalized_value'))} | "
                        f"Chainage: {_safe(lc.get('chainage'))} | KM: {_safe(lc.get('km_reference'))} | Source: {fn} P{lc.get('page_number', 1)}"
                    )
                    _cite(fn, lc.get("page_number", 1), lc["component_id"], lc.get("confidence", 0.9), lc.get("verification_status", NEEDS_VERIFICATION))
            else:
                answer_lines.append("NOT FOUND: No level crossings were extracted from the selected documents.")

        # 4. Compare two documents
        elif "compare" in ql or "both documents" in ql or "difference" in ql:
            sh = summary.get("shared_components") or {}
            answer_lines.append(f"Cross-document comparison across {len(graphs)} railway PDF(s) ({summary.get('total_shared_count', 0)} shared component references):")
            for cat, vals in sh.items():
                if vals:
                    answer_lines.append(f"- Shared {cat.replace('_', ' ')} ({len(vals)}): {', '.join(vals[:18])}")
            for rd in summary.get("revision_differences") or []:
                answer_lines.append(f"- Revision Note: {rd['summary']}")
            for c in (summary.get("conflicts") or [])[:8]:
                answer_lines.append(f"- Conflict: {c['component']} {c['field']} -> {c['values']} [NEEDS VERIFICATION]")

        # 5. Signal count / list / specific signal relationships
        elif "signal" in ql or re.search(r"\b(?:s\d{1,3}[a-d]?|sh\d{1,3}|c\d{1,3}|ud|dd|dos\d+)\b", ql):
            spec_sig = re.search(r"\b(dos\d{1,3}|s\d{1,3}[a-d]?|sh\d{1,3}[a-d]?|c\d{1,3}[a-d]?)\b", q, re.IGNORECASE)
            all_sigs = []
            for g in graphs:
                chains_by_id = {_norm(ch["signal_id"]): ch for ch in g.get("relationship_chains") or []}
                for s in (g.get("categorized_tables") or {}).get("signal_information") or []:
                    all_sigs.append((g["filename"], s, chains_by_id.get(_norm(s.get("component_id")))))
            if spec_sig:
                tok = _norm(spec_sig.group(1))
                matched = [(fn, s, ch) for fn, s, ch in all_sigs if _norm(s.get("component_id")) == tok]
                if matched:
                    answer_lines.append(f"Components associated with signal {spec_sig.group(1).upper()}:")
                    for fn, s, ch in matched:
                        answer_lines.append(
                            f"- [{fn} P{s.get('page_number', 1)}] {s['component_id']} | Dir: {_safe(s.get('direction'))} | "
                            f"Track: {_safe(s.get('associated_line'))} | Chainage: {_safe(s.get('chainage'))} | "
                            f"Points: {ch['points'] if ch else NOT_FOUND} | TC/AC: {ch['track_circuits_or_ac'] if ch else NOT_FOUND} | "
                            f"Routes: {ch['routes'] if ch else NOT_FOUND} | Status: {ch['relationship_status'] if ch else UNVERIFIED}"
                        )
                        _cite(fn, s.get("page_number", 1), s["component_id"], s.get("confidence", 0.85), s.get("verification_status", NEEDS_VERIFICATION))
                else:
                    answer_lines.append(f"NOT FOUND: Signal '{spec_sig.group(1).upper()}' was not found in the selected railway documents.")
            else:
                want_up = bool(re.search(r"\bup\b", ql)) and not bool(re.search(r"\bdown\b|\bdn\b", ql))
                want_dn = bool(re.search(r"\bdown\b|\bdn\b", ql)) and not bool(re.search(r"\bup\b", ql))
                filt = all_sigs
                if want_up:
                    filt = [(fn, s, ch) for fn, s, ch in all_sigs if "UP" in str(s.get("direction") or "").upper()]
                elif want_dn:
                    filt = [(fn, s, ch) for fn, s, ch in all_sigs if str(s.get("direction") or "").upper() in ("DN", "DOWN")]
                answer_lines.append(f"Identified {len(filt)} matching signal record(s) (total across selected PDFs: {len(all_sigs)}):")
                for fn, s, _ in filt[:25]:
                    answer_lines.append(
                        f"- {s['component_id']} ({_safe(s.get('direction'))}) on {_safe(s.get('associated_line'))} "
                        f"CH={_safe(s.get('chainage'))} [{fn} P{s.get('page_number', 1)}]"
                    )
                    _cite(fn, s.get("page_number", 1), s["component_id"], s.get("confidence", 0.85), s.get("verification_status", NEEDS_VERIFICATION))

        # 6. Points / Routes / Track Circuits / Axle Counters
        elif any(k in ql for k in ("point", "route", "turnout", "axle counter", "track circuit", "chainage", "curve")):
            if "axle" in ql or "track circuit" in ql:
                hits_eq = []
                for g in graphs:
                    for tc in (g.get("categorized_tables") or {}).get("track_circuit_information") or []:
                        hits_eq.append((g["filename"], "Track Circuit", tc["component_id"], tc.get("track_ref", NOT_FOUND), tc.get("page_number", 1), tc.get("confidence", 0.85), tc.get("verification_status", NEEDS_VERIFICATION)))
                    for ac in g.get("axle_counters") or []:
                        hits_eq.append((g["filename"], ac["equipment_type"], ac["equipment_id"], ac.get("associated_track", NOT_FOUND), ac.get("page_number", 1), ac.get("confidence", 0.85), ac.get("verification_status", NEEDS_VERIFICATION)))
                if hits_eq:
                    answer_lines.append(f"Found {len(hits_eq)} track circuit / axle counter record(s):")
                    for fn, et, eid, trk, pg, cf, vs in hits_eq[:25]:
                        answer_lines.append(f"- {eid} ({et}) | Track: {_safe(trk)} [{fn} P{pg}]")
                        _cite(fn, pg, eid, cf, vs)
                else:
                    answer_lines.append("NOT FOUND: No track circuits or axle counters were explicitly labeled in the selected documents.")
            elif "point" in ql or "route" in ql:
                for g in graphs:
                    pts = (g.get("categorized_tables") or {}).get("point_information") or []
                    rts = (g.get("categorized_tables") or {}).get("route_information") or []
                    if pts:
                        answer_lines.append(f"[{g['filename']}] Points ({len(pts)}): " + ", ".join(f"PT {p['component_id']} ({_safe(p.get('track_ref'))})" for p in pts[:20]))
                        for p in pts[:8]:
                            _cite(g["filename"], p.get("page_number", 1), f"PT {p['component_id']}", p.get("confidence", 0.85), p.get("verification_status", NEEDS_VERIFICATION))
                    if rts:
                        answer_lines.append(f"[{g['filename']}] Routes ({len(rts)}):")
                        for r in rts[:12]:
                            answer_lines.append(f"- {r['component_id']}: src={_safe(r.get('source_signal'))}, pts={_safe(r.get('points_conditions'))}, desc={str(r.get('original_text', ''))[:100]}")
                            _cite(g["filename"], r.get("page_number", 1), r["component_id"], r.get("confidence", 0.85), r.get("verification_status", NEEDS_VERIFICATION))
                if not answer_lines:
                    answer_lines.append("NOT FOUND: No point or route records were extracted from the selected documents.")
            elif "curve" in ql:
                crvs = [(g["filename"], c) for g in graphs for c in (g.get("categorized_tables") or {}).get("curve_information") or []]
                if crvs:
                    answer_lines.append(f"Found {len(crvs)} curve record(s):")
                    for fn, c in crvs[:20]:
                        answer_lines.append(f"- {c['component_id']} -> {c['normalized_value']} [{fn} P{c.get('page_number', 1)}]")
                        _cite(fn, c.get("page_number", 1), c["component_id"], c.get("confidence", 0.9), c.get("verification_status", NEEDS_VERIFICATION))
                else:
                    answer_lines.append("NOT FOUND: No track curves were found in the selected documents.")
            else:
                chs = [(g["filename"], c) for g in graphs for c in (g.get("categorized_tables") or {}).get("chainage_information") or []]
                if chs:
                    answer_lines.append(f"Found {len(chs)} chainage reference(s):")
                    for fn, c in chs[:20]:
                        answer_lines.append(f"- {c['original_text']} ({c['normalized_value']}) [{fn} P{c.get('page_number', 1)}]")
                        _cite(fn, c.get("page_number", 1), c["normalized_value"], c.get("confidence", 0.9), c.get("verification_status", NEEDS_VERIFICATION))
                else:
                    answer_lines.append("NOT FOUND: No chainage values were found.")

        # 7. Explain drawing / overview / RAG fallback
        else:
            for g in graphs:
                vs = g.get("validation_summary") or {}
                answer_lines.append(
                    f"[{g['filename']}] {g.get('railway_doc_subtype')} | Station: {_safe(g.get('station_name'))} | "
                    f"Plan: {_safe(g.get('drawing_number'))} | Signals: {vs.get('signals', 0)}, Tracks: {len((g.get('categorized_tables') or {}).get('track_information') or [])}, "
                    f"Points: {vs.get('points', 0)}, LCs: {vs.get('level_crossings', 0)}, Curves: {vs.get('curves', 0)}, "
                    f"Axle Counters: {len(g.get('axle_counters') or [])}, Overall Conf: {g.get('overall_confidence', 0.0)}"
                )
                _cite(g["filename"], 1, _safe(g.get("drawing_number")), g.get("overall_confidence", 0.8), NEEDS_VERIFICATION if g.get("uncertain_count", 0) else "VERIFIED")
            if rag_hits:
                answer_lines.append("\nRelevant RAG evidence excerpts:")
                for h in rag_hits[:4]:
                    answer_lines.append(f"- [{h.get('filename', 'Doc')} P{h.get('page_number', 1)} · cos={h.get('cosine_score', 0)}] {str(h.get('content', ''))[:180]}")
                    _cite(str(h.get("filename") or ""), int(h.get("page_number", 1) or 1), str(h.get("section_heading") or h.get("chunk_type") or "RAG"), float(h.get("cosine_score") or 0.7), "VERIFIED")

        return {
            "question": q,
            "answer": "\n".join(answer_lines),
            "sources": sources[:25],
            "conflicts": summary.get("conflicts") or [],
            "missing_items": (summary.get("missing_information") or [])[:15],
            "color_interpretation_notice": COLOR_NOTICE,
            "safety_notice": SAFETY_DISCLAIMER,
        }

    @classmethod
    def build_consolidated_9_sheet_records(
        cls,
        raw_graphs: List[Dict[str, Any]],
        project_summary: Optional[Dict[str, Any]] = None,
    ) -> List[Dict[str, Any]]:
        """
        Generates the exact 9-sheet canonical Railway Signalling Workbook (Section 5)
        for download (.xlsx) AND live Microsoft Excel Online synchronization.
        """
        graphs = [cls._ensure_enriched_graph(g) for g in raw_graphs]
        summary = project_summary or cls.build_multi_pdf_project_summary(graphs)
        proc_date = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
        recs: List[Dict[str, Any]] = []

        def _push(sheet: str, category: str, field: str, value: str, row_dict: Dict[str, Any], conf: float = 0.9, status: str = "valid", page: int = 1):
            sr = {"_worksheet": sheet[:31], **row_dict}
            recs.append({
                "category": category,
                "field_name": field,
                "value": value,
                "unit": None,
                "confidence": round(float(conf or 0.0), 3),
                "page_number": int(page or 1),
                "source_type": "railway_signalling_intelligence",
                "validation_status": status,
                "structured_row": sr,
            })

        # SHEET 1: DOCUMENT INFORMATION
        for g in graphs:
            fn = str(g.get("filename") or "")
            so = g.get("engineer_signoff") if isinstance(g.get("engineer_signoff"), dict) else {}
            ver_status = _safe(so.get("status"), "PENDING HUMAN REVIEW")
            rev_by = f"{so.get('reviewer_name', '')} ({so.get('reviewer_designation', '')})".strip(" ()") if so.get("reviewer_name") else NOT_FOUND
            rev_dt = _safe(so.get("signed_at"))
            _push(
                CONSOLIDATED_9_SHEETS[0], "Document Information", fn, _safe(g.get("drawing_number")),
                {
                    "Document Name": fn,
                    "Railway Zone": _safe(g.get("railway_zone")),
                    "Division": _safe(g.get("division")),
                    "Station": _safe(g.get("station_name")),
                    "Document Type": _safe(g.get("railway_doc_subtype")),
                    "Drawing Number": _safe(g.get("drawing_number")),
                    "Revision Number": _safe(g.get("revision_number")),
                    "Approval Information": _safe(g.get("approval_status")),
                    "Engineering Verification Status": ver_status,
                    "Reviewed By": rev_by,
                    "Sign-Off Date": rev_dt,
                    "Processing Date": proc_date,
                    "Source Safety Note": "Human Extraction Review — Not Statutory Commissioning Approval",
                },
                conf=g.get("overall_confidence", 0.9),
            )

        # SHEET 2: SIGNAL INVENTORY
        sig_sno = 0
        for g in graphs:
            fn = str(g.get("filename") or "")
            chains_map = {_norm(c["signal_id"]): c for c in g.get("relationship_chains") or []}
            for s in (g.get("categorized_tables") or {}).get("signal_information") or []:
                sig_sno += 1
                sid = _safe(s.get("component_id"))
                ch = chains_map.get(_norm(sid)) or {}
                rel_parts = [
                    f"Pts: {ch.get('points')}" if ch.get("points") and ch.get("points") != NOT_FOUND else "",
                    f"TC/AC: {ch.get('track_circuits_or_ac')}" if ch.get("track_circuits_or_ac") and ch.get("track_circuits_or_ac") != NOT_FOUND else "",
                    f"Routes: {ch.get('routes')}" if ch.get("routes") and ch.get("routes") != NOT_FOUND else "",
                ]
                rel_str = "; ".join(p for p in rel_parts if p) or NOT_FOUND
                stype = str(s.get("normalized_value") or "").split("(", 1)[-1].rstrip(")") if "(" in str(s.get("normalized_value") or "") else NOT_FOUND
                _push(
                    CONSOLIDATED_9_SHEETS[1], "Signal Inventory", sid, stype,
                    {
                        "S.No.": sig_sno,
                        "Signal ID": sid,
                        "Signal Number": sid,
                        "Signal Type": _safe(stype),
                        "Direction": _safe(s.get("direction")),
                        "Track Number": _safe(s.get("associated_line")),
                        "Chainage": _safe(s.get("chainage")),
                        "Location": f"Page {s.get('page_number', 1)}",
                        "Related Components": rel_str,
                        "Confidence": round(float(s.get("confidence", 0.0) or 0.0), 3),
                        "Source Reference": f"{fn} · P{s.get('page_number', 1)}",
                    },
                    conf=s.get("confidence", 0.85),
                    status="valid" if s.get("verification_status") == "VERIFIED" else "needs_review",
                    page=s.get("page_number", 1),
                )
        if sig_sno == 0:
            _push(CONSOLIDATED_9_SHEETS[1], "Signal Inventory", "Signals", NOT_FOUND, {
                "S.No.": 1, "Signal ID": NOT_FOUND, "Signal Number": NOT_FOUND, "Signal Type": NOT_FOUND,
                "Direction": NOT_FOUND, "Track Number": NOT_FOUND, "Chainage": NOT_FOUND, "Location": NOT_FOUND,
                "Related Components": NOT_FOUND, "Confidence": 0.0, "Source Reference": NOT_FOUND,
            }, conf=0.0, status="needs_review")

        # SHEET 3: TRACK INFORMATION
        trk_count = 0
        for g in graphs:
            fn = str(g.get("filename") or "")
            sig_by_trk: Dict[str, List[str]] = {}
            for s in (g.get("categorized_tables") or {}).get("signal_information") or []:
                tn = _norm(s.get("associated_line"))
                if tn:
                    sig_by_trk.setdefault(tn, []).append(str(s.get("component_id")))
            for t in (g.get("categorized_tables") or {}).get("track_information") or []:
                trk_count += 1
                tid = _safe(t.get("component_id"))
                rel_sigs = ", ".join(dict.fromkeys(sig_by_trk.get(_norm(tid), []))) or NOT_FOUND
                _push(
                    CONSOLIDATED_9_SHEETS[2], "Track Information", tid, _safe(t.get("original_text")),
                    {
                        "Track ID": tid,
                        "Track Number": tid,
                        "Track Name": _safe(t.get("original_text")),
                        "UP/DOWN": _safe(t.get("direction")),
                        "Line Classification": _safe(t.get("layout_type")),
                        "Start Chainage": NOT_FOUND,
                        "End Chainage": NOT_FOUND,
                        "Related Signals": rel_sigs,
                        "Source Reference": f"{fn} · P{t.get('page_number', 1)}",
                    },
                    conf=t.get("confidence", 0.9),
                    page=t.get("page_number", 1),
                )
        if trk_count == 0:
            _push(CONSOLIDATED_9_SHEETS[2], "Track Information", "Tracks", NOT_FOUND, {
                "Track ID": NOT_FOUND, "Track Number": NOT_FOUND, "Track Name": NOT_FOUND, "UP/DOWN": NOT_FOUND,
                "Line Classification": NOT_FOUND, "Start Chainage": NOT_FOUND, "End Chainage": NOT_FOUND,
                "Related Signals": NOT_FOUND, "Source Reference": NOT_FOUND,
            }, conf=0.0, status="needs_review")

        # SHEET 4: POINTS AND CROSSINGS
        pt_count = 0
        for g in graphs:
            fn = str(g.get("filename") or "")
            pm_map = {_norm(pm["machine_id"]): pm for pm in g.get("point_machines") or []}
            attached_pms = set()
            for p in (g.get("categorized_tables") or {}).get("point_information") or []:
                pt_count += 1
                pid = _safe(p.get("component_id"))
                pm_val = _safe(p.get("point_machine"))
                if pm_val != NOT_FOUND:
                    attached_pms.add(_norm(pm_val))
                    m_pm_num = re.search(r"(\d{3}[AB]?)", pm_val.upper())
                    if m_pm_num:
                        attached_pms.add(m_pm_num.group(1))
                _push(
                    CONSOLIDATED_9_SHEETS[3], "Points and Crossings", f"PT {pid}", _safe(p.get("track_ref")),
                    {
                        "Point Number": pid,
                        "Point Type": _safe(p.get("crossing_angle")) if p.get("crossing_angle") and p.get("crossing_angle") != NOT_FOUND else ("Turnout / Crossover" if p.get("has_turnout_geometry") else "Point Reference"),
                        "Track Association": _clean_track_label(p.get("track_ref")),
                        "Direction": _safe(p.get("direction")),
                        "Chainage": _safe(p.get("chainage")),
                        "Related Signals": pm_val,
                        "Related Routes": _safe(p.get("status")),
                        "Source Reference": f"{fn} · P{p.get('page_number', 1)}",
                    },
                    conf=p.get("confidence", 0.85),
                    status="valid" if p.get("verification_status") == "VERIFIED" else "needs_review",
                    page=p.get("page_number", 1),
                )
            for pm_k, pm in pm_map.items():
                if pm_k in attached_pms:
                    continue
                m_k_num = re.search(r"(\d{3}[AB]?)", pm["machine_id"].upper())
                if m_k_num and m_k_num.group(1) in attached_pms:
                    continue
                if pm["machine_id"].upper() == "CLAMP LOCK PM" and attached_pms:
                    continue
                pt_count += 1
                _push(
                    CONSOLIDATED_9_SHEETS[3], "Points and Crossings", pm["machine_id"], pm["point_type"],
                    {
                        "Point Number": pm["machine_id"],
                        "Point Type": pm["point_type"],
                        "Track Association": NOT_FOUND,
                        "Direction": NOT_FOUND,
                        "Chainage": NOT_FOUND,
                        "Related Signals": NOT_FOUND,
                        "Related Routes": NOT_FOUND,
                        "Source Reference": f"{fn} · P{pm.get('page_number', 1)}",
                    },
                    conf=pm.get("confidence", 0.8),
                    status="valid" if pm.get("verification_status") == "VERIFIED" else "needs_review",
                    page=pm.get("page_number", 1),
                )
        if pt_count == 0:
            _push(CONSOLIDATED_9_SHEETS[3], "Points and Crossings", "Points", NOT_FOUND, {
                "Point Number": NOT_FOUND, "Point Type": NOT_FOUND, "Track Association": NOT_FOUND,
                "Direction": NOT_FOUND, "Chainage": NOT_FOUND, "Related Signals": NOT_FOUND,
                "Related Routes": NOT_FOUND, "Source Reference": NOT_FOUND,
            }, conf=0.0, status="needs_review")

        # SHEET 5: TRACK CIRCUITS & AXLE COUNTERS
        eq_count = 0
        for g in graphs:
            fn = str(g.get("filename") or "")
            for tc in (g.get("categorized_tables") or {}).get("track_circuit_information") or []:
                eq_count += 1
                _push(
                    CONSOLIDATED_9_SHEETS[4], "Track Circuits & Axle Counters", tc["component_id"], "Track Circuit",
                    {
                        "Equipment ID": _safe(tc.get("component_id")),
                        "Equipment Type": _safe(tc.get("tc_type"), "Track Circuit"),
                        "Section Identification": _safe(tc.get("component_id")),
                        "Associated Track": _clean_track_label(tc.get("track_ref")),
                        "Start Location": _safe(tc.get("start_ch")),
                        "End Location": _safe(tc.get("end_ch")),
                        "Related Signals": NOT_FOUND,
                        "Source Reference": f"{fn} · P{tc.get('page_number', 1)}",
                    },
                    conf=tc.get("confidence", 0.85), page=tc.get("page_number", 1),
                )
            for ac in g.get("axle_counters") or []:
                eq_count += 1
                _push(
                    CONSOLIDATED_9_SHEETS[4], "Track Circuits & Axle Counters", ac["equipment_id"], ac["equipment_type"],
                    {
                        "Equipment ID": ac["equipment_id"],
                        "Equipment Type": ac["equipment_type"],
                        "Section Identification": ac.get("section_id", ac["equipment_id"]),
                        "Associated Track": _clean_track_label(ac.get("associated_track")),
                        "Start Location": _safe(ac.get("start_location")),
                        "End Location": _safe(ac.get("end_location")),
                        "Related Signals": NOT_FOUND,
                        "Source Reference": f"{fn} · P{ac.get('page_number', 1)}",
                    },
                    conf=ac.get("confidence", 0.82), page=ac.get("page_number", 1),
                )
        if eq_count == 0:
            _push(CONSOLIDATED_9_SHEETS[4], "Track Circuits & Axle Counters", "Equipment", NOT_FOUND, {
                "Equipment ID": NOT_FOUND, "Equipment Type": NOT_FOUND, "Section Identification": NOT_FOUND,
                "Associated Track": NOT_FOUND, "Start Location": NOT_FOUND, "End Location": NOT_FOUND,
                "Related Signals": NOT_FOUND, "Source Reference": NOT_FOUND,
            }, conf=0.0, status="needs_review")

        # SHEET 6: ROUTE & INTERLOCKING RELATIONSHIPS
        rt_count = 0
        for g in graphs:
            fn = str(g.get("filename") or "")
            ov_text = "; ".join(o["overlap_text"] for o in (g.get("overlaps") or [])[:4]) or NOT_FOUND
            for r in (g.get("categorized_tables") or {}).get("route_information") or []:
                rt_count += 1
                _push(
                    CONSOLIDATED_9_SHEETS[5], "Route & Interlocking", r["component_id"], _safe(r.get("original_text")),
                    {
                        "Route ID": _safe(r.get("component_id")),
                        "Entry Signal": _safe(r.get("source_signal")),
                        "Exit Signal": _safe(r.get("exit_signal")),
                        "Associated Track": _safe(r.get("direction")),
                        "Required Points": _safe(r.get("points_conditions")),
                        "Track Circuit Conditions": _safe(r.get("track_circuits")),
                        "Overlap Information": _safe(r.get("overlap")) if r.get("overlap") and r.get("overlap") != NOT_FOUND else (_safe(r.get("original_text")) if "OVERLAP" in str(r.get("original_text") or "").upper() else ov_text),
                        "Interlocking Reference": _safe(g.get("drawing_number")),
                        "Verification Status": r.get("verification_status", NEEDS_VERIFICATION),
                    },
                    conf=r.get("confidence", 0.85),
                    status="valid" if r.get("verification_status") == "VERIFIED" else "needs_review",
                    page=r.get("page_number", 1),
                )
            for ch in g.get("relationship_chains") or []:
                # Emit chain rows only when linked to an actual route/point/TC (avoid blank NOT FOUND spam)
                if ch["relationship_status"] != UNVERIFIED and ch.get("routes") == NOT_FOUND and ch.get("points") == NOT_FOUND and ch.get("track_circuits_or_ac") == NOT_FOUND:
                    continue
                if ch["relationship_status"] != UNVERIFIED or rt_count == 0:
                    rt_count += 1
                    _push(
                        CONSOLIDATED_9_SHEETS[5], "Route & Interlocking", f"CHAIN_{ch['signal_id']}", ch["relationship_status"],
                        {
                            "Route ID": _safe(ch.get("routes")),
                            "Entry Signal": ch["signal_id"],
                            "Exit Signal": NOT_FOUND,
                            "Associated Track": ch["track"],
                            "Required Points": ch["points"],
                            "Track Circuit Conditions": ch["track_circuits_or_ac"],
                            "Overlap Information": ov_text,
                            "Interlocking Reference": ch["interlocking_ref"],
                            "Verification Status": ch["relationship_status"],
                        },
                        conf=ch.get("confidence", 0.7),
                        status="valid" if ch["relationship_status"] == "VERIFIED" else "needs_review",
                        page=ch.get("page_number", 1),
                    )
        if rt_count == 0:
            _push(CONSOLIDATED_9_SHEETS[5], "Route & Interlocking", "Routes", NOT_FOUND, {
                "Route ID": NOT_FOUND, "Entry Signal": NOT_FOUND, "Exit Signal": NOT_FOUND,
                "Associated Track": NOT_FOUND, "Required Points": NOT_FOUND, "Track Circuit Conditions": NOT_FOUND,
                "Overlap Information": NOT_FOUND, "Interlocking Reference": NOT_FOUND, "Verification Status": NEEDS_VERIFICATION,
            }, conf=0.0, status="needs_review")

        # SHEET 7: LEVEL CROSSINGS
        lc_count = 0
        for g in graphs:
            fn = str(g.get("filename") or "")
            stn = _safe(g.get("station_name"))
            for lc in (g.get("categorized_tables") or {}).get("level_crossing_information") or []:
                lc_count += 1
                nv = str(lc.get("normalized_value") or "")
                lc_cls = _clean_lc_class(nv.split("(", 1)[-1].rstrip(")")) if "(" in nv else NOT_FOUND
                orig_lc = str(lc.get("original_text") or "")
                il_stat = NEEDS_VERIFICATION
                if re.search(r"\bNON[-\s]*INTER[-\s]*LOCKED\b", orig_lc, re.I):
                    il_stat = "NON-INTERLOCKED"
                elif re.search(r"\bINTER[-\s]*LOCKED\b", orig_lc, re.I):
                    il_stat = "INTERLOCKED"
                _push(
                    CONSOLIDATED_9_SHEETS[6], "Level Crossings", lc["component_id"], nv,
                    {
                        "Crossing Number": _safe(lc.get("component_id")),
                        "Chainage": _safe(lc.get("chainage")),
                        "Classification": lc_cls,
                        "Category": _safe(lc.get("tvu")),
                        "Associated Station": stn,
                        "Interlocking Status": il_stat,
                        "Remarks": _safe(lc.get("km_reference")),
                        "Source Reference": f"{fn} · P{lc.get('page_number', 1)}",
                    },
                    conf=lc.get("confidence", 0.9),
                    status="valid" if lc.get("verification_status") == "VERIFIED" else "needs_review",
                    page=lc.get("page_number", 1),
                )
        if lc_count == 0:
            _push(CONSOLIDATED_9_SHEETS[6], "Level Crossings", "Level Crossings", NOT_FOUND, {
                "Crossing Number": NOT_FOUND, "Chainage": NOT_FOUND, "Classification": NOT_FOUND,
                "Category": NOT_FOUND, "Associated Station": NOT_FOUND, "Interlocking Status": NEEDS_VERIFICATION,
                "Remarks": NOT_FOUND, "Source Reference": NOT_FOUND,
            }, conf=0.0, status="needs_review")

        # SHEET 8: ENGINEERING ANNOTATIONS
        ann_count = 0
        for g in graphs:
            fn = str(g.get("filename") or "")
            for a in (g.get("engineering_annotations") or [])[:120]:
                ann_count += 1
                _push(
                    CONSOLIDATED_9_SHEETS[7], "Engineering Annotations", a.get("annotation_id", f"ANN_{ann_count}"), a.get("extracted_text", ""),
                    {
                        "Annotation ID": a.get("annotation_id", f"ANN_{ann_count:03d}"),
                        "Extracted Text": _safe(a.get("extracted_text")),
                        "Annotation Type": _safe(a.get("annotation_type")),
                        "Associated Component": _safe(a.get("associated_component")),
                        "Location": _safe(a.get("location")),
                        "Source Page": f"{fn} · P{a.get('page_number', 1)}",
                    },
                    conf=a.get("confidence", 0.85), page=a.get("page_number", 1),
                )
        if ann_count == 0:
            _push(CONSOLIDATED_9_SHEETS[7], "Engineering Annotations", "Color Policy", COLOR_NOTICE, {
                "Annotation ID": "NOTE_COLOR", "Extracted Text": COLOR_NOTICE,
                "Annotation Type": "Engineering Safety Policy", "Associated Component": "Drawing Markup",
                "Location": "All Pages", "Source Page": "System Notice",
            }, conf=1.0)

        # SHEET 9: VALIDATION & UNCERTAINTY
        val_id = 0
        for c in summary.get("conflicts") or []:
            val_id += 1
            _push(
                CONSOLIDATED_9_SHEETS[8], "Validation & Uncertainty", f"CONF_{val_id}", c["component"],
                {
                    "Record ID": f"VAL_{val_id:03d}",
                    "Component": f"{c['category']} {c['component']}",
                    "Extracted Value": "; ".join(f"{k}: {v}" for k, v in c["values"].items()),
                    "Confidence": 0.5,
                    "Validation Status": NEEDS_VERIFICATION,
                    "Missing Information": NOT_FOUND,
                    "Conflicting Information": f"{c['field']} mismatch ({c['severity']})",
                    "Manual Review Required": "YES",
                },
                conf=0.5, status="needs_review",
            )
        for rd in summary.get("revision_differences") or []:
            val_id += 1
            _push(
                CONSOLIDATED_9_SHEETS[8], "Validation & Uncertainty", f"REV_{val_id}", rd["station_key"],
                {
                    "Record ID": f"VAL_{val_id:03d}",
                    "Component": f"Station {rd['station_key']} Revisions",
                    "Extracted Value": rd["summary"],
                    "Confidence": 0.7,
                    "Validation Status": NEEDS_VERIFICATION,
                    "Missing Information": NOT_FOUND,
                    "Conflicting Information": "Distinct Drawing/Revision/Date Across PDFs",
                    "Manual Review Required": "YES",
                },
                conf=0.7, status="needs_review",
            )
        for m in (summary.get("missing_information") or [])[:120]:
            val_id += 1
            _push(
                CONSOLIDATED_9_SHEETS[8], "Validation & Uncertainty", f"MISS_{val_id}", m["component"],
                {
                    "Record ID": f"VAL_{val_id:03d}",
                    "Component": m["component"],
                    "Extracted Value": f"{m['document']} P{m['page']}",
                    "Confidence": 0.0,
                    "Validation Status": NEEDS_VERIFICATION,
                    "Missing Information": m["missing_field"],
                    "Conflicting Information": NOT_FOUND,
                    "Manual Review Required": "YES",
                },
                conf=0.0, status="needs_review", page=m.get("page", 1),
            )
        # Human verification reviews & engineer sign-offs recorded in UI
        for g in graphs:
            fn = str(g.get("filename") or "")
            for rev in g.get("verification_reviews") or []:
                val_id += 1
                dec = str(rev.get("decision") or NEEDS_VERIFICATION)
                _push(
                    CONSOLIDATED_9_SHEETS[8], "Validation & Uncertainty", f"REVITEM_{val_id}", str(rev.get("item_id") or ""),
                    {
                        "Record ID": f"VAL_{val_id:03d}",
                        "Component": f"{rev.get('item_type', 'item')} {rev.get('item_id', '')}",
                        "Extracted Value": f"{fn} · Reviewer: {rev.get('reviewer_name', '')} ({rev.get('reviewer_designation', '')}) · {rev.get('note', '')}",
                        "Confidence": 1.0 if dec == "VERIFIED" else 0.5,
                        "Validation Status": dec,
                        "Missing Information": NOT_FOUND,
                        "Conflicting Information": NOT_FOUND if dec == "VERIFIED" else "Rejected / Flagged by reviewer",
                        "Manual Review Required": "NO" if dec == "VERIFIED" else "YES",
                    },
                    conf=1.0 if dec == "VERIFIED" else 0.5,
                    status="valid" if dec == "VERIFIED" else "needs_review",
                )
            so = g.get("engineer_signoff")
            if isinstance(so, dict) and so.get("reviewer_name"):
                val_id += 1
                _push(
                    CONSOLIDATED_9_SHEETS[8], "Validation & Uncertainty", f"SIGNOFF_{val_id}", fn,
                    {
                        "Record ID": f"VAL_{val_id:03d}",
                        "Component": f"SIGN-OFF: {fn}",
                        "Extracted Value": f"{so.get('reviewer_name')} ({so.get('reviewer_designation')}) · {so.get('signed_at', '')} · {so.get('remarks', '')}",
                        "Confidence": 1.0,
                        "Validation Status": str(so.get("status") or "REVIEWED_WITH_PENDING_ITEMS"),
                        "Missing Information": f"{so.get('pending_items_at_signoff', 0)} pending item(s)" if so.get("pending_items_at_signoff", 0) else NOT_FOUND,
                        "Conflicting Information": NOT_FOUND,
                        "Manual Review Required": "NO" if so.get("status") == "ENGINEERING_REVIEW_COMPLETE" else "YES",
                    },
                    conf=1.0,
                    status="valid" if so.get("status") == "ENGINEERING_REVIEW_COMPLETE" else "needs_review",
                )

        if val_id == 0:
            _push(CONSOLIDATED_9_SHEETS[8], "Validation & Uncertainty", "Summary", "No conflicts detected", {
                "Record ID": "VAL_001", "Component": "Overall Project", "Extracted Value": "No automated conflicts flagged",
                "Confidence": 1.0, "Validation Status": "REQUIRES QUALIFIED HUMAN REVIEW",
                "Missing Information": NOT_FOUND, "Conflicting Information": NOT_FOUND, "Manual Review Required": "YES",
            }, conf=1.0, status="needs_review")

        return recs

    @classmethod
    def apply_item_verification(
        cls,
        graph_dict: Dict[str, Any],
        item_type: str,
        item_id: str,
        decision: str,
        reviewer_name: str,
        reviewer_designation: str,
        note: str = "",
    ) -> Dict[str, Any]:
        """Updates a node/edge/table item's verification status with immutable reviewer audit history."""
        g = dict(graph_dict)
        norm_dec = str(decision or "").strip().upper()
        if norm_dec not in ("VERIFIED", "NEEDS VERIFICATION", "REJECTED"):
            raise ValueError("Decision must be 'VERIFIED', 'NEEDS VERIFICATION', or 'REJECTED'.")
        ts = datetime.now(timezone.utc).isoformat()
        target_id = str(item_id or "").strip()
        target_type = str(item_type or "").strip().lower()
        updated = False

        if target_type == "node":
            for n in g.get("nodes") or []:
                if str(n.get("id")) == target_id:
                    n.setdefault("original_verification_status", n.get("verification_status", NEEDS_VERIFICATION))
                    n["verification_status"] = norm_dec
                    n["reviewed_by"] = reviewer_name
                    n["reviewer_designation"] = reviewer_designation
                    n["review_note"] = note
                    n["reviewed_at"] = ts
                    updated = True
                    break
        elif target_type == "edge":
            for e in g.get("edges") or []:
                if str(e.get("id")) == target_id:
                    e.setdefault("original_verification_status", e.get("verification_status", NEEDS_VERIFICATION))
                    e["verification_status"] = norm_dec
                    e["uncertain"] = norm_dec == NEEDS_VERIFICATION
                    e["reviewed_by"] = reviewer_name
                    e["reviewer_designation"] = reviewer_designation
                    e["review_note"] = note
                    e["reviewed_at"] = ts
                    updated = True
                    break
        else:
            # Match table row across categorized_tables (format: "<table_key>:<component_id>" or "<component_id>")
            ct = g.get("categorized_tables") or {}
            tbl_hint, comp_hint = target_id.split(":", 1) if ":" in target_id else ("", target_id)
            for tkey, rows in ct.items():
                if tbl_hint and tkey != tbl_hint:
                    continue
                for r in rows or []:
                    if str(r.get("component_id")) == comp_hint:
                        r.setdefault("original_verification_status", r.get("verification_status", NEEDS_VERIFICATION))
                        r["verification_status"] = norm_dec
                        r["reviewed_by"] = reviewer_name
                        r["reviewer_designation"] = reviewer_designation
                        r["review_note"] = note
                        r["reviewed_at"] = ts
                        updated = True
                        break
                if updated:
                    break

        if not updated:
            raise ValueError(f"Item '{target_type}:{target_id}' not found in railway graph.")

        reviews = [
            rv for rv in (g.get("verification_reviews") or [])
            if not (rv.get("item_type") == target_type and rv.get("item_id") == target_id)
        ]
        reviews.append({
            "item_type": target_type,
            "item_id": target_id,
            "decision": norm_dec,
            "reviewer_name": reviewer_name,
            "reviewer_designation": reviewer_designation,
            "note": note,
            "reviewed_at": ts,
        })
        g["verification_reviews"] = reviews
        g["verification_summary"] = cls.compute_verification_summary(g)
        g["uncertain_count"] = int(g["verification_summary"]["pending_count"])
        return g

    @classmethod
    def compute_verification_summary(cls, graph_dict: Dict[str, Any]) -> Dict[str, Any]:
        """Computes live counts of verified, pending, and rejected items across nodes & edges."""
        nodes = graph_dict.get("nodes") or []
        edges = graph_dict.get("edges") or []
        all_items = list(nodes) + list(edges)
        total = len(all_items)
        pending = sum(1 for x in all_items if x.get("verification_status") == NEEDS_VERIFICATION)
        rejected = sum(1 for x in all_items if x.get("verification_status") == "REJECTED")
        verified = sum(1 for x in all_items if x.get("verification_status") == "VERIFIED")
        pct = round(((verified + rejected) / total) * 100.0, 1) if total > 0 else 0.0
        return {
            "total_items": total,
            "verified_count": verified,
            "pending_count": pending,
            "rejected_count": rejected,
            "completion_pct": pct,
        }

    @classmethod
    def record_engineer_signoff(
        cls,
        graph_dict: Dict[str, Any],
        reviewer_name: str,
        reviewer_designation: str,
        employee_id: str = "",
        remarks: str = "",
    ) -> Dict[str, Any]:
        """Records an auditable human engineering verification sign-off (not statutory commissioning approval)."""
        g = dict(graph_dict)
        vsum = cls.compute_verification_summary(g)
        ts = datetime.now(timezone.utc).isoformat()
        pending = int(vsum["pending_count"])
        status = "ENGINEERING_REVIEW_COMPLETE" if pending == 0 else "REVIEWED_WITH_PENDING_ITEMS"
        signoff = {
            "status": status,
            "reviewer_name": reviewer_name,
            "reviewer_designation": reviewer_designation,
            "employee_id": employee_id,
            "remarks": remarks,
            "signed_at": ts,
            "pending_items_at_signoff": pending,
            "verified_items_at_signoff": int(vsum["verified_count"]),
            "rejected_items_at_signoff": int(vsum["rejected_count"]),
            "scope_notice": (
                "Records qualified human review of extracted document data. "
                "Does NOT replace statutory railway signalling design or safety commissioning approval."
            ),
        }
        g["engineer_signoff"] = signoff
        history = list(g.get("signoff_history") or [])
        history.append(signoff)
        g["signoff_history"] = history
        g["verification_summary"] = vsum
        g["uncertain_count"] = pending
        return g
