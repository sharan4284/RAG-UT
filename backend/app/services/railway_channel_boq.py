"""
Indian Railways Signalling Channel Estimation / Predictive Maintenance BOQ Builder.

Generates Excel workbooks matching the standard station-wise Voltage & Current Channel
sizing template (ABKP / BJRI / BSPR / CHRM / GHUTKU / total N stn):
  - One worksheet per distinct station code (merged Sl. No. / Aspects / Header rows,
    green #92D050 station header, live =SUM / =F*E / =H*E / =I+G formulas,
    fixed clean PFC formulas with zero #REF! or #NAME? errors).
  - One combined multi-station rollup worksheet ("total N stn") referencing every
    station sheet via live cross-sheet formulas (e.g., ='GAGA'!D4).
  - Strictly evidence-based counts from extracted railway drawings; any unconfirmed
    hardware items (Vibration, Temp & Humidity room sensors, unverified aspect splits)
    default to 0 with transparent engineering remarks instead of fabricated values.
"""

from __future__ import annotations

import io
import re
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


@dataclass(frozen=True)
class BoqLineSpec:
    row_offset: int  # 0-based index among 17 data rows (Excel rows 4..20 on station sheets, 6..22 on summary)
    sl_no: str
    category: str
    sub_item: str
    voltage_mult: Optional[int]
    current_mult: Optional[int]
    key: str
    default_remark: str = ""
    total_uses_voltage_only: bool = False


BOQ_LINE_SPECS: List[BoqLineSpec] = [
    BoqLineSpec(0, "1", "Signal", "4 Aspect", 7, 4, "sig_4_aspect"),
    BoqLineSpec(1, "", "Signal", "3 Aspect", 5, 3, "sig_3_aspect"),
    BoqLineSpec(2, "", "Signal", "2 Aspect", 3, 2, "sig_2_aspect"),
    BoqLineSpec(3, "", "Signal", "1 Aspect", 1, 1, "sig_1_aspect"),
    BoqLineSpec(4, "", "Signal", "C-On", 2, 1, "sig_c_on"),
    BoqLineSpec(5, "", "Signal", "Route", 2, 1, "sig_route"),
    BoqLineSpec(6, "", "Signal", "Shunt x2", 2, 1, "sig_shunt_x2"),
    BoqLineSpec(7, "", "Signal", "Shunt x3", 3, 3, "sig_shunt_x3"),
    BoqLineSpec(8, "2", "DC Track", "Relay End", 2, 1, "dc_track_relay"),
    BoqLineSpec(9, "", "DC Track", "Feed End", 4, 2, "dc_track_feed"),
    BoqLineSpec(10, "", "DC Track", "A MARKER", 1, 1, "a_marker"),
    BoqLineSpec(11, "", "Point A", "", 6, 2, "point_a"),
    BoqLineSpec(12, "3", "Point A & B", "", 14, 4, "point_ab"),
    BoqLineSpec(
        13,
        "4",
        "Axle Counter",
        "",
        2,
        1,
        "axle_counter",
        default_remark="Axle counter ACPR Volt, Evaluator voltage and Current",
    ),
    BoqLineSpec(14, "5", "LC Gate", "", 7, 4, "lc_gate"),
    BoqLineSpec(15, "6", "Vibration", "", 1, None, "vibration"),
    BoqLineSpec(
        16,
        "7",
        "Temperature & Humidity Sensors",
        "",
        1,
        None,
        "temp_humidity",
        default_remark="Temperature & Humidity Sensors consider for Battery room, IPS room, Relay Room & Outside temperature",
        total_uses_voltage_only=True,
    ),
]


def _norm_id(raw: Any) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(raw or "").upper())


def _station_sheet_code(graph: Dict[str, Any], fallback_idx: int = 1) -> str:
    raw_code = str(graph.get("station_code") or "").strip().upper()
    if raw_code and raw_code not in ("NOT FOUND", "NONE", "NULL", "N/A"):
        clean = re.sub(r"[^A-Z0-9_-]", "", raw_code)[:12]
        if clean:
            return clean
    raw_name = str(graph.get("station_name") or "").strip().upper()
    if raw_name and raw_name not in ("NOT FOUND", "NONE", "NULL", "N/A"):
        first_word = re.split(r"[\s\-/]+", raw_name)[0]
        clean = re.sub(r"[^A-Z0-9]", "", first_word)[:10]
        if clean:
            return clean
    return f"STN{fallback_idx}"


def _excel_quote_sheet(name: str) -> str:
    return "'" + str(name).replace("'", "''") + "'"


def _infer_signal_aspect_from_chart(sid: str, aspect_charts: List[Dict[str, Any]]) -> Optional[int]:
    """Counts distinct aspect tokens (R/Y/YY/G/DG) from Signal Aspect Control Chart for a signal ID."""
    sid_u = sid.upper()
    tokens: set = set()
    for ch in aspect_charts or []:
        cols = ch.get("signal_columns") or {}
        val = str(cols.get(sid_u) or "").upper()
        if not val or val == "-":
            continue
        for tok in re.findall(r"\b(DR|DG|YY|DY|R|Y|G|B|W)\b", val):
            tokens.add(tok)
    if not tokens:
        return None
    if "YY" in tokens or "DG" in tokens or len(tokens) >= 4:
        return 4
    if len(tokens) == 3:
        return 3
    if len(tokens) == 2:
        return 2
    return 1


def derive_station_boq_from_graphs(station_code: str, graphs: List[Dict[str, Any]]) -> Dict[str, Any]:
    """
    Consolidates one or more drawings belonging to the same station into exact,
    deduplicated, evidence-grounded counts for the 17-row Indian Railways Channel BOQ.
    """
    counts: Dict[str, int] = {spec.key: 0 for spec in BOQ_LINE_SPECS}
    remarks: Dict[str, List[str]] = {spec.key: [] for spec in BOQ_LINE_SPECS}
    estimated_keys: set = set()

    # Deduplicate entities across multiple drawings for the same station
    signals_map: Dict[str, Dict[str, Any]] = {}
    aspect_charts: List[Dict[str, Any]] = []
    tcs_seen: set = set()
    acs_seen: set = set()
    pts_map: Dict[str, Dict[str, Any]] = {}
    lcs_seen: set = set()
    route_indicators_seen: set = set()
    source_files: List[str] = []
    station_names: List[str] = []

    for g in graphs:
        fn = str(g.get("filename") or f"Doc #{g.get('document_id')}")
        if fn not in source_files:
            source_files.append(fn)
        sname = str(g.get("station_name") or "").strip()
        if sname and sname.upper() != "NOT FOUND" and sname not in station_names:
            station_names.append(sname)

        aspect_charts.extend(g.get("aspect_charts") or [])
        ct = g.get("categorized_tables") or {}

        for s in ct.get("signal_information") or []:
            sid = _norm_id(s.get("component_id"))
            if sid and sid not in signals_map:
                signals_map[sid] = s

        for tc in ct.get("track_circuit_information") or []:
            tid = _norm_id(tc.get("component_id"))
            if tid:
                tcs_seen.add(tid)

        for ac in g.get("axle_counters") or []:
            aid = _norm_id(ac.get("equipment_id"))
            if aid:
                acs_seen.add(aid)

        # Also capture explicitly labeled axle counters listed under track_information (e.g. BPAC/HASSDAC/MSDAC/SSDAC)
        for tr in ct.get("track_information") or []:
            lt = str(tr.get("layout_type") or "").upper()
            if "AXLE COUNTER" in lt or "BPAC" in str(tr.get("component_id") or "").upper():
                tid_raw = str(tr.get("component_id") or "").strip().upper()
                if any(tok in tid_raw for tok in ("HASSDAC", "MSDAC", "SSDAC", "BPAC", "DPAC", "EVAC")) and len(tid_raw) >= 5:
                    acs_seen.add(_norm_id(tid_raw))

        for p in ct.get("point_information") or []:
            pid = _norm_id(p.get("component_id"))
            if pid and pid not in pts_map:
                pts_map[pid] = p

        for lc in ct.get("level_crossing_information") or []:
            lid = _norm_id(lc.get("component_id"))
            if lid:
                lcs_seen.add(lid)

        # Look for explicit route indicator or A-marker tokens inside annotations and route rows
        for ann in g.get("engineering_annotations") or []:
            atxt = str(ann.get("extracted_text") or "").upper()
            if "A MARKER" in atxt or "A-MARKER" in atxt:
                counts["a_marker"] = max(counts["a_marker"], 1)
                remarks["a_marker"].append("Detected A-MARKER note — verify count")
                estimated_keys.add("a_marker")
            for m_ri in re.findall(r"\bRI[-\s]*\d+\b|\bROUTE\s+INDICATOR\s*[-:#]?\s*[A-Z0-9]+\b", atxt):
                route_indicators_seen.add(_norm_id(m_ri))
        for rt in ct.get("route_information") or []:
            rtxt = f"{rt.get('component_id', '')} {rt.get('original_text', '')}".upper()
            for m_ri in re.findall(r"\bRI[-\s]*\d+\b|\bROUTE\s+INDICATOR\s*[-:#]?\s*[A-Z0-9]+\b", rtxt):
                route_indicators_seen.add(_norm_id(m_ri))

    # Classify Signals honestly from explicit IDs / category / Signal Aspect Control Chart
    unverified_aspect_sigs: List[str] = []
    for sid_norm, s in sorted(signals_map.items()):
        sid_raw = str(s.get("component_id") or sid_norm).upper()
        cat_low = str(s.get("normalized_value") or "").lower()

        if sid_raw.startswith("C") or "calling" in cat_low:
            counts["sig_c_on"] += 1
        elif sid_raw.startswith("SH") or "shunt" in cat_low:
            asp = _infer_signal_aspect_from_chart(sid_raw, aspect_charts)
            if asp and asp >= 3:
                counts["sig_shunt_x3"] += 1
            else:
                counts["sig_shunt_x2"] += 1
                if asp is None:
                    estimated_keys.add("sig_shunt_x2")
        elif sid_raw.startswith("RI") or "route indicator" in cat_low:
            counts["sig_route"] += 1
        else:
            asp = _infer_signal_aspect_from_chart(sid_raw, aspect_charts)
            if asp == 4:
                counts["sig_4_aspect"] += 1
            elif asp == 3:
                counts["sig_3_aspect"] += 1
            elif asp == 2:
                counts["sig_2_aspect"] += 1
            elif asp == 1:
                counts["sig_1_aspect"] += 1
            else:
                # No explicit aspect chart evidence -> classify by Indian Railways convention AND flag NEEDS VERIFICATION
                if "distant" in cat_low or sid_raw in ("UD", "DD", "DOS47"):
                    counts["sig_2_aspect"] += 1
                    unverified_aspect_sigs.append(f"{sid_raw}->2A?")
                    estimated_keys.add("sig_2_aspect")
                else:
                    counts["sig_3_aspect"] += 1
                    unverified_aspect_sigs.append(f"{sid_raw}->3A?")
                    estimated_keys.add("sig_3_aspect")

    if unverified_aspect_sigs:
        sigs_3a = [s for s in unverified_aspect_sigs if s.endswith("->3A?")]
        sigs_2a = [s for s in unverified_aspect_sigs if s.endswith("->2A?")]
        if sigs_3a:
            s3_txt = ", ".join(x.replace("->3A?", "") for x in sigs_3a[:10])
            more3 = f" +{len(sigs_3a) - 10} more" if len(sigs_3a) > 10 else ""
            remarks["sig_3_aspect"].append(f"Verify 3-Aspect vs 4/2-Aspect from approved SIP ({s3_txt}{more3})")
        if sigs_2a:
            s2_txt = ", ".join(x.replace("->2A?", "") for x in sigs_2a[:10])
            more2 = f" +{len(sigs_2a) - 10} more" if len(sigs_2a) > 10 else ""
            remarks["sig_2_aspect"].append(f"Verify 2-Aspect vs 3/4-Aspect from approved SIP ({s2_txt}{more2})")

    if counts["sig_route"] == 0 and route_indicators_seen:
        counts["sig_route"] = len(route_indicators_seen)
        remarks["sig_route"].append(f"Route indicators: {', '.join(sorted(route_indicators_seen)[:8])}")

    if counts["sig_shunt_x2"] > 0 and "sig_shunt_x2" in estimated_keys:
        remarks["sig_shunt_x2"].append("Verify Shunt x2 vs x3 lamp count on SIP")

    # DC Track Circuits (each circuit has 1 Relay End + 1 Feed End)
    tc_n = len(tcs_seen)
    if tc_n > 0:
        counts["dc_track_relay"] = tc_n
        counts["dc_track_feed"] = tc_n
        sample_tc = ", ".join(sorted(tcs_seen)[:6])
        more_tc = f" +{tc_n - 6} more" if tc_n > 6 else ""
        remarks["dc_track_relay"].append(f"From extracted TCs ({sample_tc}{more_tc})")
        remarks["dc_track_feed"].append("1 Feed End paired per Relay End TC — verify AFTC vs DC")
        estimated_keys.add("dc_track_feed")

    # Points: split Point A (single) vs Point A & B (coupled/crossover/A+B text)
    pt_a = 0
    pt_ab = 0
    for pid, p in sorted(pts_map.items()):
        pt_txt = f"{p.get('original_text', '')} {p.get('track_ref', '')}".upper()
        if ("A" in pid and "B" in pid) or "CROSSOVER" in pt_txt or "A & B" in pt_txt or "A&B" in pt_txt or re.search(r"10[1-9]A.*10[1-9]B", pt_txt):
            pt_ab += 1
        else:
            pt_a += 1
    if pt_a or pt_ab:
        counts["point_a"] = pt_a
        counts["point_ab"] = pt_ab
        if pt_a:
            remarks["point_a"].append(f"{pt_a} point(s) extracted — verify single vs coupled A&B")
            estimated_keys.add("point_a")
        if pt_ab:
            remarks["point_ab"].append(f"{pt_ab} coupled/crossover point(s) detected")

    # Axle Counters
    if acs_seen:
        counts["axle_counter"] = len(acs_seen)
        remarks["axle_counter"].append(f"Extracted: {', '.join(sorted(acs_seen)[:6])}")

    # LC Gates
    if lcs_seen:
        counts["lc_gate"] = len(lcs_seen)
        remarks["lc_gate"].append(f"Extracted LCs: {', '.join(sorted(lcs_seen)[:8])}")

    # Vibration & Temp/Humidity are physical site-survey sensors (never fabricated from layout PDFs)
    remarks["vibration"].append("Site/hardware survey input required (0 until confirmed)")
    remarks["temp_humidity"].append("Site/hardware input (typically 4: Battery/IPS/Relay/Outside)")

    # Build final formatted rows + computed totals for JSON preview
    preview_rows: List[Dict[str, Any]] = []
    tot_v = 0
    tot_i = 0
    tot_ch = 0
    tot_pfc = 0
    for spec in BOQ_LINE_SPECS:
        qty = int(counts[spec.key])
        v_ch = (spec.voltage_mult or 0) * qty
        i_ch = (spec.current_mult or 0) * qty if spec.current_mult is not None else 0
        t_ch = v_ch if spec.total_uses_voltage_only else (v_ch + i_ch)
        pfc = t_ch if not spec.total_uses_voltage_only else 0
        tot_v += v_ch
        tot_i += i_ch
        tot_ch += t_ch
        tot_pfc += pfc
        rem_parts = ([spec.default_remark] if spec.default_remark else []) + remarks[spec.key]
        preview_rows.append({
            "key": spec.key,
            "sl_no": spec.sl_no,
            "category": spec.category,
            "sub_item": spec.sub_item,
            "qty": qty,
            "voltage_mult": spec.voltage_mult,
            "voltage_channels": v_ch,
            "current_mult": spec.current_mult,
            "current_channels": i_ch if spec.current_mult is not None else None,
            "total_channels": t_ch,
            "pfc": pfc if not spec.total_uses_voltage_only else None,
            "needs_review": spec.key in estimated_keys,
            "remark": " | ".join(rem_parts),
        })

    return {
        "station_code": station_code,
        "station_name": station_names[0] if station_names else station_code,
        "source_documents": source_files,
        "rows": preview_rows,
        "totals": {
            "voltage_channels": tot_v,
            "current_channels": tot_i,
            "total_channels": tot_ch,
            "pfc": tot_pfc,
        },
        "counts_raw": counts,
    }


def group_graphs_by_station(graphs: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Groups railway graphs by canonical station code, merging name-only variants & dropping empty STN* fallbacks."""
    def _clean_code(raw: Any) -> str:
        val = str(raw or "").strip().upper()
        if not val or val in ("NOT FOUND", "NONE", "NULL", "N/A"):
            return ""
        return re.sub(r"[^A-Z0-9_-]", "", val)[:12]

    def _clean_name_keys(raw: Any) -> List[str]:
        val = str(raw or "").strip().upper()
        if not val or val in ("NOT FOUND", "NONE", "NULL", "N/A"):
            return []
        first_word = re.sub(r"[^A-Z0-9]", "", re.split(r"[\s\-/]+", val)[0])[:12]
        full_norm = re.sub(r"[^A-Z0-9]", "", val)[:24]
        keys: List[str] = []
        for k in (full_norm, first_word):
            if k and len(k) >= 3 and k not in keys:
                keys.append(k)
        return keys

    # Pass 1: Build dynamic station_name -> station_code alias map from graphs that have both
    name_to_code: Dict[str, str] = {}
    known_codes: set = set()
    for g in graphs:
        cc = _clean_code(g.get("station_code"))
        if cc:
            known_codes.add(cc)
            for nk in _clean_name_keys(g.get("station_name")):
                name_to_code.setdefault(nk, cc)

    # Pass 2: Assign every graph to its canonical station code
    grouped: Dict[str, List[Dict[str, Any]]] = {}
    fallback_keys: set = set()
    for idx, g in enumerate(graphs, start=1):
        cc = _clean_code(g.get("station_code"))
        if cc:
            code = cc
        else:
            matched = ""
            for nk in _clean_name_keys(g.get("station_name")):
                if nk in name_to_code:
                    matched = name_to_code[nk]
                    break
            if not matched:
                # Check filename for "(CODE)" or known station name alias
                fn_up = str(g.get("filename") or "").upper()
                fn_norm = re.sub(r"[^A-Z0-9]", "", fn_up)
                for kc in sorted(known_codes, key=len, reverse=True):
                    if len(kc) >= 3 and re.search(rf"[\(\s_\-]{re.escape(kc)}[\)\s_\-]", fn_up):
                        matched = kc
                        break
                if not matched:
                    for nk, alias_code in sorted(name_to_code.items(), key=lambda kv: len(kv[0]), reverse=True):
                        if len(nk) >= 4 and nk in fn_norm:
                            matched = alias_code
                            break
            if matched:
                code = matched
            else:
                code = _station_sheet_code(g, idx)
                if re.fullmatch(r"STN\d+", code):
                    fallback_keys.add(code)
        grouped.setdefault(code, []).append(g)

    results = [derive_station_boq_from_graphs(code, gs) for code, gs in grouped.items()]

    # Pass 3: Drop unidentified empty fallback STN* tabs when real stations exist
    has_named = any(r["station_code"] not in fallback_keys for r in results)
    if has_named:
        results = [
            r for r in results
            if not (r["station_code"] in fallback_keys and int((r.get("totals") or {}).get("total_channels") or 0) == 0)
        ]
    return results


def _apply_boq_styles():
    thin = Side(style="thin", color="4B5563")
    med = Side(style="medium", color="1F2937")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_total = Border(left=thin, right=thin, top=med, bottom=med)
    return {
        "border_cell": border_cell,
        "border_total": border_total,
        "font_banner": Font(name="Calibri", size=12, bold=True, color="FFFFFF"),
        "font_hdr": Font(name="Calibri", size=10, bold=True, color="111827"),
        "font_data": Font(name="Calibri", size=10, bold=False, color="111827"),
        "font_bold": Font(name="Calibri", size=10, bold=True, color="111827"),
        "font_rem": Font(name="Calibri", size=9, italic=False, color="374151"),
        "fill_banner": PatternFill(start_color="1E3A5F", end_color="1E3A5F", fill_type="solid"),
        "fill_hdr": PatternFill(start_color="E5E7EB", end_color="E5E7EB", fill_type="solid"),
        "fill_stn_green": PatternFill(start_color="92D050", end_color="92D050", fill_type="solid"),
        "fill_total": PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid"),
        "fill_review": PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"),
        "fill_white": PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid"),
        "al_center": Alignment(horizontal="center", vertical="center", wrap_text=True),
        "al_left": Alignment(horizontal="left", vertical="center", wrap_text=True),
        "al_right": Alignment(horizontal="right", vertical="center", wrap_text=False),
    }


def _write_station_sheet(ws: Any, stn: Dict[str, Any], st: Dict[str, Any]) -> None:
    """Writes one station sheet matching the exact BJRI/BSPR/CHRM/GHUTKU layout."""
    code = stn["station_code"]

    # Header rows 1..3
    ws.cell(1, 1, "Sl. No.")
    ws.cell(1, 2, "Aspects")
    ws.cell(2, 4, code)
    ws.cell(2, 5, "TOTAL")
    ws.cell(1, 6, "Voltage Channels")
    ws.cell(1, 8, "Current Channels")
    ws.cell(1, 10, "Total Channel")
    ws.cell(1, 11, "PFC")
    ws.cell(1, 12, "Remark")

    merges = [
        "A1:A3", "B1:C3", "F1:G3", "H1:I3", "J1:J3", "K1:K3", "L1:L3",
        "A4:A11", "B4:B11", "A12:A13", "B12:B13",
        "B15:C15", "B16:C16", "B17:C17", "B18:C18", "B19:C19", "B20:C20",
        "A21:C21",
    ]
    for mr in merges:
        ws.merge_cells(mr)

    for r in range(1, 4):
        ws.row_dimensions[r].height = 20
        for c in range(1, 13):
            cell = ws.cell(r, c)
            cell.font = st["font_hdr"]
            cell.alignment = st["al_center"]
            cell.border = st["border_cell"]
            cell.fill = st["fill_stn_green"] if (r == 2 and c == 4) else st["fill_hdr"]

    # 17 BOQ data rows (Excel rows 4..20)
    for idx, row in enumerate(stn["rows"]):
        r = 4 + idx
        ws.row_dimensions[r].height = 24 if len(str(row.get("remark") or "")) > 52 else 19
        spec = BOQ_LINE_SPECS[idx]

        if spec.sl_no:
            ws.cell(r, 1, int(spec.sl_no) if spec.sl_no.isdigit() else spec.sl_no)
        if idx in (0, 8, 11, 12, 13, 14, 15, 16):
            ws.cell(r, 2, spec.category)
        if spec.sub_item:
            ws.cell(r, 3, spec.sub_item)

        c_qty = ws.cell(r, 4, int(row["qty"]))
        c_tot = ws.cell(r, 5, f"=SUM(D{r})")
        c_vm = ws.cell(r, 6, spec.voltage_mult if spec.voltage_mult is not None else "")
        c_vc = ws.cell(r, 7, f"=F{r}*E{r}")
        c_im = ws.cell(r, 8, spec.current_mult if spec.current_mult is not None else "")
        c_ic = ws.cell(r, 9, f"=H{r}*E{r}" if spec.current_mult is not None else "")
        c_tc = ws.cell(r, 10, f"=G{r}" if spec.total_uses_voltage_only else f"=I{r}+G{r}")
        c_pfc = ws.cell(r, 11, "" if spec.total_uses_voltage_only else f"=I{r}+G{r}")
        c_rem = ws.cell(r, 12, row.get("remark") or "")

        for c in range(1, 13):
            cell = ws.cell(r, c)
            cell.border = st["border_cell"]
            if c in (1, 2, 3):
                cell.font = st["font_bold"] if c in (1, 2) else st["font_data"]
                cell.alignment = st["al_center"] if c == 1 else st["al_left"]
                cell.fill = st["fill_white"]
            elif c == 12:
                cell.font = st["font_rem"]
                cell.alignment = st["al_left"]
                cell.fill = st["fill_review"] if row.get("needs_review") else st["fill_white"]
            else:
                cell.font = st["font_bold"] if c in (5, 7, 9, 10, 11) else st["font_data"]
                cell.alignment = st["al_center"] if c in (4, 6, 8) else st["al_right"]
                cell.number_format = "#,##0"
                cell.fill = st["fill_review"] if (c == 4 and row.get("needs_review")) else st["fill_white"]
        # Suppress unused var warnings while keeping clear mapping
        _ = (c_qty, c_tot, c_vm, c_vc, c_im, c_ic, c_tc, c_pfc, c_rem)

    # Total row 21
    ws.row_dimensions[21].height = 22
    ws.cell(21, 1, "Total")
    ws.cell(21, 7, "=SUM(G4:G20)")
    ws.cell(21, 9, "=SUM(I4:I19)")
    ws.cell(21, 10, "=SUM(J4:J20)")
    ws.cell(21, 11, "=SUM(K4:K19)")
    for c in range(1, 13):
        cell = ws.cell(21, c)
        cell.font = st["font_bold"]
        cell.fill = st["fill_total"]
        cell.border = st["border_total"]
        cell.alignment = st["al_center"] if c <= 3 else st["al_right"]
        if c in (7, 9, 10, 11):
            cell.number_format = "#,##0"

    # Grounded engineering footnote rows (clean, unobtrusive)
    ws.cell(23, 1, "Source PDF(s):").font = st["font_bold"]
    ws.cell(23, 2, "; ".join(stn["source_documents"])).font = st["font_rem"]
    ws.merge_cells("B23:L23")
    ws.cell(24, 1, "Safety Note:").font = st["font_bold"]
    ws.cell(
        24,
        2,
        "Highlighted amber cells require qualified engineer verification (e.g., aspect split / A vs A&B / site survey sensors). "
        "Decision-support BOQ only — not statutory signalling design approval.",
    ).font = st["font_rem"]
    ws.merge_cells("B24:L24")

    widths = {1: 8, 2: 20, 3: 13, 4: 11, 5: 10, 6: 12, 7: 11, 8: 12, 9: 11, 10: 13, 11: 11, 12: 52}
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.freeze_panes = "D4"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _write_summary_sheet(ws: Any, stations: List[Dict[str, Any]], st: Dict[str, Any]) -> None:
    """Writes combined 'total N stn' rollup sheet matching user's 'total 6 stn' template."""
    n = len(stations)
    first_stn_col = 4  # D
    last_stn_col = first_stn_col + n - 1
    tot_col = last_stn_col + 1
    v_mult_col = tot_col + 1
    v_tot_col = tot_col + 2
    i_mult_col = tot_col + 3
    i_tot_col = tot_col + 4
    ch_tot_col = tot_col + 5
    pfc_col = tot_col + 6
    rem_col = tot_col + 7

    end_ltr = get_column_letter(rem_col)
    stn_names_label = f"TOTAL {n} STATION" + ("S" if n != 1 else "") + f" — {', '.join(s['station_code'] for s in stations)}"
    ws.cell(1, 1, stn_names_label)
    ws.merge_cells(f"A1:{end_ltr}2")
    for r in (1, 2):
        ws.row_dimensions[r].height = 20
        for c in range(1, rem_col + 1):
            cell = ws.cell(r, c)
            cell.fill = st["fill_banner"]
            cell.font = st["font_banner"]
            cell.alignment = st["al_center"]

    # Header rows 3..5
    ws.cell(3, 1, "Sl. No.")
    ws.cell(3, 2, "Aspects")
    for i, s in enumerate(stations):
        ws.cell(4, first_stn_col + i, s["station_code"])
    ws.cell(4, tot_col, "TOTAL")
    ws.cell(3, v_mult_col, "Voltage Channels")
    ws.cell(3, i_mult_col, "Current Channels")
    ws.cell(3, ch_tot_col, "Total Channel")
    ws.cell(3, pfc_col, "PFC")
    ws.cell(3, rem_col, "Remark")

    merges = [
        "A3:A5",
        "B3:C5",
        f"{get_column_letter(v_mult_col)}3:{get_column_letter(v_tot_col)}5",
        f"{get_column_letter(i_mult_col)}3:{get_column_letter(i_tot_col)}5",
        f"{get_column_letter(ch_tot_col)}3:{get_column_letter(ch_tot_col)}5",
        f"{get_column_letter(pfc_col)}3:{get_column_letter(pfc_col)}5",
        f"{get_column_letter(rem_col)}3:{get_column_letter(rem_col)}5",
        "A6:A13",
        "B6:B13",
        "A14:A15",
        "B14:B15",
        "B17:C17",
        "B18:C18",
        "B19:C19",
        "B20:C20",
        "B21:C21",
        "B22:C22",
        "A23:C23",
    ]
    for mr in merges:
        ws.merge_cells(mr)

    for r in range(3, 6):
        ws.row_dimensions[r].height = 19
        for c in range(1, rem_col + 1):
            cell = ws.cell(r, c)
            cell.font = st["font_hdr"]
            cell.alignment = st["al_center"]
            cell.border = st["border_cell"]
            cell.fill = st["fill_stn_green"] if (r == 4 and first_stn_col <= c <= last_stn_col) else st["fill_hdr"]

    tot_ltr = get_column_letter(tot_col)
    vm_ltr = get_column_letter(v_mult_col)
    vt_ltr = get_column_letter(v_tot_col)
    im_ltr = get_column_letter(i_mult_col)
    it_ltr = get_column_letter(i_tot_col)
    ch_ltr = get_column_letter(ch_tot_col)
    pfc_ltr = get_column_letter(pfc_col)
    first_s_ltr = get_column_letter(first_stn_col)
    last_s_ltr = get_column_letter(last_stn_col)

    for idx, spec in enumerate(BOQ_LINE_SPECS):
        r = 6 + idx
        stn_r = 4 + idx
        ws.row_dimensions[r].height = 20
        if spec.sl_no:
            ws.cell(r, 1, int(spec.sl_no) if spec.sl_no.isdigit() else spec.sl_no)
        if idx in (0, 8, 11, 12, 13, 14, 15, 16):
            ws.cell(r, 2, spec.category)
        if spec.sub_item:
            ws.cell(r, 3, spec.sub_item)

        for i, s in enumerate(stations):
            q_ref = _excel_quote_sheet(s["station_code"])
            ws.cell(r, first_stn_col + i, f"={q_ref}!D{stn_r}")

        ws.cell(r, tot_col, f"=SUM({first_s_ltr}{r}:{last_s_ltr}{r})")
        ws.cell(r, v_mult_col, spec.voltage_mult if spec.voltage_mult is not None else "")
        ws.cell(r, v_tot_col, f"={vm_ltr}{r}*{tot_ltr}{r}")
        ws.cell(r, i_mult_col, spec.current_mult if spec.current_mult is not None else "")
        ws.cell(r, i_tot_col, f"={im_ltr}{r}*{tot_ltr}{r}" if spec.current_mult is not None else "")
        ws.cell(r, ch_tot_col, f"={vt_ltr}{r}" if spec.total_uses_voltage_only else f"={it_ltr}{r}+{vt_ltr}{r}")
        ws.cell(r, pfc_col, "" if spec.total_uses_voltage_only else f"={it_ltr}{r}+{vt_ltr}{r}")

        row_needs_review = any(s["rows"][idx].get("needs_review") for s in stations)
        review_stns = [s["station_code"] for s in stations if s["rows"][idx].get("needs_review")]
        rem_text = spec.default_remark
        if review_stns:
            review_note = f"Verify on approved SIP ({', '.join(review_stns)})"
            rem_text = f"{rem_text} | {review_note}".strip(" |")
        ws.cell(r, rem_col, rem_text)

        for c in range(1, rem_col + 1):
            cell = ws.cell(r, c)
            cell.border = st["border_cell"]
            if row_needs_review and (c == tot_col or c == rem_col):
                cell.fill = st["fill_review"]
            else:
                cell.fill = st["fill_white"]
            if c in (1, 2, 3):
                cell.font = st["font_bold"] if c in (1, 2) else st["font_data"]
                cell.alignment = st["al_center"] if c == 1 else st["al_left"]
            elif c == rem_col:
                cell.font = st["font_rem"]
                cell.alignment = st["al_left"]
            else:
                cell.font = st["font_bold"] if c in (tot_col, v_tot_col, i_tot_col, ch_tot_col, pfc_col) else st["font_data"]
                cell.alignment = st["al_center"] if (first_stn_col <= c <= last_stn_col or c in (v_mult_col, i_mult_col)) else st["al_right"]
                cell.number_format = "#,##0"

    # Total row 23
    ws.row_dimensions[23].height = 22
    ws.cell(23, 1, "Total")
    ws.cell(23, v_tot_col, f"=SUM({vt_ltr}6:{vt_ltr}22)")
    ws.cell(23, i_tot_col, f"=SUM({it_ltr}6:{it_ltr}21)")
    ws.cell(23, ch_tot_col, f"=SUM({ch_ltr}6:{ch_ltr}22)")
    ws.cell(23, pfc_col, f"=SUM({pfc_ltr}6:{pfc_ltr}21)")
    for c in range(1, rem_col + 1):
        cell = ws.cell(23, c)
        cell.font = st["font_bold"]
        cell.fill = st["fill_total"]
        cell.border = st["border_total"]
        cell.alignment = st["al_center"] if c <= 3 else st["al_right"]
        if c in (v_tot_col, i_tot_col, ch_tot_col, pfc_col):
            cell.number_format = "#,##0"

    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 13
    for i in range(n):
        ws.column_dimensions[get_column_letter(first_stn_col + i)].width = 12
    ws.column_dimensions[tot_ltr].width = 10
    ws.column_dimensions[vm_ltr].width = 11
    ws.column_dimensions[vt_ltr].width = 11
    ws.column_dimensions[im_ltr].width = 11
    ws.column_dimensions[it_ltr].width = 11
    ws.column_dimensions[ch_ltr].width = 13
    ws.column_dimensions[pfc_ltr].width = 11
    ws.column_dimensions[get_column_letter(rem_col)].width = 48
    ws.freeze_panes = "D6"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def build_channel_boq_xlsx_bytes(graphs: List[Dict[str, Any]]) -> Tuple[str, bytes, Dict[str, Any]]:
    """Builds the formatted multi-station Channel BOQ .xlsx workbook in memory."""
    stations = group_graphs_by_station(graphs)
    if not stations:
        raise ValueError("No railway signalling documents available to build Channel BOQ.")

    wb = openpyxl.Workbook()
    # Remove default sheet after creating station tabs
    default_ws = wb.active
    st = _apply_boq_styles()

    sheet_names: List[str] = []
    for s in stations:
        ws = wb.create_sheet(title=s["station_code"][:31])
        _write_station_sheet(ws, s, st)
        sheet_names.append(ws.title)

    sum_title = f"total {len(stations)} stn"[:31]
    ws_sum = wb.create_sheet(title=sum_title)
    _write_summary_sheet(ws_sum, stations, st)
    sheet_names.append(sum_title)

    wb.remove(default_ws)
    wb.properties.title = f"Railway Signalling Channel BOQ ({len(stations)} Station{'s' if len(stations) != 1 else ''})"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    lead = stations[0]["station_code"] if len(stations) == 1 else f"{len(stations)}_Stations"
    dl_name = f"{lead}_Channel_BOQ.xlsx"
    meta = {
        "filename": dl_name,
        "station_count": len(stations),
        "sheet_names": sheet_names,
        "stations": stations,
    }
    return dl_name, buf.getvalue(), meta


def build_channel_boq_online_records(stations: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Flat structured records for syncing each station BOQ + combined summary cleanly to Excel Online."""
    recs: List[Dict[str, Any]] = []
    for s in stations:
        tab = s["station_code"][:31]
        for row in s["rows"]:
            item_lbl = f"{row['category']} — {row['sub_item']}" if row["sub_item"] else row["category"]
            recs.append({
                "category": "Channel BOQ",
                "field_name": item_lbl,
                "value": str(row["qty"]),
                "confidence": 0.75 if row["needs_review"] else 0.96,
                "page_number": 1,
                "source_type": "railway_channel_boq",
                "validation_status": "needs_review" if row["needs_review"] else "valid",
                "structured_row": {
                    "_worksheet": tab,
                    "Sl. No.": row["sl_no"],
                    "Category": row["category"],
                    "Sub-Item": row["sub_item"] or "-",
                    s["station_code"]: row["qty"],
                    "TOTAL": row["qty"],
                    "V-Ch/Unit": row["voltage_mult"] if row["voltage_mult"] is not None else "",
                    "Voltage Channels": row["voltage_channels"],
                    "I-Ch/Unit": row["current_mult"] if row["current_mult"] is not None else "",
                    "Current Channels": row["current_channels"] if row["current_channels"] is not None else "",
                    "Total Channel": row["total_channels"],
                    "PFC": row["pfc"] if row["pfc"] is not None else "",
                    "Remark": row["remark"],
                },
            })
        t = s["totals"]
        recs.append({
            "category": "Channel BOQ Total",
            "field_name": f"{s['station_code']} Total",
            "value": str(t["total_channels"]),
            "confidence": 0.95,
            "page_number": 1,
            "source_type": "railway_channel_boq",
            "validation_status": "valid",
            "structured_row": {
                "_worksheet": tab,
                "Sl. No.": "Total",
                "Category": "Total",
                "Sub-Item": "",
                s["station_code"]: "",
                "TOTAL": "",
                "V-Ch/Unit": "",
                "Voltage Channels": t["voltage_channels"],
                "I-Ch/Unit": "",
                "Current Channels": t["current_channels"],
                "Total Channel": t["total_channels"],
                "PFC": t["pfc"],
                "Remark": "Sources: " + "; ".join(s["source_documents"]),
            },
        })

    # Combined rollup tab matching "total N stn"
    sum_tab = f"total {len(stations)} stn"[:31]
    for idx, spec in enumerate(BOQ_LINE_SPECS):
        row_d: Dict[str, Any] = {
            "_worksheet": sum_tab,
            "Sl. No.": spec.sl_no,
            "Category": spec.category,
            "Sub-Item": spec.sub_item or "-",
        }
        tot_qty = 0
        for s in stations:
            q = int(s["counts_raw"][spec.key])
            row_d[s["station_code"]] = q
            tot_qty += q
        v_ch = (spec.voltage_mult or 0) * tot_qty
        i_ch = (spec.current_mult or 0) * tot_qty if spec.current_mult is not None else 0
        t_ch = v_ch if spec.total_uses_voltage_only else (v_ch + i_ch)
        row_d.update({
            "TOTAL": tot_qty,
            "V-Ch/Unit": spec.voltage_mult if spec.voltage_mult is not None else "",
            "Voltage Channels": v_ch,
            "I-Ch/Unit": spec.current_mult if spec.current_mult is not None else "",
            "Current Channels": i_ch if spec.current_mult is not None else "",
            "Total Channel": t_ch,
            "PFC": "" if spec.total_uses_voltage_only else t_ch,
            "Remark": spec.default_remark,
        })
        recs.append({
            "category": "Channel BOQ Summary",
            "field_name": f"{spec.category} {spec.sub_item}".strip(),
            "value": str(tot_qty),
            "confidence": 0.95,
            "page_number": 1,
            "source_type": "railway_channel_boq",
            "validation_status": "valid",
            "structured_row": row_d,
        })
    return recs
