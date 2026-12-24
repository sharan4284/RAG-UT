"""
Real Retrieval-Augmented Generation (RAG) Document Intelligence Engine.

Implements the complete end-to-end RAG stack:
1. Document Normalization & Heading Detection
2. Structure-Aware Chunking (Sections, Row-Bound Tables, Diagram Semantics)
3. Dense Embeddings (SentenceTransformers all-MiniLM-L6-v2, 384-d)
4. Persistent Vector Storage (ChromaDB) + SQLite Chunk Persistence
5. Hybrid Retrieval (ChromaDB Cosine Similarity + BM25 Lexical + RRF)
6. Evidence-Grounded Contextual RAG Analysis & Structured Record Verification
"""

from __future__ import annotations

import asyncio
import hashlib
import json
import logging
import os
import re
import threading
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import chromadb
from rank_bm25 import BM25Okapi
from sqlalchemy import delete, select
from sqlalchemy.ext.asyncio import AsyncSession

from app.core.config import get_settings
from app.models.database_models import DocumentChunk, RagRetrievalLog

logger = logging.getLogger(__name__)


def compute_sha256(file_path: Path) -> str:
    """Computes SHA-256 hex digest for document identification and duplicate detection."""
    h = hashlib.sha256()
    with open(file_path, "rb") as fh:
        for block in iter(lambda: fh.read(65536), b""):
            h.update(block)
    return h.hexdigest()


class DocumentNormalizer:
    """Normalizes raw PDF/OCR text and detects structural section headings."""

    HEADING_PATTERNS = (
        re.compile(r"^#{1,4}\s+(.+)$"),
        re.compile(r"^(?:SECTION|PART|CHAPTER|ANNEX|APPENDIX)\s+[A-Z0-9.\-]+\s*[:\-]?\s*(.+)$", re.IGNORECASE),
        re.compile(r"^\d+(?:\.\d+){0,3}[.)]?\s+[A-Z][A-Za-z0-9\s,&/\-()]{2,70}$"),
    )

    @classmethod
    def normalize_text(cls, raw_text: str) -> str:
        if not raw_text:
            return ""
        # Repair hyphenated word breaks across lines (e.g. "inter-\nlocking" -> "interlocking")
        txt = re.sub(r"([A-Za-z])-\r?\n([A-Za-z])", r"\1\2", raw_text)
        txt = txt.replace("\r\n", "\n").replace("\r", "\n")
        # Strip non-printable control characters except newline/tab
        txt = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", txt)
        # Collapse excessive horizontal spaces while preserving newlines
        lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in txt.split("\n")]
        # Collapse 3+ consecutive blank lines down to 2
        cleaned_lines: List[str] = []
        blank_run = 0
        for ln in lines:
            if not ln:
                blank_run += 1
                if blank_run <= 1:
                    cleaned_lines.append("")
            else:
                blank_run = 0
                cleaned_lines.append(ln)
        return "\n".join(cleaned_lines).strip()

    @classmethod
    def is_heading(cls, line: str) -> bool:
        s = line.strip()
        if not s or len(s) < 3 or len(s) > 90:
            return False
        if re.fullmatch(r"[\d\s.,:/\-+$€£₹%]+", s):
            return False
        if any(rx.match(s) for rx in cls.HEADING_PATTERNS):
            return True
        words = s.split()
        # Short ALL-CAPS section banner without sentence punctuation
        if 1 <= len(words) <= 9 and s.isupper() and any(ch.isalpha() for ch in s) and not s.endswith("."):
            return True
        # Colon-terminated section label with no value on the same line
        if s.endswith(":") and len(words) <= 7 and not re.search(r"\d{4}", s):
            return True
        return False


class StructureAwareChunker:
    """
    Creates semantically coherent, structure-preserving RAG chunks:
    - Text chunks follow section headings & sentence boundaries (never arbitrary fixed slices)
    - Table chunks bind table title + full headers to every row group
    - Diagram chunks preserve components, signals, symbols, connections & measurements
    """

    MAX_SECTION_WORDS = 260
    SENTENCE_OVERLAP = 2
    TABLE_ROWS_PER_CHUNK = 12

    @classmethod
    def build_chunks(
        cls,
        document_id: int,
        session_id: str,
        filename: str,
        content_hash: str,
        domain: str,
        text_pages: List[Dict[str, Any]],
        tables: List[Dict[str, Any]],
        diagram_analyses: List[Dict[str, Any]],
        engineering_report: Optional[Any] = None,
        railway_graph: Optional[Any] = None,
    ) -> List[Dict[str, Any]]:
        chunks: List[Dict[str, Any]] = []
        chunk_idx = 0
        last_heading = "Document Overview"

        # 1. Section-aware normalized text chunks per page
        for tp in text_pages:
            page_no = int(tp.get("page", 1))
            norm_text = DocumentNormalizer.normalize_text(tp.get("text", ""))
            if not norm_text:
                continue

            sections = cls._split_into_sections(norm_text, initial_heading=last_heading)
            if sections:
                last_heading = sections[-1][0]

            for heading, body in sections:
                if not body.strip():
                    continue
                sub_texts = cls._split_long_section(body, cls.MAX_SECTION_WORDS, cls.SENTENCE_OVERLAP)
                for part_idx, part in enumerate(sub_texts):
                    part_label = f"{heading} (cont.)" if part_idx > 0 else heading
                    enriched_content = (
                        f"[Document: {filename} | Page {page_no} | Section: {part_label}]\n{part}"
                    )
                    chunks.append({
                        "chunk_index": chunk_idx,
                        "chunk_type": "text_section",
                        "page_number": page_no,
                        "section_heading": heading,
                        "table_title": None,
                        "headers": [],
                        "content": enriched_content,
                        "token_count": len(enriched_content.split()),
                        "metadata": {
                            "document_id": document_id,
                            "session_id": session_id,
                            "filename": filename,
                            "content_hash": content_hash or "",
                            "domain": domain,
                            "page_number": page_no,
                            "chunk_index": chunk_idx,
                            "chunk_type": "text_section",
                            "section_heading": heading,
                            "table_title": "",
                            "headers_csv": "",
                            "source_ref": f"{filename} · Page {page_no}",
                        },
                    })
                    chunk_idx += 1

        # 2. Structure-preserving table chunks (table title + headers bound to every row!)
        for t_idx, tbl in enumerate(tables, start=1):
            headers = [str(h).strip() for h in tbl.get("headers", []) if str(h).strip()]
            rows = tbl.get("rows", []) or []
            if not headers or not rows:
                continue
            page_no = int(tbl.get("page", 1))
            tbl_title = tbl.get("title") or tbl.get("sheet_name") or f"Table {t_idx} (Page {page_no})"
            headers_csv = " | ".join(headers)

            for start in range(0, len(rows), cls.TABLE_ROWS_PER_CHUNK):
                batch = rows[start:start + cls.TABLE_ROWS_PER_CHUNK]
                row_lines = []
                for r_offset, row in enumerate(batch):
                    pairs = [
                        f"{headers[i]}: {str(row[i]).strip()}"
                        for i in range(min(len(headers), len(row)))
                        if str(row[i]).strip()
                    ]
                    if pairs:
                        row_lines.append(f"Row {start + r_offset + 1}: " + " | ".join(pairs))
                if not row_lines:
                    continue

                content = (
                    f"[Document: {filename} | Page {page_no} | Table: {tbl_title}]\n"
                    f"Columns: {headers_csv}\n" + "\n".join(row_lines)
                )
                chunks.append({
                    "chunk_index": chunk_idx,
                    "chunk_type": "table",
                    "page_number": page_no,
                    "section_heading": tbl_title,
                    "table_title": tbl_title,
                    "headers": headers,
                    "content": content,
                    "token_count": len(content.split()),
                    "metadata": {
                        "document_id": document_id,
                        "session_id": session_id,
                        "filename": filename,
                        "content_hash": content_hash or "",
                        "domain": domain,
                        "page_number": page_no,
                        "chunk_index": chunk_idx,
                        "chunk_type": "table",
                        "section_heading": tbl_title,
                        "table_title": tbl_title,
                        "headers_csv": headers_csv,
                        "source_ref": f"{filename} · Page {page_no} ({tbl_title})",
                    },
                })
                chunk_idx += 1

        # 3. Diagram & Vision Semantic Chunks
        for d_idx, diag in enumerate(diagram_analyses, start=1):
            page_no = int(diag.get("page_number", 1))
            diag_type = diag.get("diagram_type", "technical_diagram")
            desc = str(diag.get("description") or "").strip()
            syms = [
                f"{s.get('designator', '')} ({s.get('symbol_name', '')})".strip()
                for s in (diag.get("symbols") or [])
            ]
            comps = [
                f"{c.get('id', '')}: {c.get('label', '')}".strip()
                for c in (diag.get("components") or [])
                if c.get("label") and not str(c.get("label", "")).startswith("Unlabeled")
            ]
            conns = [
                f"{cn.get('from', '')} -> {cn.get('to', '')}"
                for cn in (diag.get("connections") or [])
            ]
            meas = [
                f"{m.get('value', '')} {m.get('unit') or ''}".strip()
                for m in (diag.get("measurements") or [])
            ]
            labels = [str(lb).strip() for lb in (diag.get("labels") or []) if str(lb).strip()]

            parts = [f"Diagram Type: {diag_type}"]
            if desc:
                parts.append(f"Description: {desc}")
            if syms:
                parts.append("Symbols: " + ", ".join(syms[:20]))
            if comps:
                parts.append("Components: " + ", ".join(comps[:20]))
            if conns:
                parts.append("Connections: " + ", ".join(conns[:20]))
            if meas:
                parts.append("Measurements: " + ", ".join(meas[:20]))
            if labels:
                parts.append("Detected Labels: " + ", ".join(labels[:30]))

            content = f"[Document: {filename} | Page {page_no} | Diagram #{d_idx}]\n" + "\n".join(parts)
            chunks.append({
                "chunk_index": chunk_idx,
                "chunk_type": "diagram",
                "page_number": page_no,
                "section_heading": f"Diagram {d_idx} ({diag_type})",
                "table_title": None,
                "headers": [],
                "content": content,
                "token_count": len(content.split()),
                "metadata": {
                    "document_id": document_id,
                    "session_id": session_id,
                    "filename": filename,
                    "content_hash": content_hash or "",
                    "domain": domain,
                    "page_number": page_no,
                    "chunk_index": chunk_idx,
                    "chunk_type": "diagram",
                    "section_heading": f"Diagram {d_idx} ({diag_type})",
                    "table_title": "",
                    "headers_csv": "",
                    "source_ref": f"{filename} · Page {page_no} (Diagram #{d_idx})",
                },
            })
            chunk_idx += 1

        # 4. Coordinate-aware Engineering & Railway Signalling structured RAG chunks
        if engineering_report is not None:
            rep = engineering_report.model_dump() if hasattr(engineering_report, "model_dump") else dict(engineering_report)
            ov = rep.get("overview") or {}
            geom = rep.get("geometry_summary") or {}

            def _add_eng_chunk(c_type: str, heading: str, page_no: int, body_lines: List[str]):
                nonlocal chunk_idx
                body_str = "\n".join(ln for ln in body_lines if ln and str(ln).strip()).strip()
                if not body_str:
                    return
                content = f"[Document: {filename} | Page {page_no} | Engineering Section: {heading}]\n{body_str}"
                chunks.append({
                    "chunk_index": chunk_idx,
                    "chunk_type": c_type,
                    "page_number": page_no,
                    "section_heading": heading,
                    "table_title": heading,
                    "headers": [],
                    "content": content,
                    "token_count": len(content.split()),
                    "metadata": {
                        "document_id": document_id,
                        "session_id": session_id,
                        "filename": filename,
                        "content_hash": content_hash or "",
                        "domain": domain,
                        "page_number": page_no,
                        "chunk_index": chunk_idx,
                        "chunk_type": c_type,
                        "section_heading": heading,
                        "table_title": heading,
                        "headers_csv": "",
                        "source_ref": f"{filename} · Page {page_no} ({heading})",
                    },
                })
                chunk_idx += 1

            _add_eng_chunk("engineering_overview", "Document Overview & Title Block", 1, [
                f"Drawing Title: {ov.get('drawing_title', 'NOT FOUND')}",
                f"Drawing Number: {ov.get('drawing_number', 'NOT FOUND')} | Revision: {ov.get('revision_number', 'NOT FOUND')}",
                f"Railway Station: {ov.get('railway_station_name', 'NOT FOUND')} ({ov.get('station_code', 'NOT FOUND')})",
                f"Railway Zone: {ov.get('railway_zone', 'NOT FOUND')} | Division: {ov.get('division', 'NOT FOUND')}",
                f"Department: {ov.get('department', 'NOT FOUND')} | Project / Scope: {ov.get('project_name', 'NOT FOUND')}",
                f"Location / Scale / Gauge: {ov.get('location_info', 'NOT FOUND')}",
                f"Page Dimensions: {ov.get('page_dimensions', 'NOT FOUND')} | Approval Status: {ov.get('approval_status', 'NOT FOUND')}",
                f"Vector Geometry: Red strokes={geom.get('red_strokes', 0)}, Black strokes={geom.get('black_strokes', 0)}, Green strokes={geom.get('green_strokes', 0)}",
            ])

            lcs = rep.get("level_crossings") or []
            if lcs:
                lc_lines = [
                    f"LC {lc['lc_number']}: Class={lc.get('classification')}, Manning={lc.get('manning_status')}, "
                    f"Chainage={lc.get('chainage')}, Km={lc.get('km_reference')}, OHE={lc.get('ohe_mast_ref')}, "
                    f"TVU={lc.get('tvu_details')}, Page={lc.get('page_number', 1)}"
                    + (f" @(x={int(lc['position_bbox']['x'])}, y={int(lc['position_bbox']['y'])})" if lc.get("position_bbox") else "")
                    for lc in lcs
                ]
                _add_eng_chunk("engineering_lc", "Level Crossing References (L-Xing)", 1, lc_lines)

            charts = rep.get("aspect_charts") or []
            if charts:
                chart_lines = [
                    f"{c['chart_name']} ({c['direction']}) Row={c['line_no']}: "
                    + ", ".join(f"{k}={v}" for k, v in (c.get("signal_columns") or {}).items() if v)
                    for c in charts
                ]
                _add_eng_chunk("engineering_chart", "Signal Aspect Control Chart (UP & DN)", 1, chart_lines)

            routes = rep.get("routes") or []
            if routes:
                rt_lines = [
                    f"Route {r['route_id']} [{r.get('section_mapping', '')}] Source={r.get('source_signal')}: "
                    f"{r.get('destination_or_overlap')} ({r.get('related_chart_ref')}) [Page {r.get('page_number', 1)}]"
                    for r in routes[:60]
                ]
                _add_eng_chunk("engineering_route", "Route Information & Signal Overlaps", 1, rt_lines)

            signals = rep.get("signals") or []
            if signals:
                sig_lines = [
                    f"Signal {s['signal_id']}: Category={s.get('signal_category')}, Direction={s.get('signal_direction')}, "
                    f"Line={s.get('associated_line')}, Chainage={s.get('associated_chainage')}, Page={s.get('page_number', 1)}"
                    for s in signals[:80]
                ]
                _add_eng_chunk("engineering_signals", "Railway Signals Inventory", 1, sig_lines)

            tracks = rep.get("tracks") or []
            if tracks:
                trk_lines = [
                    f"{t['track_id']} [{t.get('track_layout', '')}] ({t.get('direction', '')}): "
                    f"{t.get('track_relationships', '')} | Meas={t.get('measurements', '')}"
                    for t in tracks[:50]
                ]
                _add_eng_chunk("engineering_tracks", "Track Layout, Platforms & Turnouts", 1, trk_lines)

            meas = rep.get("measurements") or []
            if meas:
                ms_lines = [
                    f"{m['measurement_type']}: {m['raw_value']} (unit={m.get('unit', '')}) | Context={m.get('context_label', '')[:80]}"
                    for m in meas[:80]
                ]
                _add_eng_chunk("engineering_measurement", "Chainage & Engineering Measurements", 1, ms_lines)

            approvals = rep.get("approvals") or []
            if approvals:
                ap_lines = [
                    f"{ap['designation']} | {ap['name']} | {ap.get('digital_signature_text', '')} | Date={ap.get('signature_date', '')} [Page {ap.get('page_number', 1)}]"
                    for ap in approvals
                ]
                _add_eng_chunk("engineering_approval", "Approval Information & Digital Signatures", 1, ap_lines)

        # 5. Railway Track Graph & Spatial Topology Chunks (UP/DN, Points, Curves, Track Circuits, Crossings)
        if railway_graph is not None:
            g_dict = railway_graph.model_dump() if hasattr(railway_graph, "model_dump") else dict(railway_graph)
            g_tables = g_dict.get("categorized_tables") or {}
            g_nodes = g_dict.get("nodes") or []
            g_edges = g_dict.get("edges") or []
            val_sum = g_dict.get("validation_summary") or {}

            def _add_graph_chunk(c_type: str, heading: str, body_lines: List[str]):
                nonlocal chunk_idx
                body_str = "\n".join(ln for ln in body_lines if ln and str(ln).strip()).strip()
                if not body_str:
                    return
                content = f"[Document: {filename} | Page 1 | Railway Graph: {heading}]\n{body_str}"
                chunks.append({
                    "chunk_index": chunk_idx,
                    "chunk_type": c_type,
                    "page_number": 1,
                    "section_heading": heading,
                    "table_title": heading,
                    "headers": [],
                    "content": content,
                    "token_count": len(content.split()),
                    "metadata": {
                        "document_id": document_id,
                        "session_id": session_id,
                        "filename": filename,
                        "content_hash": content_hash or "",
                        "domain": domain,
                        "page_number": 1,
                        "chunk_index": chunk_idx,
                        "chunk_type": c_type,
                        "section_heading": heading,
                        "table_title": heading,
                        "headers_csv": "",
                        "source_ref": f"{filename} · Page 1 ({heading})",
                    },
                })
                chunk_idx += 1

            up_sigs = [s for s in g_tables.get("signal_information", []) if str(s.get("direction")).upper() == "UP"]
            dn_sigs = [s for s in g_tables.get("signal_information", []) if str(s.get("direction")).upper() == "DN"]
            _add_graph_chunk("railway_up_dn_signals", "UP & DOWN Railway Signals Summary", [
                f"Station: {g_dict.get('station_name')} ({g_dict.get('station_code')}) | Drawing No: {g_dict.get('drawing_number')}",
                "UP Signals: " + (", ".join(f"{s['component_id']} (line={s.get('associated_line')}, ch={s.get('chainage')}, conf={s.get('confidence')})" for s in up_sigs) or "None identified"),
                "DOWN / DN Signals: " + (", ".join(f"{s['component_id']} (line={s.get('associated_line')}, ch={s.get('chainage')}, conf={s.get('confidence')})" for s in dn_sigs) or "None identified"),
            ])

            lines_list = [e for e in g_edges if e.get("edge_type") in ("main_track", "loop_line")]
            turnout_edges = [e for e in g_edges if e.get("edge_type") in ("turnout_branch", "crossover")]
            crossing_edges = [e for e in g_edges if e.get("crossing_only")]
            _add_graph_chunk("railway_graph_topology", "Extracted Station Track Layout & Graph Topology", [
                f"Graph Summary: Nodes={val_sum.get('total_nodes', len(g_nodes))}, Edges={val_sum.get('total_edges', len(g_edges))}, Corridors={val_sum.get('track_corridors', 0)}, Turnouts={val_sum.get('turnouts_detected', 0)}, NonConnectedCrossings={len(crossing_edges)}",
                "Available Railway Lines: " + (", ".join(f"{e.get('label')} [{e.get('edge_type')}, color={e.get('line_color')}]" for e in lines_list) or "See track table"),
                "Turnouts & Crossovers: " + (", ".join(f"{e.get('id')}: {e.get('track_ref')} ({e.get('label')})" for e in turnout_edges[:25]) or "None matched"),
                "Non-Connected Crossings: " + (", ".join(e.get("label", "") for e in crossing_edges) or "None"),
            ])

            pts = g_tables.get("point_information", [])
            crvs = g_tables.get("curve_information", [])
            tcs = g_tables.get("track_circuit_information", [])
            plts = g_tables.get("platform_information", [])
            _add_graph_chunk("railway_points_curves", "Points, Curves, Track Circuits & Platforms", [
                "Point References: " + (", ".join(f"PT {p['component_id']} (track={p.get('track_ref')}, conf={p.get('confidence')})" for p in pts) or "None identified"),
                "Identified Curves: " + (", ".join(f"{c['component_id']} {c.get('normalized_value')} [{c.get('original_text', '')[:60]}]" for c in crvs) or "None identified"),
                "Track Circuits: " + (", ".join(f"{t['component_id']} (track={t.get('track_ref')})" for t in tcs) or "None identified"),
                "Platforms: " + (", ".join(f"{p['normalized_value']} ({p.get('dimensions')})" for p in plts) or "None identified"),
            ])

        return chunks

    @staticmethod
    def _split_into_sections(text: str, initial_heading: str) -> List[Tuple[str, str]]:
        sections: List[Tuple[str, str]] = []
        current_heading = initial_heading
        current_lines: List[str] = []

        for line in text.split("\n"):
            if DocumentNormalizer.is_heading(line):
                if current_lines:
                    body = "\n".join(current_lines).strip()
                    if body:
                        sections.append((current_heading, body))
                    current_lines = []
                current_heading = line.strip().lstrip("#").strip().rstrip(":")
            else:
                current_lines.append(line)

        if current_lines:
            body = "\n".join(current_lines).strip()
            if body:
                sections.append((current_heading, body))
        elif not sections and text.strip():
            sections.append((current_heading, text.strip()))

        return sections

    @staticmethod
    def _split_long_section(text: str, max_words: int, overlap_sentences: int) -> List[str]:
        if len(text.split()) <= max_words:
            return [text]

        sentences = re.split(r"(?<=[.!?])\s+|\n+", text)
        sentences = [s.strip() for s in sentences if s.strip()]
        if not sentences:
            return [text]

        parts: List[str] = []
        cur: List[str] = []
        cur_words = 0
        for sent in sentences:
            w_cnt = len(sent.split())
            if cur and cur_words + w_cnt > max_words:
                parts.append(" ".join(cur))
                cur = cur[-overlap_sentences:] if overlap_sentences > 0 else []
                cur_words = sum(len(s.split()) for s in cur)
            cur.append(sent)
            cur_words += w_cnt
        if cur:
            parts.append(" ".join(cur))
        return parts


class EmbeddingProvider:
    """Singleton dense embedding encoder backed by fast ONNX all-MiniLM-L6-v2 (with SentenceTransformer fallback)."""

    _lock = threading.Lock()
    _models: Dict[str, Any] = {}
    _backends: Dict[str, str] = {}
    _load_errors: Dict[str, str] = {}

    @classmethod
    def get_model(cls, model_name: str = "all-MiniLM-L6-v2"):
        with cls._lock:
            if model_name in cls._models:
                return cls._models[model_name]

            from app.services.ocr_service import OCRService

            if OCRService._is_low_memory_container() or os.environ.get("EXCELFLOW_LOW_MEM") == "1":
                cls._backends[model_name] = "low_mem_projection"
                logger.info("Low-memory container detected; using 384-d projection + BM25 hybrid RAG to stay within 512MB RAM.")
                return None

            # Primary: ChromaDB built-in quantized ONNX all-MiniLM-L6-v2 (~106 MB RAM vs ~520 MB PyTorch).
            # Skip remote ONNX S3 fetch only when explicit offline mode is enabled and not cached yet.
            onnx_model_file = Path.home() / ".cache" / "chroma" / "onnx_models" / "all-MiniLM-L6-v2" / "onnx" / "model.onnx"
            is_offline = (
                os.environ.get("HF_HUB_OFFLINE") == "1"
                or os.environ.get("TRANSFORMERS_OFFLINE") == "1"
                or os.environ.get("EXCELFLOW_OFFLINE") == "1"
            )
            if model_name in ("all-MiniLM-L6-v2", "onnx-minilm", "default", "") and (
                onnx_model_file.exists() or not is_offline
            ):
                try:
                    from chromadb.utils.embedding_functions import DefaultEmbeddingFunction

                    onnx_ef = DefaultEmbeddingFunction()
                    onnx_ef(["warmup"])
                    cls._models[model_name] = onnx_ef
                    cls._backends[model_name] = "onnx"
                    cls._load_errors.pop(model_name, None)
                    logger.info(f"Loaded ONNX embedding encoder for {model_name} (384-d)")
                    return onnx_ef
                except Exception as onnx_exc:
                    logger.warning(f"ONNX encoder unavailable for '{model_name}' ({onnx_exc}); trying SentenceTransformer.")

            try:
                from sentence_transformers import SentenceTransformer

                try:
                    model = SentenceTransformer(model_name, local_files_only=True)
                except Exception:
                    model = SentenceTransformer(model_name)
                cls._models[model_name] = model
                cls._backends[model_name] = "sentence_transformers"
                cls._load_errors.pop(model_name, None)
                logger.info(f"Loaded SentenceTransformer embedding model: {model_name}")
                return model
            except Exception as exc:
                cls._load_errors[model_name] = str(exc)
                logger.warning(f"Embedding encoder '{model_name}' unavailable ({exc}); using deterministic fallback.")
                return None

    @classmethod
    def warm_up(cls, model_name: str = "all-MiniLM-L6-v2") -> bool:
        try:
            cls.embed_texts(["ExcelFlow embedding warmup"], model_name=model_name)
            return True
        except Exception as exc:
            logger.debug(f"Embedding warmup skipped: {exc}")
            return False

    @classmethod
    def embed_texts(cls, texts: List[str], model_name: str = "all-MiniLM-L6-v2") -> Tuple[List[List[float]], int, str]:
        if not texts:
            return [], 384, model_name
        model = cls.get_model(model_name)
        backend = cls._backends.get(model_name, "")
        if model is not None:
            if backend == "onnx":
                raw_vecs = model(texts)
                mat = [[float(x) for x in vec] for vec in raw_vecs]
                dim = len(mat[0]) if mat else 384
                return mat, dim, f"{model_name} (ONNX)"
            vecs = model.encode(texts, normalize_embeddings=True, show_progress_bar=False)
            mat = vecs.tolist()
            dim = len(mat[0]) if mat else 384
            return mat, dim, model_name

        # Deterministic 384-d signed-feature projection fallback if encoder unavailable
        dim = 384
        fallback_vecs: List[List[float]] = []
        for t in texts:
            v = [0.0] * dim
            for tok in re.findall(r"[a-z0-9_.\-]+", t.lower()):
                h = int(hashlib.md5(tok.encode("utf-8")).hexdigest(), 16)
                idx = h % dim
                sign = 1.0 if ((h >> 12) & 1) else -1.0
                v[idx] += sign
            norm = sum(x * x for x in v) ** 0.5 or 1.0
            fallback_vecs.append([round(x / norm, 6) for x in v])
        return fallback_vecs, dim, f"hash_projection_{dim}d"

    @classmethod
    def get_health(cls, model_name: str = "all-MiniLM-L6-v2") -> Dict[str, Any]:
        cached_loaded = model_name in cls._models
        return {
            "embedding_model": model_name,
            "loaded": cached_loaded,
            "dimension": 384,
            "load_error": cls._load_errors.get(model_name),
        }


class RagDocumentEngine:
    """
    Central RAG Orchestrator:
    - Manages persistent ChromaDB clients (bound dynamically to settings.chroma_path)
    - Indexes normalized structured chunks & embeddings
    - Executes Hybrid Dense + BM25 + Metadata-Filtered Retrieval with RRF
    - Runs Contextual RAG Analysis & Evidence Verification (optional LLM + local grounded analyzer)
    """

    COLLECTION_NAME = "excelflow_document_chunks"
    _client_lock = threading.Lock()
    _clients: Dict[str, Any] = {}
    _bm25_cache: Dict[str, Tuple[List[str], List[str], List[Dict[str, Any]], Any]] = {}

    @classmethod
    def invalidate_bm25_cache(cls, session_id: Optional[str] = None, document_id: Optional[int] = None) -> None:
        with cls._client_lock:
            if session_id is None and document_id is None:
                cls._bm25_cache.clear()
                return
            drop_keys = [
                k for k in cls._bm25_cache
                if (session_id is not None and f"s={session_id}|" in k)
                or (document_id is not None and (f"d={document_id}|" in k or "d=None|" in k))
            ]
            for k in drop_keys:
                cls._bm25_cache.pop(k, None)

    @classmethod
    def _get_collection(cls):
        settings = get_settings()
        chroma_dir = str(settings.chroma_path)
        Path(chroma_dir).mkdir(parents=True, exist_ok=True)
        with cls._client_lock:
            client = cls._clients.get(chroma_dir)
            if client is None:
                client = chromadb.PersistentClient(path=chroma_dir)
                cls._clients[chroma_dir] = client
        return client.get_or_create_collection(
            name=cls.COLLECTION_NAME,
            metadata={"hnsw:space": "cosine"},
        ), settings

    @classmethod
    def delete_document_vectors(cls, document_id: int) -> None:
        """Removes all stored vectors for a deleted document from ChromaDB."""
        try:
            col, _ = cls._get_collection()
            col.delete(where={"document_id": int(document_id)})
            cls.invalidate_bm25_cache(document_id=document_id)
        except Exception as exc:
            logger.debug(f"ChromaDB vector delete note for doc {document_id}: {exc}")

    @classmethod
    def get_health(cls, fast: bool = False) -> Dict[str, Any]:
        try:
            settings = get_settings()
            emb_info = EmbeddingProvider.get_health(settings.embedding_model)
            if fast:
                chroma_dir = settings.chroma_path
                chroma_dir.mkdir(parents=True, exist_ok=True)
                probe = chroma_dir / ".chroma_health_probe"
                probe.write_text("ok", encoding="utf-8")
                probe.unlink(missing_ok=True)
                return {
                    "status": "READY",
                    "vector_db": "ChromaDB PersistentClient",
                    "collection": cls.COLLECTION_NAME,
                    "indexed_vectors": -1,
                    **emb_info,
                }
            col, settings = cls._get_collection()
            vec_count = col.count()
            return {
                "status": "READY",
                "vector_db": "ChromaDB PersistentClient",
                "collection": cls.COLLECTION_NAME,
                "chroma_path": str(settings.chroma_path),
                "indexed_vectors": vec_count,
                **emb_info,
            }
        except Exception as exc:
            return {
                "status": "ERROR",
                "vector_db": "ChromaDB PersistentClient",
                "error": str(exc),
            }

    @classmethod
    def index_chunks_to_vector_db(
        cls,
        document_id: int,
        session_id: str,
        chunks: List[Dict[str, Any]],
    ) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
        """Generates dense embeddings and persists chunks into ChromaDB incrementally."""
        col, settings = cls._get_collection()

        # Remove stale vectors for this document before incremental upsert
        try:
            col.delete(where={"document_id": document_id})
        except Exception:
            pass

        if not chunks:
            return [], {"vector_count": 0, "embedding_dim": 384, "embedding_model": settings.embedding_model}

        texts = [c["content"] for c in chunks]
        vectors, dim, used_model = EmbeddingProvider.embed_texts(texts, settings.embedding_model)

        ids: List[str] = []
        metadatas: List[Dict[str, Any]] = []
        for idx, (chk, vec) in enumerate(zip(chunks, vectors)):
            vid = f"doc{document_id}_chk{chk['chunk_index']}"
            chk["vector_id"] = vid
            chk["embedding"] = vec
            chk["embedding_dim"] = dim
            chk["embedding_model"] = used_model
            ids.append(vid)
            metadatas.append(chk["metadata"])

        col.upsert(
            ids=ids,
            embeddings=vectors,
            documents=texts,
            metadatas=metadatas,
        )
        cls.invalidate_bm25_cache(session_id=session_id, document_id=document_id)

        return chunks, {
            "vector_count": len(ids),
            "embedding_dim": dim,
            "embedding_model": used_model,
            "chroma_path": str(settings.chroma_path),
            "collection_total_vectors": col.count(),
        }

    @classmethod
    async def persist_chunks_to_sqlite(
        cls,
        db_session: AsyncSession,
        document_id: int,
        session_id: str,
        indexed_chunks: List[Dict[str, Any]],
    ) -> None:
        await db_session.execute(delete(DocumentChunk).where(DocumentChunk.document_id == document_id))
        for chk in indexed_chunks:
            db_session.add(DocumentChunk(
                document_id=document_id,
                session_id=session_id,
                chunk_index=chk["chunk_index"],
                chunk_type=chk["chunk_type"],
                page_number=chk["page_number"],
                section_heading=chk.get("section_heading"),
                table_title=chk.get("table_title"),
                headers_json=json.dumps(chk.get("headers", []), ensure_ascii=False),
                content=chk["content"],
                metadata_json=json.dumps(chk.get("metadata", {}), ensure_ascii=False),
                token_count=chk.get("token_count", 0),
                embedding_model=chk.get("embedding_model", "all-MiniLM-L6-v2"),
                embedding_dim=chk.get("embedding_dim", 384),
                vector_id=chk["vector_id"],
                # Store compact rounded vector slice/summary + full vector for verification/inspection
                embedding_json=json.dumps([round(float(x), 5) for x in chk.get("embedding", [])]),
            ))
        await db_session.flush()

    @classmethod
    def hybrid_retrieve(
        cls,
        query: str,
        session_id: str,
        document_id: Optional[int] = None,
        chunk_type: Optional[str] = None,
        page_number: Optional[int] = None,
        page_window: Optional[int] = None,
        top_k: int = 6,
    ) -> List[Dict[str, Any]]:
        """
        Executes Hybrid Semantic + Lexical (ChromaDB Dense + BM25 + Metadata Filter + RRF) Retrieval.
        Supports nearby-page contextual retrieval when page_number + page_window are passed.
        """
        col, settings = cls._get_collection()

        where_clauses: List[Dict[str, Any]] = [{"session_id": session_id}]
        if document_id is not None:
            where_clauses.append({"document_id": int(document_id)})
        if chunk_type:
            where_clauses.append({"chunk_type": chunk_type})
        if page_number is not None and page_window is not None:
            valid_pages = list(range(max(1, page_number - page_window), page_number + page_window + 1))
            where_clauses.append({"page_number": {"$in": valid_pages}})
        elif page_number is not None:
            where_clauses.append({"page_number": int(page_number)})

        where_filter = where_clauses[0] if len(where_clauses) == 1 else {"$and": where_clauses}

        cache_key = f"s={session_id}|d={document_id}|t={chunk_type}|p={page_number}|w={page_window}"
        cached = None
        with cls._client_lock:
            cached = cls._bm25_cache.get(cache_key)

        if cached is not None:
            corpus_ids, corpus_docs, corpus_metas, bm25 = cached
        else:
            corpus = col.get(where=where_filter, include=["documents", "metadatas"])
            corpus_ids = corpus.get("ids") or []
            corpus_docs = corpus.get("documents") or []
            corpus_metas = corpus.get("metadatas") or []
            if not corpus_ids:
                return []
            tokenized_corpus = [re.findall(r"[a-z0-9_.\-/]+", d.lower()) for d in corpus_docs]
            bm25 = BM25Okapi(tokenized_corpus) if tokenized_corpus else None
            with cls._client_lock:
                if len(cls._bm25_cache) > 64:
                    cls._bm25_cache.clear()
                cls._bm25_cache[cache_key] = (corpus_ids, corpus_docs, corpus_metas, bm25)

        if not corpus_ids:
            return []

        n_res = min(max(top_k * 2, 10), len(corpus_ids))
        q_vecs, _, _ = EmbeddingProvider.embed_texts([query], settings.embedding_model)
        dense_res = col.query(
            query_embeddings=q_vecs,
            where=where_filter,
            n_results=n_res,
            include=["documents", "metadatas", "distances"],
        )

        dense_ranks: Dict[str, Tuple[int, float]] = {}
        d_ids = (dense_res.get("ids") or [[]])[0]
        d_dists = (dense_res.get("distances") or [[]])[0]
        for rank_idx, (vid, dist) in enumerate(zip(d_ids, d_dists), start=1):
            dense_ranks[vid] = (rank_idx, max(0.0, round(1.0 - float(dist), 4)))

        # Sparse BM25 ranking over exact tokens (preserves IDs, units, codes, dates)
        q_tokens = re.findall(r"[a-z0-9_.\-/]+", query.lower())
        bm25_scores: Dict[str, float] = {}
        bm25_ranks: Dict[str, int] = {}
        if bm25 is not None and q_tokens:
            raw_scores = bm25.get_scores(q_tokens)
            scored = sorted(
                zip(corpus_ids, raw_scores),
                key=lambda x: x[1],
                reverse=True,
            )
            for rank_idx, (vid, sc) in enumerate(scored, start=1):
                bm25_scores[vid] = round(float(sc), 4)
                bm25_ranks[vid] = rank_idx

        # Combine with Reciprocal Rank Fusion (RRF)
        doc_by_id = {vid: (doc, meta) for vid, doc, meta in zip(corpus_ids, corpus_docs, corpus_metas)}
        fused: List[Dict[str, Any]] = []
        for vid in corpus_ids:
            d_rank, cos_sim = dense_ranks.get(vid, (len(corpus_ids) + 1, 0.0))
            b_rank = bm25_ranks.get(vid, len(corpus_ids) + 1)
            b_sc = bm25_scores.get(vid, 0.0)
            rrf = (1.0 / (60.0 + d_rank)) + (1.0 / (60.0 + b_rank))
            doc_txt, meta = doc_by_id[vid]
            fused.append({
                "vector_id": vid,
                "document_id": meta.get("document_id"),
                "filename": meta.get("filename"),
                "page_number": meta.get("page_number", 1),
                "chunk_type": meta.get("chunk_type", "text_section"),
                "section_heading": meta.get("section_heading", ""),
                "table_title": meta.get("table_title", ""),
                "headers_csv": meta.get("headers_csv", ""),
                "source_ref": meta.get("source_ref", ""),
                "cosine_score": cos_sim,
                "bm25_score": b_sc,
                "rrf_score": round(rrf, 6),
                "content": doc_txt,
            })

        fused.sort(key=lambda x: (x["rrf_score"], x["cosine_score"]), reverse=True)
        return fused[:top_k]

    @classmethod
    async def analyze_with_rag(
        cls,
        db_session: AsyncSession,
        document_id: int,
        session_id: str,
        filename: str,
        domain: str,
        indexed_chunks: List[Dict[str, Any]],
        existing_records: List[Dict[str, Any]],
        target_fields: Optional[List[str]] = None,
    ) -> Dict[str, Any]:
        """
        Executes multi-faceted semantic & metadata retrieval over ChromaDB + BM25,
        performs grounded local contextual RAG analysis, enriches records with retrieved section & chunk
        evidence, extracts contextual findings from narrative/diagram chunks, and logs
        all retrieval telemetry persistently to RagRetrievalLog.
        """
        await db_session.execute(delete(RagRetrievalLog).where(RagRetrievalLog.document_id == document_id))

        retrieval_queries = [
            ("structured_tables_and_values", "structured table headers rows values quantities amounts dates totals", None),
            ("technical_signals_and_specs", "signal identifiers equipment specifications ratings tolerances voltage current frequency parameters units", None),
            ("references_and_relationships", "reference numbers invoice numbers account numbers document relationships diagram connections components", None),
        ]
        cleaned_targets = [f.strip() for f in (target_fields or []) if f and f.strip()]
        if cleaned_targets:
            retrieval_queries.insert(
                0,
                ("user_selected_fields", " ".join(cleaned_targets), None),
            )

        all_retrieved: List[Dict[str, Any]] = []
        seen_vids = set()
        retrieval_logs_to_add: List[RagRetrievalLog] = []

        for q_tag, q_text, c_type in retrieval_queries:
            hits = await asyncio.to_thread(
                cls.hybrid_retrieve,
                query=q_text,
                session_id=session_id,
                document_id=document_id,
                chunk_type=c_type,
                top_k=6,
            )
            for h in hits:
                if h["vector_id"] not in seen_vids:
                    seen_vids.add(h["vector_id"])
                    all_retrieved.append(h)

            summary_snip = "; ".join(
                f"Page {h['page_number']} [{h['chunk_type']}:{h['section_heading'] or h['table_title']}] (cos={h['cosine_score']})"
                for h in hits[:3]
            ) or "No matching chunks retrieved."

            retrieval_logs_to_add.append(RagRetrievalLog(
                document_id=document_id,
                session_id=session_id,
                query_text=f"[{q_tag}] {q_text}",
                retrieval_strategy="hybrid_dense_bm25_rrf",
                retrieved_count=len(hits),
                retrieved_chunks_json=json.dumps([
                    {
                        "vector_id": h["vector_id"],
                        "page_number": h["page_number"],
                        "chunk_type": h["chunk_type"],
                        "section_heading": h["section_heading"],
                        "table_title": h["table_title"],
                        "cosine_score": h["cosine_score"],
                        "bm25_score": h["bm25_score"],
                        "rrf_score": h["rrf_score"],
                        "excerpt": h["content"][:280],
                    }
                    for h in hits
                ], ensure_ascii=False),
                context_summary=summary_snip,
                analysis_provider="pending",
                structured_findings_count=0,
            ))

        # Nearby-page contextual linking: enrich existing records with best supporting RAG chunk evidence
        chunks_by_page: Dict[int, List[Dict[str, Any]]] = {}
        for chk in indexed_chunks:
            chunks_by_page.setdefault(int(chk["page_number"]), []).append(chk)

        enriched_records = await asyncio.to_thread(
            cls._ground_records_with_rag_evidence,
            existing_records=existing_records,
            indexed_chunks=indexed_chunks,
            chunks_by_page=chunks_by_page,
            session_id=session_id,
            document_id=document_id,
        )

        # Grounded local contextual RAG extraction (zero external AI API keys required)
        llm_provider, llm_summary, llm_records = await cls._optional_llm_rag_synthesis(
            filename=filename,
            domain=domain,
            retrieved_chunks=all_retrieved,
            target_fields=cleaned_targets,
        )

        has_structured_domain_rows = any(r.get("structured_row") is not None for r in enriched_records)
        if llm_records and not (domain in ("academic_attendance", "railway_signalling", "engineering_drawing") and has_structured_domain_rows and not cleaned_targets):
            existing_sigs = {
                (str(r.get("field_name") or "").strip().lower(), str(r.get("value") or "").strip().lower())
                for r in enriched_records
            }
            existing_vals = {str(r.get("value") or "").strip().lower() for r in enriched_records if r.get("value")}
            verified_llm = await asyncio.to_thread(cls._verify_records_against_chunks, llm_records, indexed_chunks)
            non_dup_llm = [
                r for r in verified_llm
                if (str(r.get("field_name") or "").strip().lower(), str(r.get("value") or "").strip().lower()) not in existing_sigs
                and not (str(r.get("field_name") or "").strip().lower().startswith("row ") and any(str(r.get("value") or "").strip().lower() in ev or ev in str(r.get("value") or "").strip().lower() for ev in existing_vals))
            ]
            # Do not add generic KV fragments when structured domain/signal rows already exist without table noise
            if any(r.get("source_type") == "railway_signal_cv" or r.get("structured_row") is not None for r in enriched_records):
                non_dup_llm = [
                    r for r in non_dup_llm
                    if not str(r.get("field_name") or "").strip().lower().startswith(("row ", "symbols", "components"))
                ]
            enriched_records.extend(non_dup_llm)

        if cleaned_targets:
            target_hits = await asyncio.to_thread(
                cls._extract_requested_fields,
                cleaned_targets, indexed_chunks, enriched_records, session_id, document_id
            )
            if target_hits:
                enriched_records = target_hits + enriched_records

        # Grounded local contextual synthesis (always summarizes retrieved evidence without hallucination)
        local_summary = cls._build_grounded_context_summary(filename, domain, all_retrieved, enriched_records)
        final_summary = llm_summary or local_summary

        for log_row in retrieval_logs_to_add:
            log_row.analysis_provider = llm_provider
            log_row.structured_findings_count = len(enriched_records)
            db_session.add(log_row)

        await db_session.flush()
        return {
            "provider": llm_provider,
            "context_summary": final_summary,
            "retrieved_chunks_count": len(all_retrieved),
            "retrieved_chunks": all_retrieved[:8],
            "records": enriched_records,
        }

    @classmethod
    def _ground_records_with_rag_evidence(
        cls,
        existing_records: List[Dict[str, Any]],
        indexed_chunks: List[Dict[str, Any]],
        chunks_by_page: Dict[int, List[Dict[str, Any]]],
        session_id: str,
        document_id: int,
    ) -> List[Dict[str, Any]]:
        """Links every extracted record to its nearest supporting chunk + nearby-page heading context."""
        grounded: List[Dict[str, Any]] = []
        all_text_lower = "\n".join(c["content"].lower() for c in indexed_chunks)

        for rec in existing_records:
            pno = int(rec.get("page_number") or 1)
            candidate_chunks = chunks_by_page.get(pno) or []
            if not candidate_chunks:
                # Try nearby pages pno-1 / pno+1
                candidate_chunks = chunks_by_page.get(max(1, pno - 1), []) + chunks_by_page.get(pno + 1, [])

            val_str = str(rec.get("value") or "").strip()
            field_str = str(rec.get("field_name") or "").strip()
            probe_tokens = [
                t for t in re.findall(r"[a-z0-9_.\-]{2,}", f"{field_str} {val_str}".lower())
                if t not in ("row", "page", "col", "none")
            ]

            best_chunk: Optional[Dict[str, Any]] = None
            best_overlap = -1
            for chk in candidate_chunks:
                c_low = chk["content"].lower()
                overlap = sum(1 for tok in probe_tokens if tok in c_low)
                if chk["chunk_type"] == rec.get("source_type"):
                    overlap += 1
                if overlap > best_overlap:
                    best_overlap = overlap
                    best_chunk = chk

            # Verify supporting evidence across indexed corpus
            has_evidence = best_overlap > 0 or any(tok in all_text_lower for tok in probe_tokens[:4])
            srow = dict(rec["structured_row"]) if isinstance(rec.get("structured_row"), dict) else None
            if best_chunk and rec.get("source_type") not in ("table", "railway_signal_cv", "diagram"):
                heading = best_chunk.get("section_heading") or best_chunk.get("table_title")
                if heading and srow is not None and "Section" not in srow and heading != "Document Overview":
                    srow["Section"] = heading

            note = rec.get("validation_note")
            v_status = rec.get("validation_status", "valid")
            conf = float(rec.get("confidence", 0.85))
            if best_chunk and best_overlap >= 2:
                conf = min(0.99, round(conf + 0.02, 3))
            elif not has_evidence and probe_tokens:
                v_status = "needs_review"
                note = note or "No corroborating chunk evidence found in vector index"

            updated = dict(rec)
            updated["confidence"] = conf
            updated["validation_status"] = v_status
            updated["validation_note"] = note
            if srow is not None:
                updated["structured_row"] = srow
            if best_chunk:
                updated["rag_chunk_id"] = best_chunk.get("vector_id")
                updated["rag_section"] = best_chunk.get("section_heading")
            grounded.append(updated)

        return grounded

    @classmethod
    def _verify_records_against_chunks(
        cls,
        candidate_records: List[Dict[str, Any]],
        indexed_chunks: List[Dict[str, Any]],
    ) -> List[Dict[str, Any]]:
        """Ensures no LLM-synthesized record passes unless verbatim token evidence exists in indexed chunks."""
        corpus_lower = "\n".join(c["content"].lower() for c in indexed_chunks)
        verified: List[Dict[str, Any]] = []
        for rec in candidate_records:
            val = str(rec.get("value") or "").strip()
            if not val:
                continue
            tokens = [t for t in re.findall(r"[a-z0-9_.\-]{2,}", val.lower())]
            matched = sum(1 for t in tokens if t in corpus_lower)
            if tokens and matched / len(tokens) >= 0.5:
                verified.append(rec)
        return verified

    @classmethod
    def _extract_requested_fields(
        cls,
        target_fields: List[str],
        indexed_chunks: List[Dict[str, Any]],
        existing_records: List[Dict[str, Any]],
        session_id: str,
        document_id: int,
    ) -> List[Dict[str, Any]]:
        """Extracts or corroborates user-selected fields from existing records & RAG vector chunks."""
        results: List[Dict[str, Any]] = []
        existing_by_name = {
            str(r.get("field_name") or "").strip().lower(): r
            for r in existing_records
        }
        for field in target_fields:
            f_low = field.lower()
            matched = existing_by_name.get(f_low)
            if matched and str(matched.get("value") or "").strip():
                continue

            hits = cls.hybrid_retrieve(
                query=field,
                session_id=session_id,
                document_id=document_id,
                top_k=3,
            )
            found_val = ""
            found_page = 1
            found_conf = 0.0
            pat = re.compile(rf"(?:^|\n|\|)\s*{re.escape(field)}\s*[:=\-]\s*([^\n|;]+)", re.IGNORECASE)
            for h in hits:
                m = pat.search(h.get("content") or "")
                if m and m.group(1).strip():
                    found_val = m.group(1).strip()
                    found_page = int(h.get("page_number", 1))
                    found_conf = 0.9
                    break
            if not found_val:
                # Check structured rows across existing records
                for rec in existing_records:
                    srow = rec.get("structured_row")
                    if isinstance(srow, dict):
                        for k, v in srow.items():
                            if k.lower() == f_low or f_low in k.lower() or k.lower() in f_low:
                                if str(v or "").strip():
                                    found_val = str(v).strip()
                                    found_page = int(rec.get("page_number", 1))
                                    found_conf = 0.88
                                    break
                    if found_val:
                        break

            results.append({
                "category": "Selected Field",
                "field_name": field,
                "value": found_val or "",
                "confidence": found_conf if found_val else 0.35,
                "page_number": found_page,
                "source_type": "rag_target",
                "validation_status": "valid" if found_val else "needs_review",
                "validation_note": None if found_val else f"Requested field '{field}' not found in document",
                "structured_row": {field: found_val} if found_val else None,
            })
        return results

    @classmethod
    async def _optional_llm_rag_synthesis(
        cls,
        filename: str,
        domain: str,
        retrieved_chunks: List[Dict[str, Any]],
        target_fields: Optional[List[str]] = None,
    ) -> Tuple[str, Optional[str], List[Dict[str, Any]]]:
        """
        100% local extractive RAG synthesis over retrieved ChromaDB + BM25 chunks.
        Zero external paid AI API calls.
        """
        if not retrieved_chunks:
            return "grounded_local_rag", None, []

        extras: List[Dict[str, Any]] = []
        seen_kv = set()
        kv_rx = re.compile(r"^([A-Za-z][A-Za-z0-9\s/\-_]{2,34})\s*[:=]\s*([^\n]{1,120})$", re.MULTILINE)
        for chunk in retrieved_chunks[:8]:
            if str(chunk.get("chunk_type") or "").lower() in ("table", "diagram"):
                continue
            content = str(chunk.get("content") or "")
            pno = int(chunk.get("page_number") or 1)
            for m in kv_rx.finditer(content):
                k = m.group(1).strip()
                v = m.group(2).strip()
                if k.lower() in (
                    "document", "columns", "diagram type", "description",
                    "detected labels", "source", "table", "page", "section", "headers",
                ):
                    continue
                sig = (k.lower(), v.lower())
                if sig in seen_kv:
                    continue
                seen_kv.add(sig)
                extras.append({
                    "category": "RAG Contextual Finding",
                    "field_name": k,
                    "value": v,
                    "unit": None,
                    "confidence": round(min(0.92, 0.78 + float(chunk.get("cosine_score", 0.0)) * 0.14), 3),
                    "page_number": pno,
                    "source_type": "rag_context",
                    "validation_status": "valid",
                })
                if len(extras) >= 12:
                    break
            if len(extras) >= 12:
                break
        return "grounded_local_rag", None, extras

    @staticmethod
    def _build_grounded_context_summary(
        filename: str,
        domain: str,
        retrieved: List[Dict[str, Any]],
        records: List[Dict[str, Any]],
    ) -> str:
        pages = sorted({int(h["page_number"]) for h in retrieved}) if retrieved else [1]
        headings = [h["section_heading"] for h in retrieved if h.get("section_heading")]
        uniq_headings = list(dict.fromkeys(headings))[:5]
        tbl_chunks = sum(1 for h in retrieved if h.get("chunk_type") == "table")
        diag_chunks = sum(1 for h in retrieved if h.get("chunk_type") == "diagram")
        return (
            f"RAG Context ({domain.replace('_', ' ').title()}) for '{filename}': "
            f"retrieved {len(retrieved)} high-relevance chunk(s) across page(s) {', '.join(map(str, pages))} "
            f"({tbl_chunks} table block(s), {diag_chunks} diagram block(s)); "
            f"sections: {', '.join(uniq_headings) if uniq_headings else 'Document Body'}; "
            f"grounded {len(records)} validated record(s)."
        )

    @classmethod
    async def query_document_rag(
        cls,
        db_session: AsyncSession,
        document_id: int,
        session_id: str,
        query_text: str,
        top_k: int = 6,
        chunk_type: Optional[str] = None,
        page_number: Optional[int] = None,
        cross_document: bool = False,
    ) -> Dict[str, Any]:
        """Interactive semantic + BM25 hybrid retrieval endpoint backed by persistent ChromaDB."""
        hits = cls.hybrid_retrieve(
            query=query_text,
            session_id=session_id,
            document_id=None if cross_document else document_id,
            chunk_type=chunk_type,
            page_number=page_number,
            top_k=top_k,
        )

        # Grounded evidence synthesis
        provider, llm_summary, _ = await cls._optional_llm_rag_synthesis(
            filename=f"Doc #{document_id}",
            domain="semantic_query",
            retrieved_chunks=hits,
        )
        if not llm_summary:
            if not hits:
                llm_summary = "No matching document evidence found in the vector index for that query."
            else:
                q_tokens = {tok for tok in re.findall(r"[a-z0-9]{2,}", query_text.lower()) if tok not in {"the", "and", "for", "with", "what", "show", "list", "all", "are", "was", "from", "this", "that", "how"}}
                top_snippets = []
                for h in hits[:3]:
                    lines = [
                        ln.strip() for ln in str(h.get("content") or "").splitlines()
                        if ln.strip() and not ln.strip().startswith(("Document:", "[Document:"))
                    ]
                    if lines:
                        def _line_score(ln: str) -> tuple:
                            ll = ln.lower()
                            hits_n = sum(1 for t in q_tokens if t in ll)
                            is_hdr = 1 if ll.startswith(("columns:", "headers:", "page:", "section:")) else 0
                            has_data = 1 if any(ch.isdigit() for ch in ln) or ":" in ln or "|" in ln else 0
                            return (hits_n, -is_hdr, has_data, min(len(ln), 220))
                        ranked = sorted(lines, key=_line_score, reverse=True)
                        best_lines = " | ".join(ranked[:2])[:360]
                    else:
                        best_lines = str(h.get("content") or "")[:300]
                    top_snippets.append(f"[Page {h['page_number']} · {h['chunk_type']} · cos={h['cosine_score']}] {best_lines}")
                llm_summary = "Grounded Evidence Summary:\n" + "\n".join(top_snippets)

        db_session.add(RagRetrievalLog(
            document_id=document_id,
            session_id=session_id,
            query_text=query_text,
            retrieval_strategy="hybrid_dense_bm25_rrf" + ("_cross_doc" if cross_document else ""),
            retrieved_count=len(hits),
            retrieved_chunks_json=json.dumps([
                {
                    "vector_id": h["vector_id"],
                    "page_number": h["page_number"],
                    "chunk_type": h["chunk_type"],
                    "section_heading": h["section_heading"],
                    "cosine_score": h["cosine_score"],
                    "bm25_score": h["bm25_score"],
                    "rrf_score": h["rrf_score"],
                    "excerpt": h["content"][:280],
                }
                for h in hits
            ], ensure_ascii=False),
            context_summary=llm_summary,
            analysis_provider=provider,
            structured_findings_count=len(hits),
        ))
        await db_session.commit()

        return {
            "query": query_text,
            "retrieval_strategy": "hybrid_dense_bm25_rrf",
            "analysis_provider": provider,
            "grounded_answer": llm_summary,
            "retrieved_count": len(hits),
            "results": hits,
        }
