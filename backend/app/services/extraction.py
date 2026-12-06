"""
Automated Multimodal Information Extraction & Data Validation Engine.
Extracts structured technical records from raw PDF text, OCR output,
tables, and diagram computer vision analysis, validates records,
flags uncertain extractions as needs_review, and preserves structured JSON rows.
"""

import json
import re
import logging
from typing import List, Dict, Any, Optional, Tuple
from sqlalchemy.ext.asyncio import AsyncSession
from app.models.database_models import ExtractedData

logger = logging.getLogger(__name__)


class InformationExtractor:
    """Core extraction, validation, and classification engine for documents."""

    UNIT_REGEX = re.compile(
        r"\b(\d+(?:\.\d+)?)\s*(mm|cm|m|km|in|ft|mil|µm|um|nm|"
        r"kg|g|mg|µg|ug|lb|oz|"
        r"V|mV|kV|µV|uV|A|mA|µA|uA|W|kW|mW|MW|VA|"
        r"Ω|kΩ|MΩ|ohm|kohm|Mohm|"
        r"Hz|kHz|MHz|GHz|THz|"
        r"F|µF|uF|nF|pF|H|mH|µH|uH|"
        r"°C|°F|K|psi|bar|kPa|MPa|Pa|rpm|dB|dBm|%|ppm|"
        r"ms|µs|us|ns|s|min|hrs?)\b",
        re.IGNORECASE,
    )

    PART_NO_REGEX = re.compile(
        r"\b([A-Z]{2,6}[-_][0-9]{3,6}[A-Z0-9]*|[A-Z]{2,}[0-9]{3,}[A-Z0-9]*)\b"
    )

    KV_REGEX = re.compile(r"^([A-Za-z0-9\s\-_/]{3,38})\s*[:=]\s*(.+)$", re.MULTILINE)

    PROCESS_STEP_REGEX = re.compile(
        r"^(?:Step\s*(\d+)[:.]|(\d+)[.)])\s+(.+)$", re.IGNORECASE | re.MULTILINE
    )

    DIMENSION_REGEX = re.compile(
        r"\b(\d+(?:\.\d+)?)\s*(?:mm|cm|in)?\s*[xX×]\s*(\d+(?:\.\d+)?)\s*(?:mm|cm|in)?(?:\s*[xX×]\s*(\d+(?:\.\d+)?))?\s*(mm|cm|in|m)\b",
        re.IGNORECASE,
    )

    CONNECTION_REGEX = re.compile(
        r"([A-Za-z0-9_\-]+)\s*(?:->|-->|connects to|connected to|wired to|linked with)\s*([A-Za-z0-9_\-]+)",
        re.IGNORECASE,
    )

    AMBIGUOUS_PROSE_UNITS = {"in", "m", "s", "g", "a", "k", "f", "h"}
    TECHNICAL_UNIT_DOMAINS = {"engineering_spec", "railway_signalling", "medical_lab", "general_technical"}
    PART_NO_DOMAINS = {"engineering_spec", "inventory_stock", "railway_signalling", "general_technical"}

    async def extract_structured_data(
        self,
        document_id: int,
        text_pages: List[Dict[str, Any]],
        tables: List[Dict[str, Any]],
        diagram_analyses: List[Dict[str, Any]],
        db_session: Optional[AsyncSession] = None,
        custom_rules: Optional[Dict[str, Any]] = None,
        skip_table_extraction: bool = False,
        skip_text_extraction: bool = False,
        domain: str = "general_technical",
    ) -> List[Dict[str, Any]]:
        records: List[Dict[str, Any]] = []

        if not skip_text_extraction:
            for page_info in text_pages:
                page_no = page_info.get("page", 1)
                raw_text = page_info.get("text", "")
                source_type = "ocr" if page_info.get("is_scanned") else "text"
                records.extend(self._extract_from_text(raw_text, page_no, source_type, domain=domain, has_tables=bool(tables)))

        if not skip_table_extraction:
            for tbl in tables:
                page_no = tbl.get("page", 1)
                headers = tbl.get("headers", [])
                rows = tbl.get("rows", [])
                records.extend(self._extract_from_table(headers, rows, page_no))

        for diag in diagram_analyses:
            page_no = diag.get("page_number", 1)
            records.extend(self._extract_from_diagram(diag, page_no))

        if custom_rules:
            records.extend(self._apply_custom_rules(text_pages, custom_rules))

        deduped = self._deduplicate_records(records)
        validated = self.validate_records(deduped)

        if db_session:
            for item in validated:
                db_item = ExtractedData(
                    document_id=document_id,
                    category=item.get("category"),
                    field_name=item.get("field_name", "Unknown"),
                    value=str(item.get("value", "")),
                    unit=item.get("unit"),
                    confidence=float(item.get("confidence", 0.7)),
                    page_number=item.get("page_number", 1),
                    source_type=item.get("source_type", "text"),
                    structured_json=json.dumps(item["structured_row"]) if item.get("structured_row") else None,
                    validation_status=item.get("validation_status", "valid"),
                    validation_note=item.get("validation_note"),
                    is_approved=item.get("validation_status", "valid") == "valid",
                )
                db_session.add(db_item)
            await db_session.flush()

        return validated

    @staticmethod
    def validate_records(records: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """Validates extracted fields and marks low-confidence or malformed items as needs_review."""
        validated = []
        for rec in records:
            conf = float(rec.get("confidence", 0.8))
            val = str(rec.get("value") or "").strip()
            field_name = str(rec.get("field_name") or "").strip()

            status = rec.get("validation_status", "valid")
            note = rec.get("validation_note")

            if not val:
                status = "needs_review"
                note = "Missing or empty value extracted"
            elif conf < 0.75:
                status = "needs_review"
                note = f"Low extraction confidence ({round(conf * 100)}%)"
            elif len(field_name) < 2:
                status = "needs_review"
                note = "Ambiguous field identifier"

            rec["validation_status"] = status
            rec["validation_note"] = note
            validated.append(rec)
        return validated

    def _extract_from_text(
        self,
        text: str,
        page_no: int,
        source_type: str,
        domain: str = "general_technical",
        has_tables: bool = False,
    ) -> List[Dict[str, Any]]:
        records: List[Dict[str, Any]] = []
        if not text:
            return records

        captured_kv_lines = set()
        for line in text.split("\n"):
            line = line.strip()
            kv_match = self.KV_REGEX.match(line)
            if kv_match:
                k = " ".join(kv_match.group(1).split()).strip(" -_|")
                v = " ".join(kv_match.group(2).split()).strip()
                k_low = k.lower()
                if (
                    len(k) >= 3
                    and len(v) >= 1
                    and not k_low.startswith(("http", "https", "www", "c:\\", "/tmp", "/var", "page "))
                    and not v.lower().startswith(("http://", "https://"))
                ):
                    u_match = self.UNIT_REGEX.search(v)
                    unit_val = u_match.group(2) if (u_match and u_match.group(2).lower() not in self.AMBIGUOUS_PROSE_UNITS) else None
                    rec_kv: Dict[str, Any] = {
                        "category": "Document Field" if domain in ("report_narrative", "form_application", "legal_contract", "scanned_document", "government_academic") else "Specifications",
                        "field_name": k,
                        "value": v,
                        "unit": unit_val,
                        "confidence": 0.88 if source_type == "text" else 0.80,
                        "page_number": page_no,
                        "source_type": source_type,
                    }
                    if not has_tables:
                        rec_kv["structured_row"] = {
                            "Category": rec_kv["category"],
                            "Field Name": k,
                            "Extracted Value": v,
                            **({"Unit": unit_val} if unit_val else {}),
                            "Page Reference": f"Page {page_no}",
                            "Validation Status": "VALID",
                        }
                    records.append(rec_kv)
                    captured_kv_lines.add(line.lower())
                    captured_kv_lines.add(v.lower())

        for m in self.DIMENSION_REGEX.finditer(text):
            val_dim = m.group(0).strip()
            if val_dim.lower() in captured_kv_lines:
                continue
            records.append({
                "category": "Dimensions",
                "field_name": "Physical Dimension",
                "value": val_dim,
                "unit": m.group(4),
                "confidence": 0.95,
                "page_number": page_no,
                "source_type": source_type,
            })

        allow_loose_units = domain in self.TECHNICAL_UNIT_DOMAINS
        for m in self.UNIT_REGEX.finditer(text):
            val = m.group(1)
            unit = m.group(2)
            # Prevent false prose matches like "2025 in review", "Section 2 s", or "Page 1 m" on business/legal/academic docs
            if unit.lower() in self.AMBIGUOUS_PROSE_UNITS:
                span_txt = m.group(0)
                if not allow_loose_units and " " in span_txt:
                    continue
                if re.fullmatch(r"(?:19|20)\d{2}", val) and unit.lower() in ("in", "s", "m", "a"):
                    continue
            start_pos = max(0, m.start() - 40)
            context = text[start_pos: m.start()].strip()
            ctx_line = context.split("\n")[-1].strip(" -:;,|")
            if any(f"{val} {unit}".lower() in kv or f"{val}{unit}".lower() in kv for kv in captured_kv_lines):
                continue
            field_name = ctx_line if 2 < len(ctx_line) < 35 else "Measurement"
            records.append({
                "category": "Measurements",
                "field_name": field_name,
                "value": val,
                "unit": unit,
                "confidence": 0.90 if source_type == "text" else 0.80,
                "page_number": page_no,
                "source_type": source_type,
            })

        for m in self.PROCESS_STEP_REGEX.finditer(text):
            step_no = m.group(1) or m.group(2)
            step_desc = m.group(3).strip()
            if len(step_desc) > 3 and step_desc.lower() not in captured_kv_lines:
                rec_step: Dict[str, Any] = {
                    "category": "Process Steps",
                    "field_name": f"Step {step_no}",
                    "value": step_desc,
                    "unit": None,
                    "confidence": 0.92,
                    "page_number": page_no,
                    "source_type": source_type,
                }
                if not has_tables:
                    rec_step["structured_row"] = {
                        "Category": "Process Steps",
                        "Field Name": f"Step {step_no}",
                        "Extracted Value": step_desc,
                        "Page Reference": f"Page {page_no}",
                        "Validation Status": "VALID",
                    }
                records.append(rec_step)

        if domain in self.TECHNICAL_UNIT_DOMAINS:
            for m in self.CONNECTION_REGEX.finditer(text):
                src = m.group(1).strip()
                dst = m.group(2).strip()
                if len(src) >= 2 and len(dst) >= 2:
                    records.append({
                        "category": "Connections",
                        "field_name": f"{src} -> {dst}",
                        "value": f"Connected to {dst}",
                        "unit": None,
                        "confidence": 0.85,
                        "page_number": page_no,
                        "source_type": source_type,
                    })

        if domain in self.PART_NO_DOMAINS:
            for m in self.PART_NO_REGEX.finditer(text):
                part_no = m.group(1)
                if part_no.lower() in captured_kv_lines or any(part_no.lower() in kv for kv in captured_kv_lines):
                    continue
                if not any(part_no.startswith(bad) for bad in ["PAGE", "HTTP", "SECTION", "TABLE", "FIGURE", "NOTE", "TXN", "CHQ", "INV", "ISO", "ANNEX", "COVID", "FY", "Q1", "Q2", "Q3", "Q4"]):
                    records.append({
                        "category": "Components",
                        "field_name": "Part Number / Model",
                        "value": part_no,
                        "unit": None,
                        "confidence": 0.82,
                        "page_number": page_no,
                        "source_type": source_type,
                    })

        return records

    def _extract_from_table(
        self, headers: List[str], rows: List[List[str]], page_no: int
    ) -> List[Dict[str, Any]]:
        records: List[Dict[str, Any]] = []
        if not rows:
            return records

        raw_headers = [str(h).strip() if h else f"Col_{i+1}" for i, h in enumerate(headers)]
        clean_headers: List[str] = []
        seen_hdrs: Dict[str, int] = {}
        for h in raw_headers:
            key = h.lower()
            cnt = seen_hdrs.get(key, 0) + 1
            seen_hdrs[key] = cnt
            clean_headers.append(h if cnt == 1 else f"{h} ({cnt})")
        header_sig = [h.lower() for h in raw_headers]
        header_text = " ".join(clean_headers).lower()

        if any(w in header_text for w in ["debit", "credit", "balance", "particular", "withdrawal"]):
            # Banking tables handled row-wise cleanly by SpecializedDomainExtractor; still extract full rows if not handled
            category = "Banking Table Row"
            for r_idx, row in enumerate(rows):
                if not row or not any(row):
                    continue
                if [str(row[i]).strip().lower() for i in range(min(len(header_sig), len(row)))] == header_sig[:len(row)]:
                    continue
                row_map = {clean_headers[i]: str(row[i]).strip() for i in range(min(len(clean_headers), len(row)))}
                records.append({
                    "category": category,
                    "field_name": f"Row {r_idx + 1}: {row[0]}",
                    "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v),
                    "unit": "Currency",
                    "confidence": 0.94,
                    "page_number": page_no,
                    "source_type": "table",
                    "structured_row": row_map,
                })
            return records

        if any(w in header_text for w in ["part", "qty", "quantity", "price", "cost", "supplier", "bom", "mfg"]):
            category = "Bill of Materials"
        elif any(w in header_text for w in ["spec", "parameter", "condition", "min", "typ", "max", "unit"]):
            category = "Specifications"
        elif any(w in header_text for w in ["dimension", "tolerance", "weight", "height", "length"]):
            category = "Measurements"
        elif any(w in header_text for w in ["step", "sequence", "action", "phase"]):
            category = "Process Steps"
        else:
            category = "Table Data"

        for r_idx, row in enumerate(rows):
            if not row or not any(row):
                continue
            if [str(row[i]).strip().lower() for i in range(min(len(header_sig), len(row)))] == header_sig[:len(row)]:
                continue
            row_map = {clean_headers[i]: str(row[i]).strip() for i in range(min(len(clean_headers), len(row)))}
            first_val = str(row[0]).strip() if row else ""
            row_id = first_val if first_val and len(first_val) < 40 else f"Row {r_idx + 1}"

            # Row-level record carrying complete structured_row so Excel column mapping works accurately!
            summary_val = " | ".join(f"{k}: {v}" for k, v in row_map.items() if v)
            records.append({
                "category": category,
                "field_name": row_id,
                "value": summary_val,
                "unit": None,
                "confidence": 0.94,
                "page_number": page_no,
                "source_type": "table",
                "structured_row": row_map,
            })

        return records

    @staticmethod
    def _extract_from_diagram(diag: Dict[str, Any], page_no: int) -> List[Dict[str, Any]]:
        records: List[Dict[str, Any]] = []

        for comp in diag.get("components", []):
            lbl = str(comp.get("label", "")).strip()
            if not lbl or lbl.startswith("Unlabeled Region") or "unlabeled" in lbl.lower():
                continue
            records.append({
                "category": "Diagram Components",
                "field_name": f"{comp.get('id', 'N')} ({comp.get('shape', 'node')})",
                "value": lbl,
                "unit": None,
                "confidence": float(comp.get("confidence", 0.72)),
                "page_number": page_no,
                "source_type": "diagram",
                "structured_row": {
                    "Component ID": comp.get("id", "N"),
                    "Shape Type": comp.get("shape", "node"),
                    "Description": lbl,
                    "Page Reference": f"Page {page_no}",
                },
            })

        for sym in diag.get("symbols", []):
            records.append({
                "category": "Symbols",
                "field_name": sym.get("symbol_name", "Symbol"),
                "value": sym.get("designator", ""),
                "unit": None,
                "confidence": float(sym.get("confidence", 0.85)),
                "page_number": page_no,
                "source_type": "diagram",
                "structured_row": {
                    "Component ID": sym.get("designator", ""),
                    "Description": sym.get("symbol_name", "Symbol"),
                    "Page Reference": f"Page {page_no}",
                },
            })

        for conn in diag.get("connections", []):
            records.append({
                "category": "Connections",
                "field_name": f"{conn.get('from')} -> {conn.get('to')}",
                "value": f"Link ({conn.get('type', 'bus')}, {conn.get('length', 0)}px)",
                "unit": "px",
                "confidence": float(conn.get("confidence", 0.80)),
                "page_number": page_no,
                "source_type": "diagram",
                "structured_row": {
                    "Connection / Pinout": f"{conn.get('from')} -> {conn.get('to')}",
                    "Description": conn.get("type", "signal_bus"),
                    "Page Reference": f"Page {page_no}",
                },
            })

        for m in diag.get("measurements", []):
            records.append({
                "category": "Measurements",
                "field_name": "Diagram Measurement",
                "value": m.get("value", ""),
                "unit": m.get("unit"),
                "confidence": float(m.get("confidence", 0.82)),
                "page_number": page_no,
                "source_type": "diagram",
            })

        return records

    @staticmethod
    def _apply_custom_rules(
        text_pages: List[Dict[str, Any]], custom_rules: Dict[str, Any]
    ) -> List[Dict[str, Any]]:
        custom_records = []
        for rule_name, rule_pattern in custom_rules.items():
            try:
                rx = re.compile(str(rule_pattern), re.IGNORECASE)
                for page in text_pages:
                    for match in rx.finditer(page.get("text", "")):
                        custom_records.append({
                            "category": "Custom Extraction",
                            "field_name": rule_name,
                            "value": match.group(0),
                            "unit": None,
                            "confidence": 0.95,
                            "page_number": page.get("page", 1),
                            "source_type": "custom_rule",
                        })
            except Exception as e:
                logger.error(f"Custom rule '{rule_name}' error: {e}")
        return custom_records

    @staticmethod
    def _deduplicate_records(records: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        seen: Dict[Tuple[str, str, str, str], Dict[str, Any]] = {}
        for r in records:
            cat = (r.get("category") or "general").strip().lower()
            sr = r.get("structured_row")
            ws_tag = str(sr.get("_worksheet") or "").strip().lower() if isinstance(sr, dict) else ""
            field = (r.get("field_name") or "").strip().lower()
            val = str(r.get("value") or "").strip().lower()
            key = (cat, ws_tag, field, val)
            if key not in seen or r.get("confidence", 0.0) > seen[key].get("confidence", 0.0):
                seen[key] = r
        return list(seen.values())
