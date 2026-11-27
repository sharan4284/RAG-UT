"""
Automated Multimodal Information Extraction Engine.
Extracts structured technical records from raw PDF text, OCR output,
tables, and diagram computer vision analysis.
Classifies items into components, measurements, specifications, connections,
process steps, and bill-of-materials with confidence scoring and duplicate detection.
"""

import re
import logging
from typing import List, Dict, Any, Optional, Tuple
from sqlalchemy.ext.asyncio import AsyncSession
from app.models.database_models import ExtractedData

logger = logging.getLogger(__name__)


class InformationExtractor:
    """
    Core extraction and classification engine for technical documents.
    """

    # Comprehensive unit pattern covering SI, imperial, electrical, thermal, mechanical units
    UNIT_REGEX = re.compile(
        r"\b(\d+(?:\.\d+)?)\s*(mm|cm|m|km|in|ft|mil|µm|um|nm|"
        r"kg|g|mg|µg|ug|lb|oz|"
        r"V|mV|kV|µV|uV|A|mA|µA|uA|W|kW|mW|MW|VA|"
        r"Ω|kΩ|MΩ|ohm|kohm|Mohm|"
        r"Hz|kHz|MHz|GHz|THz|"
        r"F|µF|uF|nF|pF|H|mH|µH|uH|"
        r"°C|°F|K|psi|bar|kPa|MPa|Pa|rpm|dB|dBm|%|ppm|"
        r"ms|µs|us|ns|s|min|hrs?)\b",
        re.IGNORECASE
    )

    # Component designator pattern (R1, C12, U3, IC4, Q2, D1, L5, SW1, J2, TB1, etc.)
    DESIGNATOR_REGEX = re.compile(
        r"\b([A-Z]{1,4}[-_]?[0-9]{1,4}[A-Z]?)\b"
    )

    # Model / Part Number pattern (e.g., XR-500, STM32F401, ATmega328P, LM7805, NE555)
    PART_NO_REGEX = re.compile(
        r"\b([A-Z]{2,6}[-_][0-9]{3,6}[A-Z0-9]*|[A-Z]{2,}[0-9]{3,}[A-Z0-9]*)\b"
    )

    # Key-Value specification pattern (e.g. "Operating Voltage: 5V", "Tolerance = ±5%")
    KV_REGEX = re.compile(
        r"^([A-Za-z0-9\s\-_/]{3,35})\s*[:=]\s*(.+)$",
        re.MULTILINE
    )

    # Process step pattern (e.g. "Step 1: Surface Preparation", "1. Initial Inspection")
    PROCESS_STEP_REGEX = re.compile(
        r"^(?:Step\s*(\d+)[:.]|(\d+)[.)])\s+(.+)$",
        re.IGNORECASE | re.MULTILINE
    )

    # Dimension pattern (e.g., "120 x 80 x 25 mm", "50mm x 30mm")
    DIMENSION_REGEX = re.compile(
        r"\b(\d+(?:\.\d+)?)\s*(?:mm|cm|in)?\s*[xX×]\s*(\d+(?:\.\d+)?)\s*(?:mm|cm|in)?(?:\s*[xX×]\s*(\d+(?:\.\d+)?))?\s*(mm|cm|in|m)\b",
        re.IGNORECASE
    )

    # Connection pattern (e.g. "PIN 1 connects to GND", "OUT -> IN", "R1 connected to VCC")
    CONNECTION_REGEX = re.compile(
        r"([A-Za-z0-9_\-]+)\s*(?:->|-->|connects to|connected to|wired to|linked with)\s*([A-Za-z0-9_\-]+)",
        re.IGNORECASE
    )

    def __init__(self):
        pass

    async def extract_structured_data(
        self,
        document_id: int,
        text_pages: List[Dict[str, Any]],
        tables: List[Dict[str, Any]],
        diagram_analyses: List[Dict[str, Any]],
        db_session: Optional[AsyncSession] = None,
        custom_rules: Optional[Dict[str, Any]] = None
    ) -> List[Dict[str, Any]]:
        """
        Coordinates all extraction modules across text, tables, and computer vision diagrams.
        Stores ExtractedData entities in the database if db_session is provided.
        """
        records: List[Dict[str, Any]] = []

        # 1. Extract from standard and OCR text pages
        for page_info in text_pages:
            page_no = page_info.get("page", 1)
            raw_text = page_info.get("text", "")
            source_type = "ocr" if page_info.get("is_scanned") else "text"

            page_records = self._extract_from_text(raw_text, page_no, source_type)
            records.extend(page_records)

        # 2. Extract from structured tables
        for tbl in tables:
            page_no = tbl.get("page", 1)
            headers = tbl.get("headers", [])
            rows = tbl.get("rows", [])
            tbl_records = self._extract_from_table(headers, rows, page_no)
            records.extend(tbl_records)

        # 3. Extract from computer vision diagram analysis
        for diag in diagram_analyses:
            page_no = diag.get("page_number", 1)
            diag_records = self._extract_from_diagram(diag, page_no)
            records.extend(diag_records)

        # 4. Apply custom extraction requirements if provided
        if custom_rules:
            custom_records = self._apply_custom_rules(text_pages, custom_rules)
            records.extend(custom_records)

        # 5. Deduplicate and clean records
        deduped = self._deduplicate_records(records)

        # 6. Persist records to database if session provided
        if db_session:
            for item in deduped:
                db_item = ExtractedData(
                    document_id=document_id,
                    category=item.get("category"),
                    field_name=item.get("field_name", "Unknown"),
                    value=str(item.get("value", "")),
                    unit=item.get("unit"),
                    confidence=float(item.get("confidence", 0.7)),
                    page_number=item.get("page_number", 1),
                    source_type=item.get("source_type", "text")
                )
                db_session.add(db_item)
            await db_session.flush()

        return deduped

    def _extract_from_text(self, text: str, page_no: int, source_type: str) -> List[Dict[str, Any]]:
        """Extracts measurements, dimensions, key-values, component IDs, and process steps from text."""
        records: List[Dict[str, Any]] = []
        if not text:
            return records

        # Dimensions (e.g. 150 x 80 x 25 mm)
        for m in self.DIMENSION_REGEX.finditer(text):
            dim_str = m.group(0)
            unit = m.group(4)
            records.append({
                "category": "Dimensions",
                "field_name": "Physical Dimension",
                "value": dim_str,
                "unit": unit,
                "confidence": 0.95,
                "page_number": page_no,
                "source_type": source_type
            })

        # Numerical Measurements with units
        for m in self.UNIT_REGEX.finditer(text):
            val = m.group(1)
            unit = m.group(2)
            # Find preceding label context (up to 40 chars before)
            start_pos = max(0, m.start() - 40)
            context = text[start_pos:m.start()].strip()
            # Clean context to form a sensible field name
            lines = context.split("\n")
            ctx_line = lines[-1].strip(" -:;,")
            field_name = ctx_line if len(ctx_line) > 2 and len(ctx_line) < 35 else "Measurement"

            records.append({
                "category": "Measurements",
                "field_name": field_name,
                "value": val,
                "unit": unit,
                "confidence": 0.90,
                "page_number": page_no,
                "source_type": source_type
            })

        # Key-Value Technical Specifications
        for line in text.split("\n"):
            line = line.strip()
            kv_match = self.KV_REGEX.match(line)
            if kv_match:
                k = kv_match.group(1).strip()
                v = kv_match.group(2).strip()
                if len(k) >= 3 and len(v) >= 1 and not k.lower().startswith("http"):
                    # Check if value has a unit
                    u_match = self.UNIT_REGEX.search(v)
                    unit = u_match.group(2) if u_match else None
                    records.append({
                        "category": "Specifications",
                        "field_name": k,
                        "value": v,
                        "unit": unit,
                        "confidence": 0.88,
                        "page_number": page_no,
                        "source_type": source_type
                    })

        # Process steps
        for m in self.PROCESS_STEP_REGEX.finditer(text):
            step_no = m.group(1) or m.group(2)
            step_desc = m.group(3).strip()
            if len(step_desc) > 3:
                records.append({
                    "category": "Process Steps",
                    "field_name": f"Step {step_no}",
                    "value": step_desc,
                    "unit": None,
                    "confidence": 0.92,
                    "page_number": page_no,
                    "source_type": source_type
                })

        # Inter-component connections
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
                    "source_type": source_type
                })

        # Component Part numbers / IDs
        for m in self.PART_NO_REGEX.finditer(text):
            part_no = m.group(1)
            # Filter out generic words that match uppercase regex
            if not any(part_no.startswith(bad) for bad in ["PAGE", "HTTP", "SECTION", "TABLE", "FIGURE", "NOTE"]):
                records.append({
                    "category": "Components",
                    "field_name": "Part Number / Model",
                    "value": part_no,
                    "unit": None,
                    "confidence": 0.82,
                    "page_number": page_no,
                    "source_type": source_type
                })

        return records

    def _extract_from_table(
        self, headers: List[str], rows: List[List[str]], page_no: int
    ) -> List[Dict[str, Any]]:
        """Maps structured PDF tables into structured relational records."""
        records: List[Dict[str, Any]] = []
        if not rows:
            return records

        clean_headers = [str(h).strip() if h else f"Col_{i+1}" for i, h in enumerate(headers)]

        # Classify table category based on header terms
        header_text = " ".join(clean_headers).lower()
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
            
            # Find primary key or row identifier
            row_id = f"Row {r_idx + 1}"
            first_val = str(row[0]).strip() if len(row) > 0 and row[0] else ""
            if first_val and len(first_val) < 40:
                row_id = first_val

            for c_idx, cell_value in enumerate(row):
                if c_idx >= len(clean_headers):
                    break
                val_str = str(cell_value).strip() if cell_value is not None else ""
                if not val_str:
                    continue

                col_name = clean_headers[c_idx]
                # Detect unit in cell or in column header
                unit = None
                unit_match = self.UNIT_REGEX.search(val_str) or self.UNIT_REGEX.search(col_name)
                if unit_match:
                    unit = unit_match.group(2)

                records.append({
                    "category": category,
                    "field_name": f"{row_id} - {col_name}",
                    "value": val_str,
                    "unit": unit,
                    "confidence": 0.94,
                    "page_number": page_no,
                    "source_type": "table"
                })

        return records

    def _extract_from_diagram(self, diag: Dict[str, Any], page_no: int) -> List[Dict[str, Any]]:
        """Transforms computer vision diagram features into cataloged engineering records."""
        records: List[Dict[str, Any]] = []

        # Components
        for comp in diag.get("components", []):
            records.append({
                "category": "Components",
                "field_name": f"{comp.get('id', 'C')} ({comp.get('shape', 'node')})",
                "value": comp.get("label", "Component"),
                "unit": None,
                "confidence": comp.get("confidence", 0.8),
                "page_number": page_no,
                "source_type": "diagram"
            })

        # Technical Symbols
        for sym in diag.get("symbols", []):
            records.append({
                "category": "Symbols",
                "field_name": sym.get("symbol_name", "Symbol"),
                "value": sym.get("designator", "Unknown"),
                "unit": None,
                "confidence": sym.get("confidence", 0.85),
                "page_number": page_no,
                "source_type": "diagram"
            })

        # Connections
        for conn in diag.get("connections", []):
            records.append({
                "category": "Connections",
                "field_name": f"{conn.get('from')} -> {conn.get('to')}",
                "value": f"Pathway length {conn.get('length', 0)}px",
                "unit": "px",
                "confidence": conn.get("confidence", 0.80),
                "page_number": page_no,
                "source_type": "diagram"
            })

        # Visual Measurements
        for m in diag.get("measurements", []):
            records.append({
                "category": "Measurements",
                "field_name": "Visual Measurement",
                "value": m.get("value", ""),
                "unit": m.get("unit"),
                "confidence": m.get("confidence", 0.80),
                "page_number": page_no,
                "source_type": "diagram"
            })

        return records

    def _apply_custom_rules(
        self, text_pages: List[Dict[str, Any]], custom_rules: Dict[str, Any]
    ) -> List[Dict[str, Any]]:
        """Applies user-defined extraction patterns / regex queries."""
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
                            "source_type": "custom_rule"
                        })
            except Exception as e:
                logger.error(f"Custom rule '{rule_name}' error: {e}")

        return custom_records

    def _deduplicate_records(self, records: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """
        Deduplicates records based on (category, normalized field_name, value),
        keeping the instance with higher confidence.
        """
        seen: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
        for r in records:
            cat = (r.get("category") or "general").strip().lower()
            field = (r.get("field_name") or "").strip().lower()
            val = str(r.get("value") or "").strip().lower()
            key = (cat, field, val)

            if key not in seen:
                seen[key] = r
            else:
                # Keep higher confidence
                if r.get("confidence", 0.0) > seen[key].get("confidence", 0.0):
                    seen[key] = r

        return list(seen.values())
