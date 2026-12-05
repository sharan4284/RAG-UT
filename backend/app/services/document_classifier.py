"""
Document Domain Classifier and Specialized Technical Extractors.
Classifies uploaded documents by content and executes multi-page,
domain-tailored structured extraction without fabricating missing data.
"""

import re
import logging
from typing import List, Dict, Any

logger = logging.getLogger(__name__)


class DocumentClassifier:
    """Identifies document domain and standard target Excel column structure."""

    BANKING_KEYWORDS = [
        "statement", "account number", "account no", "transaction date",
        "balance", "withdrawal", "deposit", "debit", "credit", "cheque",
        "ifsc", "iban", "swift", "sort code", "opening balance", "closing balance",
        "bank", "ledger", "narration", "value date", "current balance", "particulars"
    ]

    RAILWAY_KEYWORDS = [
        "signalling", "signaling", "interlocking", "track circuit", "point machine",
        "axle counter", "aspect", "route", "block section", "shunt signal",
        "relay", "fail-safe", "overlap", "station master", "route setting",
        "signal number", "calling-on", "track clearance", "home signal", "starter signal",
        "cenelec", "sil-4"
    ]

    ENGINEERING_KEYWORDS = [
        "schematic", "tolerance", "drawing", "dimension", "bom", "bill of materials",
        "voltage", "quiescent", "current", "resistor", "capacitor", "operating temperature",
        "pinout", "dielectric", "chassis", "torque", "cad", "assembly", "microcontroller"
    ]

    INVOICE_KEYWORDS = [
        "invoice", "bill to", "ship to", "gstin", "vat", "tax invoice",
        "due date", "subtotal", "total amount", "purchase order", "po number"
    ]

    GOVERNMENT_ACADEMIC_KEYWORDS = [
        "ministry", "department of", "government", "university", "college",
        "syllabus", "curriculum", "semester", "transcript", "ordinance", "circular", "gazette"
    ]

    def classify(self, text: str, filename: str = "") -> Dict[str, Any]:
        combined = f"{filename.lower()} {text.lower()}"

        banking_score = sum(1 for kw in self.BANKING_KEYWORDS if kw in combined)
        railway_score = sum(1 for kw in self.RAILWAY_KEYWORDS if kw in combined)
        eng_score = sum(1 for kw in self.ENGINEERING_KEYWORDS if kw in combined)
        invoice_score = sum(1 for kw in self.INVOICE_KEYWORDS if kw in combined)
        gov_acad_score = sum(1 for kw in self.GOVERNMENT_ACADEMIC_KEYWORDS if kw in combined)

        scores = {
            "banking_statement": banking_score * 1.5,
            "railway_signalling": railway_score * 1.8,
            "financial_invoice": invoice_score * 1.4,
            "engineering_spec": eng_score * 1.2,
            "government_academic": gov_acad_score * 1.3,
        }

        top_domain, top_score = max(scores.items(), key=lambda x: x[1])

        if top_score < 2.5:
            domain = "general_technical"
            confidence = 0.72
        else:
            domain = top_domain
            confidence = min(0.98, round(0.70 + (top_score * 0.03), 2))

        return {
            "domain": domain,
            "confidence": confidence,
            "domain_label": domain.replace("_", " ").title(),
            "target_columns": self._get_target_columns(domain),
            "scores": {k: round(v, 2) for k, v in scores.items()},
        }

    @staticmethod
    def _get_target_columns(domain: str) -> List[str]:
        if domain == "banking_statement":
            return [
                "Transaction Date", "Value Date", "Reference / Cheque No",
                "Transaction Description", "Debit", "Credit", "Balance",
                "Source Document", "Page Reference"
            ]
        if domain == "railway_signalling":
            return [
                "Signal / Gear ID", "Equipment Type", "Route / Aspect",
                "Interlocking Reference", "Operating Voltage / Spec", "Description", "Status",
                "Source Document", "Page Reference"
            ]
        if domain == "financial_invoice":
            return [
                "Item No", "Description", "HSN/SAC", "Quantity",
                "Unit Price", "Tax Rate", "Total Amount", "Source Document", "Page Reference"
            ]
        if domain == "engineering_spec":
            return [
                "Component ID", "Description", "Value / Rating",
                "Tolerance", "Unit", "Physical Dimensions", "Connection / Pinout",
                "Source Document", "Page Reference"
            ]
        return [
            "Record ID", "Category", "Field Name", "Extracted Value",
            "Unit", "Confidence", "Source Document", "Page Reference"
        ]


class SpecializedDomainExtractor:
    """High-precision multi-page domain extractors for Banking, Railway, Invoices, etc."""

    # Signals strictly match signal prefixes (NEVER track circuits like 101T or point numbers)
    SIGNAL_ID_REGEX = re.compile(
        r"\b((?:SIG|SH|VS|MS|ADV|HOME|STARTER)[-_\s]?\d{1,4}[A-Z]?|S[-_]\d{1,4}[A-Z]?)\b",
        re.IGNORECASE,
    )
    # Track circuits strictly match TC-01, AXT-1, 101T, 24AT
    TRACK_CIRCUIT_REGEX = re.compile(
        r"\b(TC[-_\s]?\d{1,4}[A-Z]?|\d{2,3}[A-Z]?T|AXT[-_\s]?\d{1,3})\b",
        re.IGNORECASE,
    )
    # Point Machines strictly match PM-101, POINT-2, 101A/B
    POINT_REGEX = re.compile(
        r"\b(PM[-_\s]?\d{1,3}|POINT[-_\s]?\d{1,3}|\d{2,3}[A-B]/[A-B])\b",
        re.IGNORECASE,
    )
    DATE_LINE_REGEX = re.compile(r"^\s*(\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{1,2}\s+[A-Za-z]{3}\s+\d{2,4})\b")
    CURRENCY_REGEX = re.compile(r"([0-9]{1,3}(?:,[0-9]{3})*\.[0-9]{2})")

    def extract_banking_records(
        self,
        text_pages_or_str: Any,
        tables: List[Dict[str, Any]],
        page_no: int = 1,
    ) -> List[Dict[str, Any]]:
        """Extracts structured banking transactions from tables across all pages + header metadata."""
        records: List[Dict[str, Any]] = []

        if isinstance(text_pages_or_str, str):
            text_pages = [{"page": page_no, "text": text_pages_or_str}]
        else:
            text_pages = text_pages_or_str or []

        # 1. Extract transaction rows from parsed tables (deterministic)
        for tbl in tables:
            headers = [h.lower() for h in tbl.get("headers", [])]
            rows = tbl.get("rows", [])
            tbl_page = tbl.get("page", page_no)

            date_col = next((i for i, h in enumerate(headers) if "date" in h and "value" not in h), None)
            if date_col is None:
                date_col = next((i for i, h in enumerate(headers) if "date" in h), None)
            val_date_col = next((i for i, h in enumerate(headers) if "value" in h and "date" in h), None)
            desc_col = next(
                (i for i, h in enumerate(headers) if any(w in h for w in ["desc", "particular", "narration", "detail"])),
                None,
            )
            ref_col = next(
                (i for i, h in enumerate(headers) if any(w in h for w in ["ref", "chq", "cheque", "txn"])),
                None,
            )
            debit_col = next(
                (i for i, h in enumerate(headers) if any(w in h for w in ["debit", "withdrawal", "paid out"]) or re.search(r"\bdr\b", h)),
                None,
            )
            credit_col = next(
                (i for i, h in enumerate(headers) if (any(w in h for w in ["credit", "deposit", "paid in"]) or re.search(r"\bcr\b", h)) and "desc" not in h),
                None,
            )
            amt_col = next(
                (i for i, h in enumerate(headers) if any(w in h for w in ["amount", "amt"]) and "bal" not in h),
                None,
            )
            type_col = next(
                (i for i, h in enumerate(headers) if h in ("type", "dr/cr", "d/c", "txn type") or "dr/cr" in h),
                None,
            )
            bal_col = next((i for i, h in enumerate(headers) if "balance" in h), None)

            if date_col is not None and (debit_col is not None or credit_col is not None or bal_col is not None or amt_col is not None):
                for r_idx, row in enumerate(rows):
                    if not row or not any(row):
                        continue
                    tx_date = row[date_col] if date_col < len(row) else ""
                    tx_val_date = row[val_date_col] if val_date_col is not None and val_date_col < len(row) else tx_date
                    tx_desc = row[desc_col] if desc_col is not None and desc_col < len(row) else "Transaction"
                    tx_ref = row[ref_col] if ref_col is not None and ref_col < len(row) else ""
                    tx_debit = row[debit_col] if debit_col is not None and debit_col < len(row) else ""
                    tx_credit = row[credit_col] if credit_col is not None and credit_col < len(row) else ""
                    tx_bal = row[bal_col] if bal_col is not None and bal_col < len(row) else ""

                    # Handle single signed Amount column + optional Type (DR/CR) on unseen bank layouts
                    if amt_col is not None and not tx_debit and not tx_credit and amt_col < len(row):
                        raw_amt = str(row[amt_col] or "").strip()
                        tx_type = str(row[type_col] or "").upper() if type_col is not None and type_col < len(row) else ""
                        is_debit = raw_amt.startswith("-") or (raw_amt.startswith("(") and raw_amt.endswith(")")) or "DR" in tx_type or "DEBIT" in tx_type
                        clean_amt = raw_amt.strip("()-+ $€£₹")
                        if clean_amt and re.search(r"\d", clean_amt):
                            if is_debit:
                                tx_debit = clean_amt
                            else:
                                tx_credit = clean_amt

                    # Skip repeated headers inside merged tables
                    if str(tx_date).lower().strip() in ("date", "transaction date", "posting date"):
                        continue

                    if tx_date and (tx_debit or tx_credit or tx_bal):
                        records.append({
                            "category": "Banking Transactions",
                            "field_name": f"{tx_date} - {tx_desc[:40]}",
                            "value": f"Ref: {tx_ref or '-'} | Debit: {tx_debit or '0.00'} | Credit: {tx_credit or '0.00'} | Balance: {tx_bal}",
                            "unit": "Currency",
                            "confidence": 0.96,
                            "page_number": tbl_page,
                            "source_type": "table",
                            "validation_status": "valid",
                            "structured_row": {
                                "Transaction Date": tx_date,
                                "Value Date": tx_val_date,
                                "Reference / Cheque No": tx_ref,
                                "Transaction Description": tx_desc,
                                "Debit": tx_debit,
                                "Credit": tx_credit,
                                "Balance": tx_bal,
                            },
                        })

        # 2. Extract Account / Bank Metadata from ALL pages
        for tp in text_pages:
            pno = tp.get("page", page_no)
            txt = tp.get("text", "")
            for label, pattern in [
                ("Account Number", r"(?:Account|A/C|Acc)\s*(?:Number|No|#)?\s*[:=]?\s*([0-9A-Z\-]{8,22})"),
                ("IFSC / Branch Code", r"(?:IFSC|SWIFT|Sort\s*Code|Branch\s*Code)[^:=\n]*[:=]\s*([A-Z0-9]{6,15})"),
                ("Opening Balance", r"Opening\s*Balance\s*[:=]?\s*(?:[$€£₹]|USD|INR)?\s*([0-9,]+\.\d{2})"),
                ("Closing Balance", r"(?:Closing|Current)\s*Balance\s*[:=]?\s*(?:[$€£₹]|USD|INR)?\s*([0-9,]+\.\d{2})"),
            ]:
                m = re.search(pattern, txt, re.IGNORECASE)
                if m:
                    records.append({
                        "category": "Account Metadata",
                        "field_name": label,
                        "value": m.group(1).strip(),
                        "unit": "Currency" if "Balance" in label else None,
                        "confidence": 0.95,
                        "page_number": pno,
                        "source_type": "text",
                        "validation_status": "valid",
                    })

        return records

    def extract_railway_records(
        self,
        text_pages_or_str: Any,
        tables: List[Dict[str, Any]],
        diagram_analyses: List[Dict[str, Any]],
        page_no: int = 1,
    ) -> List[Dict[str, Any]]:
        """Extracts railway signalling gear, control tables, and diagram nodes across all pages."""
        records: List[Dict[str, Any]] = []
        seen_gears = set()

        if isinstance(text_pages_or_str, str):
            text_pages = [{"page": page_no, "text": text_pages_or_str}]
        else:
            text_pages = text_pages_or_str or []

        # 1. Control & Equipment Tables FIRST — preserve actual table headers cleanly (no rigid fixed template!)
        for tbl in tables:
            headers = [str(h).strip() for h in tbl.get("headers", [])]
            tbl_page = tbl.get("page", page_no)

            for row in tbl.get("rows", []):
                if not row or not any(row):
                    continue
                row_map = {
                    headers[i]: str(row[i]).strip()
                    for i in range(min(len(headers), len(row)))
                }
                first_non_empty = next((str(c).strip() for c in row if str(c).strip()), "")
                if not first_non_empty:
                    continue
                seen_gears.add(first_non_empty.upper())
                records.append({
                    "category": "Technical Signal / Control Table",
                    "field_name": first_non_empty,
                    "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v),
                    "unit": None,
                    "confidence": float(tbl.get("confidence", 0.94)),
                    "page_number": tbl_page,
                    "source_type": "table",
                    "validation_status": "valid",
                    "structured_row": row_map,
                })

        # 2. Standalone Signal / Gear designators found in prose (preserve only factual observed context; never invent specs)
        for tp in text_pages:
            pno = tp.get("page", page_no)
            txt = tp.get("text", "")

            for line in txt.splitlines():
                clean_line = line.strip()
                if not clean_line:
                    continue
                for label_type, rx in [
                    ("Signal", self.SIGNAL_ID_REGEX),
                    ("Track Circuit", self.TRACK_CIRCUIT_REGEX),
                    ("Point Machine", self.POINT_REGEX),
                ]:
                    for m in rx.finditer(clean_line):
                        ent_id = m.group(1).upper().strip()
                        if ent_id in seen_gears or ent_id in {"SIL-4"}:
                            continue
                        seen_gears.add(ent_id)
                        records.append({
                            "category": f"Technical {label_type}",
                            "field_name": ent_id,
                            "value": clean_line[:180],
                            "unit": None,
                            "confidence": 0.85,
                            "page_number": pno,
                            "source_type": "signal",
                            "validation_status": "valid",
                            "structured_row": {
                                "Signal ID": ent_id,
                                "Signal Type": label_type,
                                "Context / Indication": clean_line[:180],
                            },
                        })

        return records

    def extract_invoice_records(
        self, text_pages: List[Dict[str, Any]], tables: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Extracts structured invoice line items and totals."""
        records: List[Dict[str, Any]] = []
        for tbl in tables:
            headers = [str(h).strip() for h in tbl.get("headers", [])]
            h_lower = [h.lower() for h in headers]
            if any("qty" in h or "quantity" in h or "amount" in h or "price" in h for h in h_lower):
                for idx, row in enumerate(tbl.get("rows", []), 1):
                    if not row or not any(row):
                        continue
                    row_map = {headers[i]: row[i] for i in range(min(len(headers), len(row)))}
                    records.append({
                        "category": "Invoice Line Items",
                        "field_name": f"Line {idx}: {row[0][:35]}",
                        "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v),
                        "unit": "Currency",
                        "confidence": 0.94,
                        "page_number": tbl.get("page", 1),
                        "source_type": "table",
                        "validation_status": "valid",
                        "structured_row": row_map,
                    })
        return records
