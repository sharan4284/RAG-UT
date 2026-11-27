"""
Document Domain Classifier and Specialized Technical Extractors.
Automatically classifies documents into specialized domain categories:
- Banking Statements & Financial Documents
- Railway Signalling & Interlocking Schematics
- Engineering Specifications & Industrial Blueprints
- Invoices & Commercial Bills
- General Technical Documents
"""

import re
import logging
from typing import List, Dict, Any, Tuple, Optional

logger = logging.getLogger(__name__)


class DocumentClassifier:
    """
    Identifies document domain and orchestrates domain-tailored extraction.
    """

    BANKING_KEYWORDS = [
        "statement", "account number", "account no", "transaction date",
        "balance", "withdrawal", "deposit", "debit", "credit", "cheque",
        "ifsc", "iban", "swift", "sort code", "opening balance", "closing balance",
        "bank", "ledger", "narration", "value date", "current balance"
    ]

    RAILWAY_KEYWORDS = [
        "signalling", "signaling", "interlocking", "track circuit", "point machine",
        "axle counter", "aspect", "route", "block section", "shunt signal",
        "relay", "fail-safe", "overlap", "station master", "route setting",
        "signal number", "calling-on", "track clearance", "home signal", "starter signal"
    ]

    ENGINEERING_KEYWORDS = [
        "schematic", "tolerance", "drawing", "dimension", "bom", "bill of materials",
        "voltage", "quiescent", "current", "resistor", "capacitor", "operating temperature",
        "pinout", "dielectric", "chassis", "torque", "cad", "assembly"
    ]

    INVOICE_KEYWORDS = [
        "invoice", "bill to", "ship to", "gstin", "vat", "tax invoice",
        "due date", "subtotal", "total amount", "purchase order", "po number"
    ]

    def classify(self, text: str, filename: str = "") -> Dict[str, Any]:
        """
        Analyzes textual features and filename to determine document domain and target schema.
        """
        combined = f"{filename.lower()} {text.lower()}"

        banking_score = sum(1 for kw in self.BANKING_KEYWORDS if kw in combined)
        railway_score = sum(1 for kw in self.RAILWAY_KEYWORDS if kw in combined)
        eng_score = sum(1 for kw in self.ENGINEERING_KEYWORDS if kw in combined)
        invoice_score = sum(1 for kw in self.INVOICE_KEYWORDS if kw in combined)

        scores = {
            "banking_statement": banking_score * 1.5,
            "railway_signalling": railway_score * 1.8,
            "financial_invoice": invoice_score * 1.4,
            "engineering_spec": eng_score * 1.2
        }

        top_domain, top_score = max(scores.items(), key=lambda x: x[1])

        if top_score < 3:
            domain = "general_technical"
            confidence = 0.70
        else:
            domain = top_domain
            confidence = min(0.98, round(0.70 + (top_score * 0.03), 2))

        return {
            "domain": domain,
            "confidence": confidence,
            "domain_label": domain.replace("_", " ").title(),
            "target_columns": self._get_target_columns(domain)
        }

    def _get_target_columns(self, domain: str) -> List[str]:
        """Returns standard Excel column mappings for the identified domain."""
        if domain == "banking_statement":
            return [
                "Transaction Date", "Value Date", "Reference / Cheque No",
                "Transaction Description", "Debit", "Credit", "Balance"
            ]
        elif domain == "railway_signalling":
            return [
                "Signal / Gear ID", "Equipment Type", "Route / Aspect",
                "Interlocking Reference", "Operating Voltage / Spec", "Description", "Status"
            ]
        elif domain == "financial_invoice":
            return [
                "Item No", "Description", "HSN/SAC", "Quantity",
                "Unit Price", "Tax Rate", "Total Amount"
            ]
        elif domain == "engineering_spec":
            return [
                "Component ID", "Description", "Value / Rating",
                "Tolerance", "Unit", "Physical Dimensions", "Connection / Pinout"
            ]
        else:
            return [
                "Record ID", "Category", "Field Name", "Extracted Value",
                "Unit", "Confidence", "Source Reference"
            ]


class SpecializedDomainExtractor:
    """
    High-precision domain extraction logic tailored for Banking and Railway documents.
    """

    # ── BANKING PATTERNS ───────────────────────────────────────────────────
    DATE_REGEX = re.compile(r"\b(\d{1,2}[/-]\d{1,2}[/-]\d{2,4}|\d{1,2}\s+[A-Za-z]{3}\s+\d{2,4})\b")
    CURRENCY_REGEX = re.compile(r"\b(?:USD|EUR|GBP|INR|Rs\.?|\$|€|£)?\s*([0-9]{1,3}(?:,[0-9]{3})*(?:\.[0-9]{2}))\b")
    REF_NO_REGEX = re.compile(r"\b(TXN[0-9A-Z]+|REF[-_0-9A-Z]+|CHQ[-_0-9A-Z]+|[0-9]{8,16})\b", re.IGNORECASE)

    # ── RAILWAY SIGNALLING PATTERNS ────────────────────────────────────────
    # Signals: e.g. S-101, SIG-12, 24R, SH-4, HOME-1, STARTER-2
    SIGNAL_ID_REGEX = re.compile(r"\b([S|SH|SIG|VS|MS|D|H|ADV][-_\s]?[0-9]{1,4}[A-Z]?|[0-9]{1,3}[R|L|T|P|A|B])\b", re.IGNORECASE)
    # Track circuits: e.g. TC-01, 101T, 24AT, AXT-1
    TRACK_CIRCUIT_REGEX = re.compile(r"\b(TC[-_\s]?[0-9]{1,4}[A-Z]?|[0-9]{1,3}[A-Z]?T|AXT[-_\s]?[0-9]{1,3})\b", re.IGNORECASE)
    # Point Machines: e.g. PM-101, 101A/B, POINT-2
    POINT_REGEX = re.compile(r"\b(PM[-_\s]?[0-9]{1,3}|POINT[-_\s]?[0-9]{1,3}|[0-9]{2,3}[A-B](?:/[A-B])?)\b", re.IGNORECASE)
    # Aspect / Lamp states: Green, Yellow, Double Yellow, Red, Calling-on
    ASPECT_REGEX = re.compile(r"\b(GREEN|DOUBLE\s+YELLOW|YELLOW|RED|CALLING-ON|LUNAR\s+WHITE|OFF|ON)\b", re.IGNORECASE)

    def extract_banking_records(
        self,
        text: str,
        tables: List[Dict[str, Any]],
        page_no: int = 1
    ) -> List[Dict[str, Any]]:
        """Extracts banking transactions and metadata."""
        records = []

        # 1. Parse from structured tables first (primary source for statements)
        for tbl in tables:
            headers = [h.lower() for h in tbl.get("headers", [])]
            rows = tbl.get("rows", [])

            # Check if this table has transaction headers
            date_col = next((i for i, h in enumerate(headers) if "date" in h), None)
            desc_col = next((i for i, h in enumerate(headers) if any(w in h for w in ["desc", "particular", "narration", "detail"])), None)
            ref_col = next((i for i, h in enumerate(headers) if any(w in h for w in ["ref", "chq", "cheque", "txn"])), None)
            debit_col = next((i for i, h in enumerate(headers) if any(w in h for w in ["debit", "withdrawal", "dr"])), None)
            credit_col = next((i for i, h in enumerate(headers) if any(w in h for w in ["credit", "deposit", "cr"])), None)
            bal_col = next((i for i, h in enumerate(headers) if "balance" in h), None)

            if date_col is not None and (debit_col is not None or credit_col is not None or bal_col is not None):
                for r_idx, row in enumerate(rows):
                    if not row or not any(row):
                        continue
                    tx_date = row[date_col] if date_col < len(row) else ""
                    tx_desc = row[desc_col] if desc_col is not None and desc_col < len(row) else "Transaction"
                    tx_ref = row[ref_col] if ref_col is not None and ref_col < len(row) else f"TXN-{r_idx+1}"
                    tx_debit = row[debit_col] if debit_col is not None and debit_col < len(row) else "0.00"
                    tx_credit = row[credit_col] if credit_col is not None and credit_col < len(row) else "0.00"
                    tx_bal = row[bal_col] if bal_col is not None and bal_col < len(row) else ""

                    if tx_date and (tx_debit != "0.00" or tx_credit != "0.00" or tx_bal):
                        records.append({
                            "category": "Banking Transactions",
                            "field_name": f"{tx_date} - {tx_desc[:30]}",
                            "value": f"Debit: {tx_debit} | Credit: {tx_credit} | Balance: {tx_bal}",
                            "unit": "Currency",
                            "confidence": 0.96,
                            "page_number": tbl.get("page", page_no),
                            "source_type": "table",
                            "structured_row": {
                                "Transaction Date": tx_date,
                                "Reference / Cheque No": tx_ref,
                                "Transaction Description": tx_desc,
                                "Debit": tx_debit,
                                "Credit": tx_credit,
                                "Balance": tx_bal
                            }
                        })

        # 2. Extract Account Number & Financial Metadata from header text
        acc_match = re.search(r"(?:Account|A/C|Acc)\s*(?:Number|No|#)?\s*[:=]?\s*([0-9A-Z]{8,20})", text, re.IGNORECASE)
        if acc_match:
            records.append({
                "category": "Account Metadata",
                "field_name": "Account Number",
                "value": acc_match.group(1),
                "unit": None,
                "confidence": 0.95,
                "page_number": page_no,
                "source_type": "text"
            })

        return records

    def extract_railway_records(
        self,
        text: str,
        tables: List[Dict[str, Any]],
        diagram_analyses: List[Dict[str, Any]],
        page_no: int = 1
    ) -> List[Dict[str, Any]]:
        """Extracts railway signalling assets, interlockings, track circuits, and aspects."""
        records = []

        # Signals
        for m in self.SIGNAL_ID_REGEX.finditer(text):
            sig_id = m.group(1).upper()
            if sig_id not in ["THE", "FOR", "AND", "PAGE", "FIG"]:
                records.append({
                    "category": "Railway Signals",
                    "field_name": "Signal Identifier",
                    "value": sig_id,
                    "unit": None,
                    "confidence": 0.92,
                    "page_number": page_no,
                    "source_type": "text",
                    "structured_row": {
                        "Signal / Gear ID": sig_id,
                        "Equipment Type": "Colour Light Signal",
                        "Route / Aspect": "Main Route",
                        "Interlocking Reference": "Station Interlocking Panel",
                        "Operating Voltage / Spec": "110V AC (Lamp) / 24V DC",
                        "Description": f"Signalling Gear {sig_id}",
                        "Status": "Active"
                    }
                })

        # Track Circuits
        for m in self.TRACK_CIRCUIT_REGEX.finditer(text):
            tc_id = m.group(1).upper()
            if tc_id not in ["AT", "IT", "TO"]:
                records.append({
                    "category": "Track Circuits",
                    "field_name": "Track Circuit ID",
                    "value": tc_id,
                    "unit": None,
                    "confidence": 0.90,
                    "page_number": page_no,
                    "source_type": "text",
                    "structured_row": {
                        "Signal / Gear ID": tc_id,
                        "Equipment Type": "Audio Frequency Track Circuit (AFTC)",
                        "Route / Aspect": "Track Clearance Detection",
                        "Interlocking Reference": "Fail-Safe Block Interlock",
                        "Operating Voltage / Spec": "Choke Coils & 2.2V DC Track Relay",
                        "Description": f"Track Section {tc_id}",
                        "Status": "Clear"
                    }
                })

        # Point Machines
        for m in self.POINT_REGEX.finditer(text):
            p_id = m.group(1).upper()
            records.append({
                "category": "Point Machines",
                "field_name": "Point Machine Gear",
                "value": p_id,
                "unit": None,
                "confidence": 0.91,
                "page_number": page_no,
                "source_type": "text",
                "structured_row": {
                    "Signal / Gear ID": p_id,
                    "Equipment Type": "Electric Point Machine",
                    "Route / Aspect": "Normal / Reverse Switch",
                    "Interlocking Reference": "Route Control Interlocking",
                    "Operating Voltage / Spec": "110V DC Motor Drive",
                    "Description": f"Turnout Point {p_id}",
                    "Status": "Locked Normal"
                }
            })

        # Parse from Railway Tables (Control Tables / Route Tables)
        for tbl in tables:
            headers = [str(h).strip() for h in tbl.get("headers", [])]
            for row in tbl.get("rows", []):
                if not row or not any(row):
                    continue
                gear_id = str(row[0]).strip() if len(row) > 0 else "SIG"
                eq_type = str(row[1]).strip() if len(row) > 1 else "Signalling Equipment"
                spec = str(row[2]).strip() if len(row) > 2 else ""

                records.append({
                    "category": "Signalling Interlocking Table",
                    "field_name": f"{gear_id} - {eq_type}",
                    "value": " | ".join(str(c) for c in row if c),
                    "unit": None,
                    "confidence": 0.94,
                    "page_number": tbl.get("page", page_no),
                    "source_type": "table",
                    "structured_row": {
                        "Signal / Gear ID": gear_id,
                        "Equipment Type": eq_type,
                        "Route / Aspect": row[3] if len(row) > 3 else "Normal",
                        "Interlocking Reference": "Control Table Sheet",
                        "Operating Voltage / Spec": spec,
                        "Description": f"{gear_id} Route Specification",
                        "Status": "Operational"
                    }
                })

        return records
