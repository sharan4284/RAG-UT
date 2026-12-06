"""
Document Domain Classifier and Specialized Technical Extractors.
Classifies uploaded documents by content and executes multi-page,
domain-tailored structured extraction without fabricating missing data.
"""

import re
import logging
from typing import List, Dict, Any, Optional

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
        "axle counter", "block section", "shunt signal", "fail-safe", "station master",
        "route setting", "signal number", "calling-on", "track clearance", "home signal",
        "starter signal", "cenelec", "sil-4", "railway signal", "signal aspect", "semaphor",
    ]

    ENGINEERING_KEYWORDS = [
        "schematic", "tolerance", "drawing", "dimension", "bom", "bill of materials",
        "voltage", "quiescent", "resistor", "capacitor", "operating temperature",
        "pinout", "dielectric", "chassis", "torque", "cad", "assembly", "microcontroller"
    ]

    INVOICE_KEYWORDS = [
        "invoice", "bill to", "ship to", "gstin", "vat", "tax invoice",
        "due date", "subtotal", "total amount", "purchase order", "po number", "unit price"
    ]

    INVENTORY_KEYWORDS = [
        "inventory", "stock", "sku", "warehouse", "reorder", "qty on hand",
        "quantity on hand", "supplier", "stock count", "bin location", "unit cost"
    ]

    EXPENSE_KEYWORDS = [
        "expense", "reimbursement", "claim", "receipt", "travel expense",
        "employee", "payment method", "approval status", "per diem", "corporate card"
    ]

    ACADEMIC_KEYWORDS = [
        "attendance", "attendence", "atten (%)", "atten %", "assessment report",
        "internal assessment", "register no", "name of the student", "student",
        "academic year", "semester", "regulations", "class advisor",
        "cia attendance", "cia i", "cia ii", "mark details", "marks (out of",
        "mark (out off", "subject code", "subject name", "overall attendance",
        "controller of examinations", "autonomous institution", "marksheet", "cgpa", "gpa",
    ]

    GOVERNMENT_ACADEMIC_KEYWORDS = [
        "ministry", "department of", "government", "university", "college",
        "syllabus", "curriculum", "transcript", "ordinance", "circular", "gazette"
    ]

    def classify(
        self,
        text: str,
        filename: str = "",
        tables: Optional[List[Dict[str, Any]]] = None,
        is_scanned_doc: bool = False,
    ) -> Dict[str, Any]:
        top_text = text[:2000].lower()
        table_header_text = " ".join(
            " ".join(str(h or "") for h in (t.get("headers") or []))
            for t in (tables or [])[:12]
        ).lower()
        combined = f"{filename.lower()} {top_text} {table_header_text} {text.lower()}"

        banking_score = sum(1 for kw in self.BANKING_KEYWORDS if kw in combined)
        railway_score = sum(1 for kw in self.RAILWAY_KEYWORDS if kw in combined)
        eng_score = sum(1 for kw in self.ENGINEERING_KEYWORDS if kw in combined)
        invoice_score = sum(1 for kw in self.INVOICE_KEYWORDS if kw in combined)
        inventory_score = sum(1 for kw in self.INVENTORY_KEYWORDS if kw in combined)
        expense_score = sum(1 for kw in self.EXPENSE_KEYWORDS if kw in combined)
        academic_score = sum(1 for kw in self.ACADEMIC_KEYWORDS if kw in combined)
        gov_acad_score = sum(1 for kw in self.GOVERNMENT_ACADEMIC_KEYWORDS if kw in combined)

        # Strong structural boosts from title + actual extracted table headers
        title_boost_acad = sum(
            1.2 for kw in ("assessment report", "attendance details", "attendence details", "mark details", "cia ")
            if kw in top_text or kw in filename.lower()
        )
        hdr_boost_acad = sum(
            1.2 for kw in ("register", "name of the student", "atten", "mark", "subject")
            if kw in table_header_text
        )
        hdr_boost_bank = sum(1.0 for kw in ("debit", "credit", "balance") if kw in table_header_text)
        hdr_boost_inv = sum(1.0 for kw in ("qty", "unit price", "invoice") if kw in table_header_text)

        scores = {
            "academic_attendance": academic_score * 1.6 + title_boost_acad + hdr_boost_acad + (gov_acad_score * 0.4 if academic_score >= 2 else 0.0),
            "banking_statement": banking_score * 1.5 + hdr_boost_bank,
            "financial_invoice": invoice_score * 1.45 + hdr_boost_inv,
            "expense_report": expense_score * 1.45,
            "inventory_stock": inventory_score * 1.45,
            "railway_signalling": railway_score * 1.8,
            "engineering_spec": eng_score * 1.2,
            "government_academic": gov_acad_score * 1.2,
        }

        # Guard: Do not let minor stray railway words hijack strongly academic/financial/invoice documents
        if scores["academic_attendance"] >= 4.0 or scores["financial_invoice"] >= 4.0 or scores["banking_statement"] >= 4.0:
            if scores["railway_signalling"] < 5.0:
                scores["railway_signalling"] = 0.0

        top_domain, top_score = max(scores.items(), key=lambda x: x[1])
        total_table_rows = sum(len(t.get("rows") or []) for t in (tables or []))

        if top_score < 2.5:
            if total_table_rows >= 4:
                domain = "spreadsheet_tabular"
                confidence = min(0.92, round(0.76 + min(total_table_rows, 50) * 0.003, 2))
            elif is_scanned_doc:
                domain = "scanned_document"
                confidence = 0.74
            else:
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
                "Invoice Number", "Invoice Date", "Vendor", "Item / Description",
                "Quantity", "Unit Price", "Total Amount", "Validation Status"
            ]
        if domain == "inventory_stock":
            return [
                "SKU / Item Code", "Product Name", "Quantity", "Unit Price",
                "Total Value", "Supplier", "Validation Status"
            ]
        if domain == "expense_report":
            return [
                "Date", "Employee", "Category", "Description",
                "Amount", "Tax", "Payment Method", "Approval Status"
            ]
        if domain == "engineering_spec":
            return [
                "Component ID", "Description", "Value / Rating",
                "Tolerance", "Unit", "Physical Dimensions", "Connection / Pinout",
                "Source Document", "Page Reference"
            ]
        if domain == "academic_attendance":
            return [
                "S.NO.", "REGISTER NO.", "NAME OF THE STUDENT",
                "Assessment Report No.", "Assessment Report Period",
                "Subject / Component Metrics", "Validation Status",
            ]
        if domain == "spreadsheet_tabular":
            return [
                "Row No.", "Table Section", "Structured Columns", "Validation Status",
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

        # 1b. OCR / unbordered banking text line fallback when tables missed rows
        if not any(r.get("category") == "Banking Transactions" for r in records):
            line_rx = re.compile(
                r"^\s*(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4}|\d{1,2}\s+[A-Za-z]{3}\s+\d{2,4})\s+"
                r"(.+?)\s+([+-]?(?:[$€£₹]\s*)?\d[\d,]*\.\d{2})\s*(DR|CR|DEBIT|CREDIT)?(?:\s+([+-]?(?:[$€£₹]\s*)?\d[\d,]*\.\d{2}))?\s*$",
                re.IGNORECASE,
            )
            for tp in text_pages:
                pno = tp.get("page", page_no)
                for ln in str(tp.get("text") or "").splitlines():
                    m = line_rx.match(ln.strip())
                    if not m:
                        continue
                    tx_date, tx_desc, amt1, drcr, bal = m.groups()
                    amt1_clean = amt1.replace(",", "").strip("$€£₹ ")
                    tx_debit, tx_credit = "", ""
                    if drcr and ("DR" in drcr.upper() or "DEBIT" in drcr.upper()):
                        tx_debit = amt1_clean
                    elif drcr and ("CR" in drcr.upper() or "CREDIT" in drcr.upper()):
                        tx_credit = amt1_clean
                    elif amt1.strip().startswith("-"):
                        tx_debit = amt1_clean.lstrip("-")
                    else:
                        tx_credit = amt1_clean
                    tx_bal = bal.replace(",", "").strip("$€£₹ ") if bal else ""
                    records.append({
                        "category": "Banking Transactions",
                        "field_name": f"{tx_date} - {tx_desc.strip()[:40]}",
                        "value": f"Debit: {tx_debit or '0.00'} | Credit: {tx_credit or '0.00'} | Balance: {tx_bal}",
                        "unit": "Currency",
                        "confidence": 0.87,
                        "page_number": pno,
                        "source_type": "table",
                        "validation_status": "valid",
                        "structured_row": {
                            "Transaction Date": tx_date.strip(),
                            "Value Date": tx_date.strip(),
                            "Reference / Cheque No": "",
                            "Transaction Description": " ".join(tx_desc.split()),
                            "Debit": tx_debit,
                            "Credit": tx_credit,
                            "Balance": tx_bal,
                        },
                    })

        # Validate sequential running balances where numeric values exist
        prev_bal: Optional[float] = None
        for r in records:
            if r.get("category") != "Banking Transactions":
                continue
            sr = r.get("structured_row") or {}
            try:
                cur_bal = float(str(sr.get("Balance") or "").replace(",", "").strip("$€£₹ "))
            except ValueError:
                prev_bal = None
                continue
            try:
                dr_v = float(str(sr.get("Debit") or "0").replace(",", "").strip("$€£₹ ") or "0")
                cr_v = float(str(sr.get("Credit") or "0").replace(",", "").strip("$€£₹ ") or "0")
                if prev_bal is not None and (dr_v > 0 or cr_v > 0):
                    expected = round(prev_bal - dr_v + cr_v, 2)
                    if abs(expected - cur_bal) > 0.05:
                        r["validation_status"] = "needs_review"
                        r["validation_note"] = f"Running balance mismatch: expected {expected:.2f}, got {cur_bal:.2f}"
                prev_bal = cur_bal
            except ValueError:
                prev_bal = cur_bal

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

    def extract_expense_records(
        self, text_pages: List[Dict[str, Any]], tables: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Extracts structured expense report items (Date, Employee, Category, Description, Amount, Tax, Payment Method, Approval Status)."""
        records: List[Dict[str, Any]] = []
        full_text = "\n".join(str(tp.get("text") or "") for tp in (text_pages or []))
        emp_m = re.search(r"(?:Employee(?:\s*Name)?|Claimant|Submitted\s*By)\s*[:\-]\s*([A-Za-z .'\-]{3,50})", full_text, re.IGNORECASE)
        emp_name = emp_m.group(1).strip().split("\n")[0] if emp_m else ""

        for tbl in tables:
            headers = [str(h).strip() for h in tbl.get("headers", [])]
            h_lower = [h.lower() for h in headers]
            if not any(k in " ".join(h_lower) for k in ("expense", "category", "amount", "tax", "payment", "employee", "date")):
                continue
            for idx, row in enumerate(tbl.get("rows", []), 1):
                if not row or not any(row):
                    continue
                row_map = {headers[i]: str(row[i]).strip() for i in range(min(len(headers), len(row)))}
                if emp_name and not any("employee" in k.lower() for k in row_map):
                    row_map["Employee"] = emp_name
                records.append({
                    "category": "Expense Report",
                    "field_name": f"Expense {idx}: {str(row[0])[:35]}",
                    "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v),
                    "unit": "Currency",
                    "confidence": 0.94,
                    "page_number": tbl.get("page", 1),
                    "source_type": "table",
                    "validation_status": "valid",
                    "structured_row": row_map,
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

    def extract_expense_records(
        self, text_pages: List[Dict[str, Any]], tables: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Extracts structured expense report items (Date, Employee, Category, Description, Amount, Tax, Payment Method, Approval Status)."""
        records: List[Dict[str, Any]] = []
        full_text = "\n".join(str(tp.get("text") or "") for tp in (text_pages or []))
        emp_m = re.search(r"(?:Employee(?:\s*Name)?|Claimant|Submitted\s*By)\s*[:\-]\s*([A-Za-z .'\-]{3,50})", full_text, re.IGNORECASE)
        emp_name = emp_m.group(1).strip().split("\n")[0] if emp_m else ""

        for tbl in tables:
            headers = [str(h).strip() for h in tbl.get("headers", [])]
            h_lower = [h.lower() for h in headers]
            if not any(k in " ".join(h_lower) for k in ("expense", "category", "amount", "tax", "payment", "employee", "date")):
                continue
            for idx, row in enumerate(tbl.get("rows", []), 1):
                if not row or not any(row):
                    continue
                row_map = {headers[i]: str(row[i]).strip() for i in range(min(len(headers), len(row)))}
                if emp_name and not any("employee" in k.lower() for k in row_map):
                    row_map["Employee"] = emp_name
                records.append({
                    "category": "Expense Report",
                    "field_name": f"Expense {idx}: {str(row[0])[:35]}",
                    "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v),
                    "unit": "Currency",
                    "confidence": 0.94,
                    "page_number": tbl.get("page", 1),
                    "source_type": "table",
                    "validation_status": "valid",
                    "structured_row": row_map,
                })
        return records

    @staticmethod
    def _to_num(val: Any) -> Optional[float]:
        if val is None:
            return None
        s = re.sub(r"[$€£₹,\s]", "", str(val))
        if re.fullmatch(r"[+-]?\d+(?:\.\d+)?", s):
            try:
                return float(s)
            except ValueError:
                return None
        return None

    def extract_invoice_records(
        self, text_pages: List[Dict[str, Any]], tables: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Extracts invoice header details + individual line items with calculation validation."""
        records: List[Dict[str, Any]] = []
        full_text = "\n".join(str(tp.get("text") or "") for tp in (text_pages or []))

        inv_no_m = re.search(r"(?:Invoice\s*(?:No\.?|Number|#)|Bill\s*No\.?)\s*[:\-]?\s*([A-Z0-9\-/]{3,32})", full_text, re.IGNORECASE)
        inv_dt_m = re.search(r"(?:Invoice\s*Date|Bill\s*Date|Date)\s*[:\-]?\s*(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4})", full_text, re.IGNORECASE)
        vendor_m = re.search(r"(?:Vendor|Supplier|Billed\s*By|From)\s*[:\-]\s*([A-Za-z0-9 &.,'\-]{3,60})", full_text, re.IGNORECASE)

        inv_no = inv_no_m.group(1).strip() if inv_no_m else ""
        inv_date = inv_dt_m.group(1).strip() if inv_dt_m else ""
        vendor = vendor_m.group(1).strip().split("\n")[0] if vendor_m else ""

        for tbl in tables:
            headers = [str(h).strip() for h in tbl.get("headers", [])]
            h_lower = [h.lower() for h in headers]
            if any(any(tok in h for tok in ("qty", "quantity", "amount", "price", "total", "cost", "rate", "item")) for h in h_lower):
                qty_idx = next((i for i, h in enumerate(h_lower) if "qty" in h or "quantity" in h), None)
                price_idx = next((i for i, h in enumerate(h_lower) if any(k in h for k in ("unit price", "unit cost", "rate", "price")) and "total" not in h), None)
                tot_idx = next((i for i, h in enumerate(h_lower) if any(k in h for k in ("total", "amount", "line total")) and "sub" not in h), None)

                for idx, row in enumerate(tbl.get("rows", []), 1):
                    if not row or not any(row):
                        continue
                    row_map = {headers[i]: str(row[i]).strip() for i in range(min(len(headers), len(row)))}
                    if inv_no and not any("invoice" in k.lower() for k in row_map):
                        row_map = {"Invoice Number": inv_no, **row_map}
                    if vendor and not any("vendor" in k.lower() or "supplier" in k.lower() for k in row_map):
                        row_map["Vendor"] = vendor
                    if inv_date and not any("date" in k.lower() for k in row_map):
                        row_map["Invoice Date"] = inv_date

                    v_status = "valid"
                    v_note = None
                    if qty_idx is not None and price_idx is not None and tot_idx is not None:
                        q_v = self._to_num(row[qty_idx] if qty_idx < len(row) else None)
                        p_v = self._to_num(row[price_idx] if price_idx < len(row) else None)
                        t_v = self._to_num(row[tot_idx] if tot_idx < len(row) else None)
                        if q_v is not None and p_v is not None and t_v is not None:
                            exp = round(q_v * p_v, 2)
                            if abs(exp - t_v) > max(0.05, abs(exp) * 0.25):
                                v_status = "needs_review"
                                v_note = f"Line total mismatch: {q_v} * {p_v} = {exp:.2f} vs {t_v:.2f}"

                    records.append({
                        "category": "Invoice Line Items",
                        "field_name": f"Line {idx}: {str(row[0])[:35]}",
                        "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v),
                        "unit": "Currency",
                        "confidence": 0.94,
                        "page_number": tbl.get("page", 1),
                        "source_type": "table",
                        "validation_status": v_status,
                        "validation_note": v_note,
                        "structured_row": row_map,
                    })

        # Unbordered / OCR invoice line-item fallback when tables are empty
        if not records:
            inv_line_rx = re.compile(
                r"^\s*([A-Za-z0-9][A-Za-z0-9\s\-/,&()]{3,48})\s+(\d+(?:\.\d+)?)\s+[$€£₹]?(\d[\d,]*(?:\.\d{1,2})?)\s+[$€£₹]?(\d[\d,]*(?:\.\d{1,2})?)\s*$"
            )
            for tp in (text_pages or []):
                pno = int(tp.get("page", 1))
                for idx, ln in enumerate(str(tp.get("text") or "").splitlines(), 1):
                    m = inv_line_rx.match(ln.strip())
                    if not m:
                        continue
                    desc, qty_s, price_s, tot_s = m.groups()
                    q_v, p_v, t_v = self._to_num(qty_s), self._to_num(price_s), self._to_num(tot_s)
                    v_status = "valid"
                    v_note = None
                    if q_v is not None and p_v is not None and t_v is not None and abs(round(q_v * p_v, 2) - t_v) > 0.05:
                        v_status = "needs_review"
                        v_note = f"Line calculation mismatch: {q_v} * {p_v} != {t_v}"
                    srow = {
                        **({"Invoice Number": inv_no} if inv_no else {}),
                        **({"Invoice Date": inv_date} if inv_date else {}),
                        **({"Vendor": vendor} if vendor else {}),
                        "Item / Description": desc.strip(),
                        "Quantity": qty_s,
                        "Unit Price": price_s.replace(",", ""),
                        "Total Amount": tot_s.replace(",", ""),
                    }
                    records.append({
                        "category": "Invoice Line Items",
                        "field_name": f"Line {idx}: {desc.strip()[:35]}",
                        "value": " | ".join(f"{k}: {v}" for k, v in srow.items() if v),
                        "unit": "Currency",
                        "confidence": 0.88,
                        "page_number": pno,
                        "source_type": "table",
                        "validation_status": v_status,
                        "validation_note": v_note,
                        "structured_row": srow,
                    })
        return records

    def extract_expense_records(
        self, text_pages: List[Dict[str, Any]], tables: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Extracts structured expense report items (Date, Employee, Category, Description, Amount, Tax, Payment Method, Approval Status)."""
        records: List[Dict[str, Any]] = []
        full_text = "\n".join(str(tp.get("text") or "") for tp in (text_pages or []))
        emp_m = re.search(r"(?:Employee(?:\s*Name)?|Claimant|Submitted\s*By)\s*[:\-]\s*([A-Za-z .'\-]{3,50})", full_text, re.IGNORECASE)
        emp_name = emp_m.group(1).strip().split("\n")[0] if emp_m else ""

        for tbl in tables:
            headers = [str(h).strip() for h in tbl.get("headers", [])]
            h_lower = [h.lower() for h in headers]
            if not any(k in " ".join(h_lower) for k in ("expense", "category", "amount", "tax", "payment", "employee", "date")):
                continue
            for idx, row in enumerate(tbl.get("rows", []), 1):
                if not row or not any(row):
                    continue
                row_map = {headers[i]: str(row[i]).strip() for i in range(min(len(headers), len(row)))}
                if emp_name and not any("employee" in k.lower() for k in row_map):
                    row_map["Employee"] = emp_name
                records.append({
                    "category": "Expense Report",
                    "field_name": f"Expense {idx}: {str(row[0])[:35]}",
                    "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v),
                    "unit": "Currency",
                    "confidence": 0.94,
                    "page_number": tbl.get("page", 1),
                    "source_type": "table",
                    "validation_status": "valid",
                    "structured_row": row_map,
                })
        return records

    def extract_inventory_records(
        self, text_pages: List[Dict[str, Any]], tables: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Extracts structured inventory rows with product, quantity, unit price, and supplier validation."""
        records: List[Dict[str, Any]] = []
        for tbl in tables:
            headers = [str(h).strip() for h in tbl.get("headers", [])]
            h_lower = [h.lower() for h in headers]
            if not any(k in " ".join(h_lower) for k in ("sku", "product", "item", "stock", "qty", "quantity", "supplier", "price")):
                continue
            qty_idx = next((i for i, h in enumerate(h_lower) if "qty" in h or "quantity" in h or "stock" in h), None)
            price_idx = next((i for i, h in enumerate(h_lower) if "unit price" in h or "unit cost" in h or "price" in h or "cost" in h), None)
            tot_idx = next((i for i, h in enumerate(h_lower) if "total" in h or "value" in h), None)

            for idx, row in enumerate(tbl.get("rows", []), 1):
                if not row or not any(row):
                    continue
                row_map = {headers[i]: str(row[i]).strip() for i in range(min(len(headers), len(row)))}
                v_status, v_note = "valid", None
                if qty_idx is not None and price_idx is not None and tot_idx is not None and tot_idx != price_idx:
                    q_v = self._to_num(row[qty_idx] if qty_idx < len(row) else None)
                    p_v = self._to_num(row[price_idx] if price_idx < len(row) else None)
                    t_v = self._to_num(row[tot_idx] if tot_idx < len(row) else None)
                    if q_v is not None and p_v is not None and t_v is not None and abs(round(q_v * p_v, 2) - t_v) > 0.05:
                        v_status = "needs_review"
                        v_note = f"Inventory value mismatch: {q_v} * {p_v} != {t_v}"
                records.append({
                    "category": "Inventory Stock",
                    "field_name": f"Item {idx}: {str(row[0])[:35]}",
                    "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v),
                    "unit": None,
                    "confidence": 0.94,
                    "page_number": tbl.get("page", 1),
                    "source_type": "table",
                    "validation_status": v_status,
                    "validation_note": v_note,
                    "structured_row": row_map,
                })
        return records

    def extract_expense_records(
        self, text_pages: List[Dict[str, Any]], tables: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Extracts structured expense report items (Date, Employee, Category, Description, Amount, Tax, Payment Method, Approval Status)."""
        records: List[Dict[str, Any]] = []
        full_text = "\n".join(str(tp.get("text") or "") for tp in (text_pages or []))
        emp_m = re.search(r"(?:Employee(?:\s*Name)?|Claimant|Submitted\s*By)\s*[:\-]\s*([A-Za-z .'\-]{3,50})", full_text, re.IGNORECASE)
        emp_name = emp_m.group(1).strip().split("\n")[0] if emp_m else ""

        for tbl in tables:
            headers = [str(h).strip() for h in tbl.get("headers", [])]
            h_lower = [h.lower() for h in headers]
            if not any(k in " ".join(h_lower) for k in ("expense", "category", "amount", "tax", "payment", "employee", "date")):
                continue
            for idx, row in enumerate(tbl.get("rows", []), 1):
                if not row or not any(row):
                    continue
                row_map = {headers[i]: str(row[i]).strip() for i in range(min(len(headers), len(row)))}
                if emp_name and not any("employee" in k.lower() for k in row_map):
                    row_map["Employee"] = emp_name
                records.append({
                    "category": "Expense Report",
                    "field_name": f"Expense {idx}: {str(row[0])[:35]}",
                    "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v),
                    "unit": "Currency",
                    "confidence": 0.94,
                    "page_number": tbl.get("page", 1),
                    "source_type": "table",
                    "validation_status": "valid",
                    "structured_row": row_map,
                })
        return records
