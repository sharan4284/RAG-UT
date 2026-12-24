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
        "signal aspect control chart", "l-xing", "lc gate", "ohe mast", "chainage",
        "n.f. railway", "signalling plan", "si plan", "sip", "list of route",
        "adv. str", "block joint", "sliding boom", "crank handle", "csl=",
    ]

    ENGINEERING_KEYWORDS = [
        "schematic", "tolerance", "drawing", "dimension", "bom", "bill of materials",
        "voltage", "quiescent", "resistor", "capacitor", "operating temperature",
        "pinout", "dielectric", "chassis", "torque", "cad", "assembly", "microcontroller",
        "drg. no", "drg no", "deviation", "gradient", "scale:", "elevation", "blueprint",
    ]

    COST_ESTIMATION_KEYWORDS = [
        "cost estimation", "cost estimate", "bill of quantities", "boq",
        "abstract of cost", "schedule of rates", "estimated cost", "unit rate",
        "material cost", "labour cost", "contingency", "tender estimate",
    ]

    INVOICE_KEYWORDS = [
        "invoice", "bill to", "ship to", "gstin", "vat", "tax invoice", "receipt",
        "due date", "subtotal", "sub-total", "total amount", "amount due", "balance due",
        "purchase order", "po number", "unit price", "cgst", "sgst", "igst", "hsn",
        "sac", "remit to", "sold by", "proforma", "bill no", "invoice no",
    ]

    FINANCIAL_STATEMENT_KEYWORDS = [
        "balance sheet", "income statement", "profit and loss", "profit & loss",
        "cash flow", "trial balance", "operating expenses", "gross profit", "net profit",
        "net income", "total assets", "total liabilities", "shareholders equity",
        "retained earnings", "fiscal year", "ebitda", "depreciation", "revenue", "budget vs",
    ]

    INVENTORY_KEYWORDS = [
        "inventory", "stock", "sku", "warehouse", "reorder", "qty on hand",
        "quantity on hand", "supplier", "stock count", "bin location", "unit cost"
    ]

    EXPENSE_KEYWORDS = [
        "expense", "reimbursement", "claim", "travel expense",
        "employee", "payment method", "approval status", "per diem", "corporate card"
    ]

    MEDICAL_LAB_KEYWORDS = [
        "patient", "patient id", "pathology", "diagnostic", "laboratory", "lab report",
        "specimen", "reference range", "normal range", "ref range", "hemoglobin",
        "glucose", "cholesterol", "triglyceride", "creatinine", "platelet", "wbc", "rbc",
        "physician", "doctor", "blood test", "clinical", "biochemistry", "hematology",
    ]

    LEGAL_CONTRACT_KEYWORDS = [
        "agreement", "contract", "hereby", "hereinafter", "witnesseth", "parties",
        "effective date", "termination", "governing law", "indemnification", "indemnify",
        "confidentiality", "non-disclosure", "arbitration", "jurisdiction", "lessee",
        "lessor", "licensor", "licensee", "force majeure", "breach", "covenant", "clause",
    ]

    HR_PAYROLL_KEYWORDS = [
        "payroll", "payslip", "pay slip", "salary slip", "basic pay", "net pay",
        "gross salary", "provident fund", "epf", "hra", "earnings", "deductions",
        "employee id", "designation", "pay period", "timesheet", "curriculum vitae",
        "resume", "work experience", "skills", "ctc",
    ]

    FORM_APPLICATION_KEYWORDS = [
        "application form", "registration form", "enrollment form", "claim form",
        "kyc", "applicant", "declaration", "signature of applicant", "form no",
        "date of birth", "marital status", "nationality", "passport no",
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

    DOMAIN_CATEGORY_LABELS = {
        "railway_signalling": "Railway Signalling Plan",
        "engineering_drawing": "Engineering Drawing",
        "engineering_spec": "Engineering Drawing / Spec",
        "academic_attendance": "Academic / Attendance Report",
        "financial_invoice": "Invoice",
        "cost_estimation": "Cost Estimation",
        "financial_statement": "Financial Statement",
        "expense_report": "Expense Report",
        "inventory_stock": "Inventory Report",
        "banking_statement": "Banking Statement",
        "medical_lab": "Medical / Lab Report",
        "legal_contract": "Legal Contract",
        "hr_payroll": "HR / Payroll Document",
        "form_application": "Form / Application",
        "spreadsheet_tabular": "Spreadsheet / Excel Workbook",
        "scanned_document": "Scanned PDF",
        "image_document": "Image",
        "word_document": "Word Document",
        "report_narrative": "Ordinary PDF",
        "general_technical": "Other Technical Document",
    }

    def classify(
        self,
        text: str,
        filename: str = "",
        tables: Optional[List[Dict[str, Any]]] = None,
        is_scanned_doc: bool = False,
        has_form_fields: bool = False,
        file_type: str = "",
        page_metrics: Optional[List[Dict[str, Any]]] = None,
    ) -> Dict[str, Any]:
        fn_lower = str(filename or "").lower()
        ft_lower = str(file_type or "").lower()
        top_text = (text or "")[:3000].lower()
        table_header_text = " ".join(
            " ".join(str(h or "") for h in (t.get("headers") or []))
            for t in (tables or [])[:12]
        ).lower()
        combined = f"{fn_lower} {top_text} {table_header_text} {(text or '').lower()}"

        # Geometry & vector signals from PDF inspection
        metrics = page_metrics or []
        total_drawings = sum(int(m.get("vector_drawing_count") or 0) for m in metrics)
        max_aspect = max((float(m.get("aspect_ratio") or 1.0) for m in metrics), default=1.0)
        large_sheet = any(bool(m.get("is_large_engineering_sheet")) for m in metrics)
        max_page_dim = max(
            (max(float(m.get("width_pt") or 0.0), float(m.get("height_pt") or 0.0)) for m in metrics),
            default=0.0,
        )

        is_excel_file = ft_lower in {"excel", "xlsx", "xls", "csv"} or fn_lower.endswith((".xlsx", ".xls", ".xlsm", ".csv"))
        is_word_file = ft_lower in {"docx", "doc", "word"} or fn_lower.endswith((".docx", ".doc"))
        is_image_file = ft_lower == "image" or fn_lower.endswith((".png", ".jpg", ".jpeg", ".bmp", ".tiff", ".webp"))

        banking_score = sum(1 for kw in self.BANKING_KEYWORDS if kw in combined)
        railway_score = sum(1 for kw in self.RAILWAY_KEYWORDS if kw in combined)
        eng_score = sum(1 for kw in self.ENGINEERING_KEYWORDS if kw in combined)
        invoice_score = sum(1 for kw in self.INVOICE_KEYWORDS if kw in combined)
        cost_est_score = sum(1 for kw in self.COST_ESTIMATION_KEYWORDS if kw in combined)
        fin_stmt_score = sum(1 for kw in self.FINANCIAL_STATEMENT_KEYWORDS if kw in combined)
        inventory_score = sum(1 for kw in self.INVENTORY_KEYWORDS if kw in combined)
        expense_score = sum(1 for kw in self.EXPENSE_KEYWORDS if kw in combined)
        medical_score = sum(1 for kw in self.MEDICAL_LAB_KEYWORDS if kw in combined)
        legal_score = sum(1 for kw in self.LEGAL_CONTRACT_KEYWORDS if kw in combined)
        hr_score = sum(1 for kw in self.HR_PAYROLL_KEYWORDS if kw in combined)
        form_score = sum(1 for kw in self.FORM_APPLICATION_KEYWORDS if kw in combined)
        academic_score = sum(1 for kw in self.ACADEMIC_KEYWORDS if kw in combined)
        gov_acad_score = sum(1 for kw in self.GOVERNMENT_ACADEMIC_KEYWORDS if kw in combined)

        # Strong structural boosts from title + actual extracted table headers + page geometry
        title_boost_acad = sum(
            1.2 for kw in ("assessment report", "attendance details", "attendence details", "mark details", "cia ")
            if kw in top_text or kw in fn_lower
        )
        hdr_boost_acad = sum(
            1.2 for kw in ("register", "name of the student", "atten", "mark", "subject")
            if kw in table_header_text
        )
        hdr_boost_bank = sum(1.0 for kw in ("debit", "credit", "balance") if kw in table_header_text)
        hdr_boost_inv = sum(1.0 for kw in ("qty", "unit price", "invoice", "hsn", "gst", "subtotal") if kw in table_header_text)
        hdr_boost_cost = sum(1.2 for kw in ("boq", "rate", "estimate", "quantity", "amount") if kw in table_header_text)
        hdr_boost_fin = sum(1.0 for kw in ("revenue", "assets", "liabilities", "net income", "variance", "fy") if kw in table_header_text)
        hdr_boost_med = sum(1.1 for kw in ("test", "reference range", "result", "unit", "normal") if kw in table_header_text)
        hdr_boost_hr = sum(1.0 for kw in ("earnings", "deductions", "net pay", "basic", "salary", "hours") if kw in table_header_text)
        form_widget_boost = 5.0 if has_form_fields else 0.0

        railway_visual_boost = 0.0
        eng_drawing_boost = 0.0
        classification_signals: List[str] = []

        if large_sheet or max_page_dim >= 1500.0 or total_drawings >= 1500:
            eng_drawing_boost += 3.2
            classification_signals.append(f"large_vector_sheet(drawings={total_drawings}, max_dim={int(max_page_dim)}pt)")
        if max_aspect >= 2.2 and total_drawings >= 400:
            eng_drawing_boost += 1.5
            classification_signals.append(f"wide_engineering_aspect({round(max_aspect, 2)})")
        if re.search(r"\b(?:sip|ei\s+sip|l-xing|sk[-/]\d{2,4}|signal\s+aspect\s+control|ch[:.]?\s*\d+(?:\.\d+)?\s*(?:km|m))\b", combined, re.I):
            railway_visual_boost += 3.5
            classification_signals.append("railway_sip_identifiers")
        if "railway" in combined or "n.f. railway" in combined or "interlocking" in combined:
            railway_visual_boost += 1.6

        scores: Dict[str, float] = {
            "academic_attendance": academic_score * 1.6 + title_boost_acad + hdr_boost_acad + (gov_acad_score * 0.4 if academic_score >= 2 else 0.0),
            "banking_statement": banking_score * 1.5 + hdr_boost_bank,
            "financial_invoice": invoice_score * 1.45 + hdr_boost_inv,
            "cost_estimation": cost_est_score * 1.65 + (hdr_boost_cost if cost_est_score >= 1 else 0.0),
            "financial_statement": fin_stmt_score * 1.55 + hdr_boost_fin,
            "expense_report": expense_score * 1.45,
            "inventory_stock": inventory_score * 1.45,
            "medical_lab": medical_score * 1.55 + hdr_boost_med,
            "legal_contract": legal_score * 1.55,
            "hr_payroll": hr_score * 1.5 + hdr_boost_hr,
            "form_application": form_score * 1.4 + form_widget_boost,
            "railway_signalling": railway_score * 1.8 + railway_visual_boost + (1.8 if large_sheet and (railway_score >= 2 or railway_visual_boost > 0) else 0.0),
            "engineering_drawing": (eng_score * 1.35 + eng_drawing_boost) if (large_sheet or total_drawings >= 400 or eng_score >= 3) else eng_score * 0.8,
            "engineering_spec": eng_score * 1.2 if not (large_sheet or total_drawings >= 400) else eng_score * 0.5,
            "government_academic": gov_acad_score * 1.2,
        }

        # Strict guards: Excel workbooks must NEVER be forced into railway signal / engineering drawing
        if is_excel_file:
            scores["railway_signalling"] = 0.0
            scores["engineering_drawing"] = 0.0
            classification_signals.append("excel_file_guard")

        # Never let minor stray railway words hijack strongly academic/financial/medical/legal/form/invoice docs
        if max(
            scores["academic_attendance"],
            scores["financial_invoice"],
            scores["cost_estimation"],
            scores["financial_statement"],
            scores["banking_statement"],
            scores["medical_lab"],
            scores["legal_contract"],
            scores["hr_payroll"],
            scores["form_application"],
        ) >= 4.0 and scores["railway_signalling"] < 6.0:
            scores["railway_signalling"] = 0.0

        # Never classify an invoice as an engineering drawing unless zero invoice signal
        if scores["financial_invoice"] >= 3.5 and total_drawings < 1000:
            scores["engineering_drawing"] = 0.0

        sorted_scores = sorted(scores.items(), key=lambda x: x[1], reverse=True)
        top_domain, top_score = sorted_scores[0]
        second_score = sorted_scores[1][1] if len(sorted_scores) > 1 else 0.0
        total_table_rows = sum(len(t.get("rows") or []) for t in (tables or []))

        needs_manual_review = False
        uncertainty_reason: Optional[str] = None

        if is_excel_file and top_score < 4.0:
            domain = "spreadsheet_tabular"
            confidence = 0.93
        elif is_word_file and top_score < 3.0:
            domain = "word_document"
            confidence = 0.84
        elif top_score < 2.5:
            if total_table_rows >= 3:
                domain = "spreadsheet_tabular"
                confidence = min(0.92, round(0.76 + min(total_table_rows, 50) * 0.003, 2))
            elif large_sheet or total_drawings >= 1500:
                domain = "engineering_drawing"
                confidence = 0.78
            elif is_scanned_doc:
                domain = "scanned_document"
                confidence = 0.74
            elif is_image_file:
                domain = "image_document"
                confidence = 0.66
                needs_manual_review = True
                uncertainty_reason = "Image uploaded with insufficient textual markers for specialized domain routing."
            elif len((text or "").split()) >= 35 and eng_score < 2 and railway_score == 0:
                domain = "report_narrative"
                confidence = 0.78
            else:
                domain = "general_technical"
                confidence = 0.64
                needs_manual_review = True
                uncertainty_reason = "Low keyword & structural confidence; routed to general document extraction for manual check."
        else:
            domain = top_domain
            confidence = min(0.98, round(0.70 + (top_score * 0.03), 2))
            if (top_score - second_score) < 0.65 and top_score < 5.0:
                needs_manual_review = True
                uncertainty_reason = f"Close classification tie between '{domain}' ({round(top_score, 2)}) and '{sorted_scores[1][0]}' ({round(second_score, 2)})."

        category_label = self.DOMAIN_CATEGORY_LABELS.get(domain, domain.replace("_", " ").title())
        if is_excel_file and domain == "spreadsheet_tabular":
            category_label = "Excel Workbook"

        railway_doc_subtype: Optional[str] = None
        if domain in ("railway_signalling", "engineering_drawing"):
            railway_doc_subtype = self._detect_railway_subtype(combined, fn_lower, top_text, domain)
            if domain == "railway_signalling" and railway_doc_subtype:
                category_label = railway_doc_subtype

        return {
            "domain": domain,
            "confidence": confidence,
            "domain_label": category_label,
            "category_label": category_label,
            "railway_doc_subtype": railway_doc_subtype,
            "needs_manual_review": needs_manual_review,
            "uncertainty_reason": uncertainty_reason,
            "classification_signals": classification_signals,
            "target_columns": self._get_target_columns(domain),
            "scores": {k: round(v, 2) for k, v in scores.items()},
        }

    @staticmethod
    def _detect_railway_subtype(combined: str, fn_lower: str, top_text: str, domain: str) -> str:
        from app.services.railway_intelligence import RailwaySignallingIntelligenceEngine
        if domain == "engineering_drawing" and "railway" not in combined and "sip" not in combined and "signal" not in combined:
            return "Engineering Drawing"
        return RailwaySignallingIntelligenceEngine.classify_railway_subtype(f"{top_text} {combined[:3500]}", fn_lower)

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
        if domain == "cost_estimation":
            return [
                "Item No.", "Description", "Unit", "Quantity",
                "Unit Rate", "Total Estimated Cost", "Page Reference", "Validation Status"
            ]
        if domain == "engineering_drawing":
            return [
                "Element Type", "Identifier", "Specification / Value", "Unit / Dimension",
                "Spatial BBox", "Page Reference", "Verification Status"
            ]
        if domain == "financial_statement":
            return [
                "Section", "Line Item / Account", "Current Period", "Prior Period",
                "Variance", "Page Reference", "Validation Status"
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
        if domain == "medical_lab":
            return [
                "Patient Name", "Patient ID", "Test Name", "Result",
                "Unit", "Reference Range", "Flag / Status", "Validation Status"
            ]
        if domain == "legal_contract":
            return [
                "Clause / Section", "Topic / Category", "Provision Summary",
                "Page Reference", "Validation Status"
            ]
        if domain == "hr_payroll":
            return [
                "Employee / Candidate", "Category", "Field / Component", "Value / Amount",
                "Page Reference", "Validation Status"
            ]
        if domain == "form_application":
            return [
                "Form Section", "Field Name", "Field Value",
                "Page Reference", "Validation Status"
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
        if domain == "report_narrative":
            return [
                "Section", "Field / Topic", "Extracted Information",
                "Page Reference", "Validation Status"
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

        # 1. Extract transaction rows from parsed tables (deterministic, preserving real PDF column headers)
        for tbl in tables:
            orig_headers = [str(h).strip() or f"Column_{i + 1}" for i, h in enumerate(tbl.get("headers", []))]
            headers = [h.lower() for h in orig_headers]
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
                        row_map = {
                            orig_headers[i]: (str(row[i]).strip() if i < len(row) and row[i] is not None else "")
                            for i in range(len(orig_headers))
                        }
                        records.append({
                            "category": "Banking Transactions",
                            "field_name": f"{tx_date} - {tx_desc[:40]}",
                            "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v),
                            "unit": "Currency",
                            "confidence": 0.96,
                            "page_number": tbl_page,
                            "source_type": "table",
                            "validation_status": "valid",
                            "_bal_nums": (tx_debit, tx_credit, tx_bal),
                            "structured_row": row_map,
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
            bal_nums = r.pop("_bal_nums", None)
            if bal_nums:
                raw_dr, raw_cr, raw_bal = bal_nums
            else:
                raw_dr = sr.get("Debit") or "0"
                raw_cr = sr.get("Credit") or "0"
                raw_bal = sr.get("Balance") or ""
            try:
                cur_bal = float(str(raw_bal or "").replace(",", "").strip("$€£₹ "))
            except ValueError:
                prev_bal = None
                continue
            try:
                dr_v = float(str(raw_dr or "0").replace(",", "").strip("$€£₹ ") or "0")
                cr_v = float(str(raw_cr or "0").replace(",", "").strip("$€£₹ ") or "0")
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
        """Extracts invoice/receipt header details + individual line items across digital and scanned formats."""
        records: List[Dict[str, Any]] = []
        full_text = "\n".join(str(tp.get("text") or "") for tp in (text_pages or []))

        inv_no_m = re.search(r"(?:Invoice\s*(?:No\.?|Number|#)|Receipt\s*(?:No\.?|#)|Bill\s*No\.?|PO\s*(?:No\.?|#))\s*[:\-]?\s*([A-Z0-9\-/]{3,32})", full_text, re.IGNORECASE)
        inv_dt_m = re.search(
            r"(?:Invoice\s*Date|Bill\s*Date|Receipt\s*Date|Date)\s*[:\-]?\s*"
            r"(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4}|\d{1,2}\s+[A-Za-z]{3,9}\s+\d{2,4}|[A-Za-z]{3,9}\s+\d{1,2},?\s+\d{2,4})",
            full_text, re.IGNORECASE,
        )
        due_dt_m = re.search(r"(?:Due\s*Date|Payment\s*Due)\s*[:\-]?\s*(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4})", full_text, re.IGNORECASE)
        vendor_m = re.search(
            r"(?:Vendor|Supplier|Sold\s*By|Merchant|Issuer|Billed\s*By|From)\s*[:\-]\s*([A-Za-z0-9 &.,'\-]+?)(?=\s{2,}|\bGSTIN\b|\bVAT\b|\bPAN\b|\bInvoice\b|\bBill\b|\bDate\b|\n|$)",
            full_text,
            re.IGNORECASE,
        )
        customer_m = re.search(
            r"(?:Bill\s*To|Customer|Client|Billed\s*To)\s*[:\-]\s*([A-Za-z0-9 &.,'\-]+?)(?=\s{2,}|\bGSTIN\b|\bVAT\b|\bInvoice\b|\bDue\b|\n|$)",
            full_text,
            re.IGNORECASE,
        )
        gstin_m = re.search(r"\bGSTIN\s*[:\-]?\s*([A-Z0-9]{10,18})\b", full_text, re.IGNORECASE)
        sub_m = re.search(r"(?:Sub[\-\s]?Total)\s*[:\-]?\s*(?:Rs\.?|INR|[$€£₹])?\s*([0-9,]+\.\d{2})", full_text, re.IGNORECASE)
        tax_m = re.search(r"(?:Tax|GST|VAT|CGST|SGST|IGST)(?:\s*\([^)]+\))?\s*[:\-]?\s*(?:Rs\.?|INR|[$€£₹])?\s*([0-9,]+\.\d{2})", full_text, re.IGNORECASE)
        tot_m = re.search(r"(?:Grand\s*Total|Total\s*Amount|Amount\s*Due|Balance\s*Due|Net\s*Payable)\s*[:\-]?\s*(?:Rs\.?|INR|[$€£₹])?\s*([0-9,]+\.\d{2})", full_text, re.IGNORECASE)
        if not tot_m:
            tot_m = re.search(r"(?<!Sub[\-\s])(?<!Sub)\bTotal\s*[:\-]?\s*(?:Rs\.?|INR|[$€£₹])?\s*([0-9,]+\.\d{2})", full_text, re.IGNORECASE)

        inv_no = inv_no_m.group(1).strip() if inv_no_m else ""
        inv_date = inv_dt_m.group(1).strip() if inv_dt_m else ""
        due_date = due_dt_m.group(1).strip() if due_dt_m else ""
        vendor = vendor_m.group(1).strip().split("\n")[0].strip() if vendor_m else ""
        customer = customer_m.group(1).strip().split("\n")[0].strip() if customer_m else ""
        gstin = gstin_m.group(1).strip() if gstin_m else ""
        subtotal = sub_m.group(1).replace(",", "").strip() if sub_m else ""
        tax_amt = tax_m.group(1).replace(",", "").strip() if tax_m else ""
        grand_total = tot_m.group(1).replace(",", "").strip() if tot_m else ""

        line_tokens = (
            "qty", "quantity", "hrs", "hours", "units", "amount", "price", "total",
            "cost", "rate", "fee", "item", "description", "particular", "service",
            "hsn", "sac", "tax", "gst", "cgst", "sgst", "subtotal", "discount", "net",
        )
        for tbl in tables:
            headers = [str(h).strip() for h in tbl.get("headers", [])]
            h_lower = [h.lower() for h in headers]
            if any(any(tok in h for tok in line_tokens) for h in h_lower):
                qty_idx = next((i for i, h in enumerate(h_lower) if any(k in h for k in ("qty", "quantity", "hrs", "hours", "units"))), None)
                price_idx = next((i for i, h in enumerate(h_lower) if any(k in h for k in ("unit price", "unit cost", "rate", "price", "fee")) and "total" not in h), None)
                tot_idx = next((i for i, h in enumerate(h_lower) if any(k in h for k in ("total", "amount", "line total", "net payable")) and "sub" not in h and "tax" not in h), None)
                has_tax_or_disc_col = any(any(k in h for k in ("tax", "gst", "vat", "discount")) for h in h_lower)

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
                    if due_date and "Due Date" not in row_map:
                        row_map["Due Date"] = due_date
                    if customer and "Bill To" not in row_map:
                        row_map["Bill To"] = customer
                    if gstin and "GSTIN" not in row_map:
                        row_map["GSTIN"] = gstin

                    v_status = "valid"
                    v_note = None
                    if not has_tax_or_disc_col and qty_idx is not None and price_idx is not None and tot_idx is not None:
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

        # Append Subtotal / GST / Grand Total summary rows so totals are ALWAYS present on the primary invoice sheet
        if records and (subtotal or tax_amt or grand_total):
            base_hdr_cols = {
                **({"Invoice Number": inv_no} if inv_no else {}),
                **({"Invoice Date": inv_date} if inv_date else {}),
                **({"Due Date": due_date} if due_date else {}),
                **({"Vendor": vendor} if vendor else {}),
                **({"Bill To": customer} if customer else {}),
                **({"GSTIN": gstin} if gstin else {}),
            }
            desc_col = next(
                (k for k in (records[0].get("structured_row") or {}).keys() if any(t in k.lower() for t in ("item", "desc", "particular"))),
                "Item Description",
            )
            amt_col = next(
                (k for k in (records[0].get("structured_row") or {}).keys() if any(t in k.lower() for t in ("amount", "total")) and "sub" not in k.lower() and "tax" not in k.lower()),
                "Amount",
            )
            for label, val in (("Subtotal", subtotal), ("GST / Tax", tax_amt), ("Total Amount", grand_total)):
                if not val:
                    continue
                srow = {**base_hdr_cols, desc_col: label, amt_col: val}
                records.append({
                    "category": "Invoice Summary",
                    "field_name": label,
                    "value": f"{label}: {val}",
                    "unit": "Currency",
                    "confidence": 0.96,
                    "page_number": records[-1].get("page_number", 1),
                    "source_type": "table",
                    "validation_status": "valid",
                    "validation_note": None,
                    "structured_row": srow,
                })

        # Single-page receipt / invoice summary fallback when no line-item rows matched
        if not records and (inv_no or grand_total or vendor):
            summary_row = {
                **({"Invoice Number": inv_no} if inv_no else {}),
                **({"Invoice Date": inv_date} if inv_date else {}),
                **({"Due Date": due_date} if due_date else {}),
                **({"Vendor": vendor} if vendor else {}),
                **({"Bill To": customer} if customer else {}),
                **({"Subtotal": subtotal} if subtotal else {}),
                **({"Tax": tax_amt} if tax_amt else {}),
                **({"Total Amount": grand_total} if grand_total else {}),
                "Validation Status": "VALID",
            }
            records.append({
                "category": "Invoice Summary",
                "field_name": inv_no or vendor or "Invoice Total",
                "value": " | ".join(f"{k}: {v}" for k, v in summary_row.items() if v and k != "Validation Status"),
                "unit": "Currency",
                "confidence": 0.88,
                "page_number": 1,
                "source_type": "text",
                "validation_status": "valid",
                "structured_row": summary_row,
            })
        return records

    def extract_financial_statement_records(
        self, text_pages: List[Dict[str, Any]], tables: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Extracts balance sheets, P&L statements, cash flows, and multi-period budgets preserving sections."""
        records: List[Dict[str, Any]] = []
        for t_idx, tbl in enumerate(tables, 1):
            headers = [str(h).strip() for h in tbl.get("headers", [])]
            section = str(tbl.get("title") or f"Statement_{t_idx}").strip()
            for r_idx, row in enumerate(tbl.get("rows", []), 1):
                if not row or not any(row):
                    continue
                first_c = str(row[0]).strip()
                rest_non_empty = [str(c).strip() for c in row[1:] if str(c).strip()]
                if first_c and not rest_non_empty:
                    section = first_c
                    continue
                row_map = {"Section": section}
                for ci, h in enumerate(headers):
                    row_map[h] = str(row[ci]).strip() if ci < len(row) else ""
                row_map["Validation Status"] = "VALID"
                records.append({
                    "category": "Financial Statement",
                    "field_name": f"{section}: {first_c[:32] or f'Row {r_idx}'}",
                    "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v and k not in ("Section", "Validation Status")),
                    "unit": "Currency",
                    "confidence": 0.94,
                    "page_number": tbl.get("page", 1),
                    "source_type": "table",
                    "validation_status": "valid",
                    "structured_row": row_map,
                })
        return records

    def extract_medical_lab_records(
        self, text_pages: List[Dict[str, Any]], tables: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Extracts clinical/pathology lab reports preserving patient info, results, units, and reference ranges."""
        records: List[Dict[str, Any]] = []
        full_text = "\n".join(str(tp.get("text") or "") for tp in (text_pages or []))
        pat_name_m = re.search(r"(?:Patient(?:\s*Name)?|Name)\s*[:\-]\s*([A-Za-z .'\-]{3,50})", full_text, re.IGNORECASE)
        pat_id_m = re.search(r"(?:Patient\s*ID|MRN|UHID|Sample\s*ID|Lab\s*No\.?)\s*[:\-]\s*([A-Z0-9\-/]{3,28})", full_text, re.IGNORECASE)
        rep_dt_m = re.search(r"(?:Report\s*Date|Collected|Sample\s*Date|Date)\s*[:\-]\s*(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4})", full_text, re.IGNORECASE)

        pat_name = pat_name_m.group(1).strip().split("\n")[0] if pat_name_m else ""
        pat_id = pat_id_m.group(1).strip() if pat_id_m else ""
        rep_date = rep_dt_m.group(1).strip() if rep_dt_m else ""

        for tbl in tables:
            headers = [str(h).strip() for h in tbl.get("headers", [])]
            for idx, row in enumerate(tbl.get("rows", []), 1):
                if not row or not any(row):
                    continue
                row_map = {headers[i]: str(row[i]).strip() for i in range(min(len(headers), len(row)))}
                if pat_name and not any("patient" in k.lower() for k in row_map):
                    row_map = {"Patient Name": pat_name, **({"Patient ID": pat_id} if pat_id else {}), **row_map}
                if rep_date and not any("date" in k.lower() for k in row_map):
                    row_map["Report Date"] = rep_date
                row_map.setdefault("Validation Status", "VALID")
                records.append({
                    "category": "Lab Test Results",
                    "field_name": f"Test {idx}: {str(row[0])[:35]}",
                    "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v and k != "Validation Status"),
                    "unit": None,
                    "confidence": 0.94,
                    "page_number": tbl.get("page", 1),
                    "source_type": "table",
                    "validation_status": "valid",
                    "structured_row": row_map,
                })

        if not records:
            # Borderless lab lines: e.g. "Hemoglobin   13.8   g/dL   12.0 - 16.0   Normal"
            lab_rx = re.compile(
                r"^\s*([A-Za-z][A-Za-z0-9\s/()\-]{2,36}?)\s{2,}(\d+(?:\.\d+)?)\s+([A-Za-z/%µμ\d^/]+)\s+([\d.]+\s*[\-–]\s*[\d.]+|<?\s*[\d.]+)(?:\s+([A-Za-z]+))?\s*$"
            )
            for tp in (text_pages or []):
                pno = int(tp.get("page", 1))
                for ln in str(tp.get("text") or "").splitlines():
                    m = lab_rx.match(ln)
                    if not m:
                        continue
                    t_name, t_val, t_unit, t_ref, t_flag = [x.strip() if x else "" for x in m.groups()]
                    srow = {
                        **({"Patient Name": pat_name} if pat_name else {}),
                        **({"Patient ID": pat_id} if pat_id else {}),
                        **({"Report Date": rep_date} if rep_date else {}),
                        "Test Name": t_name,
                        "Result": t_val,
                        "Unit": t_unit,
                        "Reference Range": t_ref,
                        "Flag / Status": t_flag or "Recorded",
                        "Validation Status": "NEEDS_REVIEW" if t_flag.upper() in ("HIGH", "LOW", "ABNORMAL", "CRITICAL") else "VALID",
                    }
                    records.append({
                        "category": "Lab Test Results",
                        "field_name": t_name,
                        "value": f"{t_val} {t_unit} (Ref: {t_ref})",
                        "unit": t_unit,
                        "confidence": 0.89,
                        "page_number": pno,
                        "source_type": "table",
                        "validation_status": "needs_review" if srow["Validation Status"] == "NEEDS_REVIEW" else "valid",
                        "structured_row": srow,
                    })
        return records

    def extract_legal_contract_records(
        self, text_pages: List[Dict[str, Any]], tables: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Extracts parties, dates, governing law, financial terms, and numbered clauses from legal contracts."""
        records: List[Dict[str, Any]] = []
        full_text = "\n".join(str(tp.get("text") or "") for tp in (text_pages or []))

        for label, rx in [
            ("Effective Date", r"(?:Effective\s*Date|Dated\s*as\s*of|Commencement\s*Date)\s*[:\-]?\s*([A-Za-z0-9,\s\-/]{5,32})"),
            ("Expiration / Term", r"(?:Expiration\s*Date|Initial\s*Term|Term\s*of\s*Agreement)\s*[:\-]?\s*([^\n.;]{4,60})"),
            ("Governing Law", r"(?:Governing\s*Law|governed\s*by\s*the\s*laws\s*of)\s*[:\-]?\s*([^\n.;]{4,60})"),
            ("Contract Value / Fee", r"(?:Total\s*(?:Contract\s*)?Value|Annual\s*Fee|Compensation|Retainer)\s*[:\-]?\s*([$€£₹]?[0-9,]+(?:\.\d{2})?[^\n.;]{0,25})"),
        ]:
            m = re.search(rx, full_text, re.IGNORECASE)
            if m:
                val = " ".join(m.group(1).split()).strip(" .:-")
                if val:
                    records.append({
                        "category": "Contract Metadata",
                        "field_name": label,
                        "value": val,
                        "unit": None,
                        "confidence": 0.90,
                        "page_number": 1,
                        "source_type": "text",
                        "validation_status": "valid",
                        "structured_row": {
                            "Clause / Section": "Key Metadata",
                            "Topic / Category": label,
                            "Provision Summary": val,
                            "Page Reference": "Page 1",
                            "Validation Status": "VALID",
                        },
                    })

        clause_rx = re.compile(r"^\s*(?:(\d+(?:\.\d+)?)[.)]|(?:Section|Clause|Article)\s+(\d+(?:\.\d+)?))\s+([A-Z][^\n]{3,90})", re.MULTILINE)
        for tp in (text_pages or []):
            pno = int(tp.get("page", 1))
            txt = str(tp.get("text") or "")
            for m in clause_rx.finditer(txt):
                c_num = (m.group(1) or m.group(2) or "").strip()
                c_title = " ".join(m.group(3).split()).strip()
                if len(c_title) < 4:
                    continue
                records.append({
                    "category": "Contract Clauses",
                    "field_name": f"Section {c_num}" if c_num else c_title[:40],
                    "value": c_title,
                    "unit": None,
                    "confidence": 0.87,
                    "page_number": pno,
                    "source_type": "text",
                    "validation_status": "valid",
                    "structured_row": {
                        "Clause / Section": f"Section {c_num}" if c_num else "Clause",
                        "Topic / Category": "Contract Provision",
                        "Provision Summary": c_title,
                        "Page Reference": f"Page {pno}",
                        "Validation Status": "VALID",
                    },
                })
                if len(records) >= 40:
                    break
        return records

    def extract_hr_payroll_records(
        self, text_pages: List[Dict[str, Any]], tables: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Extracts structured payroll, payslip, timesheet, and HR profile items."""
        records: List[Dict[str, Any]] = []
        full_text = "\n".join(str(tp.get("text") or "") for tp in (text_pages or []))
        emp_m = re.search(r"(?:Employee(?:\s*Name)?|Candidate\s*Name|Name)\s*[:\-]\s*([A-Za-z .'\-]{3,50})", full_text, re.IGNORECASE)
        emp_name = emp_m.group(1).strip().split("\n")[0] if emp_m else ""

        for tbl in tables:
            headers = [str(h).strip() for h in tbl.get("headers", [])]
            for idx, row in enumerate(tbl.get("rows", []), 1):
                if not row or not any(row):
                    continue
                row_map = {headers[i]: str(row[i]).strip() for i in range(min(len(headers), len(row)))}
                if emp_name and not any("employee" in k.lower() or "name" in k.lower() for k in row_map):
                    row_map = {"Employee": emp_name, **row_map}
                row_map.setdefault("Validation Status", "VALID")
                records.append({
                    "category": "HR / Payroll",
                    "field_name": f"Entry {idx}: {str(row[0])[:35]}",
                    "value": " | ".join(f"{k}: {v}" for k, v in row_map.items() if v and k != "Validation Status"),
                    "unit": None,
                    "confidence": 0.93,
                    "page_number": tbl.get("page", 1),
                    "source_type": "table",
                    "validation_status": "valid",
                    "structured_row": row_map,
                })

        if not records:
            for tp in (text_pages or []):
                pno = int(tp.get("page", 1))
                for ln in str(tp.get("text") or "").splitlines():
                    m = re.match(r"^\s*([A-Za-z][A-Za-z0-9\s/\-_]{2,36})\s*[:\-]\s*(.{1,120})$", ln.strip())
                    if not m:
                        continue
                    k, v = m.group(1).strip(), m.group(2).strip()
                    if k.lower().startswith(("http", "page", "note")):
                        continue
                    records.append({
                        "category": "HR / Profile Field",
                        "field_name": k,
                        "value": v,
                        "unit": None,
                        "confidence": 0.87,
                        "page_number": pno,
                        "source_type": "text",
                        "validation_status": "valid",
                        "structured_row": {
                            **({"Employee / Candidate": emp_name} if emp_name else {}),
                            "Field / Component": k,
                            "Value / Amount": v,
                            "Page Reference": f"Page {pno}",
                            "Validation Status": "VALID",
                        },
                    })
        return records

    def extract_form_application_records(
        self, text_pages: List[Dict[str, Any]], tables: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Extracts AcroForm widgets and Key: Value application form fields cleanly."""
        records: List[Dict[str, Any]] = []
        seen = set()
        for tp in (text_pages or []):
            pno = int(tp.get("page", 1))
            for ff in (tp.get("form_fields") or []):
                k = str(ff.get("field") or "").strip()
                v = str(ff.get("value") or "").strip()
                if not k or not v or (k.lower(), v.lower()) in seen:
                    continue
                seen.add((k.lower(), v.lower()))
                records.append({
                    "category": "Form Field (AcroForm)",
                    "field_name": k,
                    "value": v,
                    "unit": None,
                    "confidence": 0.97,
                    "page_number": pno,
                    "source_type": "form",
                    "validation_status": "valid",
                    "structured_row": {
                        "Form Section": "Interactive Form Field",
                        "Field Name": k,
                        "Field Value": v,
                        "Page Reference": f"Page {pno}",
                        "Validation Status": "VALID",
                    },
                })
            for ln in str(tp.get("text") or "").splitlines():
                m = re.match(r"^\s*([A-Za-z][A-Za-z0-9\s/\-_()]{2,42})\s*[:=]\s*(.{1,120})$", ln.strip())
                if not m:
                    continue
                k, v = " ".join(m.group(1).split()), " ".join(m.group(2).split())
                if (k.lower(), v.lower()) in seen or k.lower().startswith(("http", "page", "---")):
                    continue
                seen.add((k.lower(), v.lower()))
                records.append({
                    "category": "Form Entry",
                    "field_name": k,
                    "value": v,
                    "unit": None,
                    "confidence": 0.89,
                    "page_number": pno,
                    "source_type": "form",
                    "validation_status": "valid",
                    "structured_row": {
                        "Form Section": "Document Form Entry",
                        "Field Name": k,
                        "Field Value": v,
                        "Page Reference": f"Page {pno}",
                        "Validation Status": "VALID",
                    },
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

    def extract_narrative_report_records(
        self, text_pages: List[Dict[str, Any]], tables: List[Dict[str, Any]]
    ) -> List[Dict[str, Any]]:
        """Extracts structured section summaries from narrative reports, articles, whitepapers, and brochures."""
        records: List[Dict[str, Any]] = []
        if tables:
            return records
        from app.services.rag_engine import DocumentNormalizer
        for tp in (text_pages or []):
            pno = int(tp.get("page", 1))
            cur_heading = "Overview"
            cur_lines: List[str] = []
            for raw_ln in str(tp.get("text") or "").splitlines():
                ln = raw_ln.strip()
                if not ln or ln.startswith("--- Page "):
                    continue
                is_short_title = 2 <= len(ln.split()) <= 6 and ln.istitle() and not ln.endswith((".", ",", ";"))
                if DocumentNormalizer.is_heading(ln) or is_short_title:
                    if cur_lines:
                        body = " ".join(cur_lines).strip()
                        records.append({
                            "category": "Document Section",
                            "field_name": cur_heading[:48],
                            "value": body[:300],
                            "unit": None,
                            "confidence": 0.86,
                            "page_number": pno,
                            "source_type": "text",
                            "validation_status": "valid",
                            "structured_row": {
                                "Section": cur_heading[:48],
                                "Field / Topic": cur_heading[:48],
                                "Extracted Information": body[:400],
                                "Page Reference": f"Page {pno}",
                                "Validation Status": "VALID",
                            },
                        })
                        cur_lines = []
                    cur_heading = ln.lstrip("#").strip().rstrip(":")
                else:
                    cur_lines.append(ln)
            if cur_lines:
                body = " ".join(cur_lines).strip()
                records.append({
                    "category": "Document Section",
                    "field_name": cur_heading[:48],
                    "value": body[:300],
                    "unit": None,
                    "confidence": 0.86,
                    "page_number": pno,
                    "source_type": "text",
                    "validation_status": "valid",
                    "structured_row": {
                        "Section": cur_heading[:48],
                        "Field / Topic": cur_heading[:48],
                        "Extracted Information": body[:400],
                        "Page Reference": f"Page {pno}",
                        "Validation Status": "VALID",
                    },
                })
        return records[:60]
