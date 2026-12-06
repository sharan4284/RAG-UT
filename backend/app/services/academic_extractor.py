"""
Academic Attendance, Assessment & Sectioned Spreadsheet Report Extractor.

Detects multiple report sections inside multi-page tabular PDFs (such as Internal Assessment
Attendance Reports, Lab/Assignment Marksheets, and CIA Mark Details), stitches continuation
pages cleanly, preserves report metadata (Institution, Academic Year, Semester/Dept/Sec,
Advisor, Report No., Reporting Period), keeps Theory/Lab/Practical components distinct,
and generates per-report structured rows + Excel worksheet groupings without inventing values.
"""

import logging
import re
from typing import Any, Dict, List, Optional, Tuple

logger = logging.getLogger(__name__)

_STD_SNO_RX = re.compile(r"^\d{1,4}$")
_STD_REG_RX = re.compile(r"^\d{6,16}$")
_SCI_REG_RX = re.compile(r"^\d+(?:\.\d+)?E[+-]?\d+$", re.IGNORECASE)
_SUBJ_CODE_RX = re.compile(r"\b(\d{2}[A-Z]{2,5}\d{2,4}[A-Z]?)\b")
_SUMMARY_ROW_LABELS = (
    "total number of students",
    "total number of students appeared",
    "total number of students absent",
    "total number of students pass",
    "total number of students fail",
    "subject pass %",
    "subject pass%",
)


class AcademicReportExtractor:
    """Extracts multi-report academic attendance and marks tables cleanly per period/section."""

    @staticmethod
    def parse_subject_header(header: str) -> Dict[str, str]:
        """Extracts subject code, Theory/Lab/Practical component, subject name, and metric type."""
        h = " ".join(str(header or "").split()).strip()
        code_m = _SUBJ_CODE_RX.search(h)
        code = code_m.group(1) if code_m else ""
        low = h.lower()
        component = ""
        if "(theory)" in low or re.search(r"\btheory\b", low):
            component = "Theory"
        elif "(lab)" in low or "laboratory" in low or re.search(r"\blab\b", low):
            component = "Lab"
        elif "practical" in low:
            component = "Practical"
        metric = "attendance_pct" if ("atten" in low or "(%)" in low or "atten %" in low) else (
            "marks" if "mark" in low else "numeric"
        )
        return {
            "raw": h,
            "subject_code": code,
            "component": component,
            "metric_type": metric,
        }

    @staticmethod
    def extract_report_metadata(banner_rows: List[List[str]], page_text: str) -> Dict[str, str]:
        """Parses structured academic report metadata from page banner rows and page header text."""
        lines: List[str] = []
        for r in banner_rows or []:
            row_txt = " | ".join(c.strip() for c in r if str(c or "").strip())
            if row_txt:
                lines.append(row_txt)
        text_block = "\n".join(lines) + "\n" + str(page_text or "")

        meta: Dict[str, str] = {}

        # Institution name
        for cand_line in text_block.splitlines():
            u = cand_line.strip()
            if any(k in u.upper() for k in ("INSTITUTE OF", "UNIVERSITY", "COLLEGE OF")):
                inst_clean = re.split(r"\(|Affiliated|Re-Accredited|\|", u, maxsplit=1)[0].strip()
                if 8 <= len(inst_clean) <= 120:
                    meta["Institution"] = inst_clean
                    break

        # Report Title
        m_title = re.search(
            r"(Internal Assessment Report\s*\([^)]+\))",
            text_block,
            re.IGNORECASE,
        )
        if m_title:
            meta["Report Title"] = " ".join(m_title.group(1).split())

        def _extract_kv_from_banners(key_patterns: Tuple[str, ...]) -> str:
            for r in banner_rows or []:
                non_empty = [c.strip() for c in r if str(c or "").strip()]
                for idx_c, cell in enumerate(non_empty):
                    cl = cell.lower().rstrip(": ").strip()
                    if any(kp == cl or cl.startswith(kp) for kp in key_patterns):
                        if ":" in cell and cell.split(":", 1)[1].strip():
                            return cell.split(":", 1)[1].strip()
                        if idx_c + 1 < len(non_empty):
                            nxt = non_empty[idx_c + 1].strip()
                            if ":" not in nxt or re.search(r"\d", nxt):
                                return nxt
            return ""

        reg = _extract_kv_from_banners(("regulations", "regulation"))
        if not reg:
            m = re.search(r"Regulations\s*:\s*([0-9]{4})", text_block, re.IGNORECASE)
            reg = m.group(1) if m else ""
        if reg:
            meta["Regulations"] = reg

        acad = _extract_kv_from_banners(("academic year",))
        if not acad:
            m = re.search(r"Academic Year\s*:\s*([0-9]{4}\s*[-–]\s*(?:[0-9]{4}|[0-9]{1,2}))", text_block, re.IGNORECASE)
            acad = m.group(1).strip() if m else ""
        if acad:
            meta["Academic Year"] = acad

        sem = _extract_kv_from_banners(("semester/ dept/ sec", "semester", "dept"))
        if not sem:
            m = re.search(r"Semester/\s*Dept/\s*Sec\s*:\s*([^\n]+)", text_block, re.IGNORECASE)
            sem = m.group(1).strip() if m else ""
        if sem:
            meta["Semester / Dept / Sec"] = sem

        adv = _extract_kv_from_banners(("name of the class advisor", "class advisor"))
        if not adv:
            m = re.search(r"Name of the Class Advisor\s*:\s*([^\n]+)", text_block, re.IGNORECASE)
            adv = m.group(1).strip() if m else ""
        if adv:
            meta["Class Advisor"] = adv

        rep_no = _extract_kv_from_banners(("assessment report no",))
        if not rep_no:
            m = re.search(r"Assessment Report No\.?\s*:\s*([IVX0-9A-Za-z]+)", text_block, re.IGNORECASE)
            rep_no = m.group(1).strip() if m else ""
        if rep_no:
            meta["Assessment Report No."] = rep_no

        period = _extract_kv_from_banners(("assessment report period",))
        if not period:
            m = re.search(
                r"(?:Assessment Report Period\s*:?\s*)?(\d{2}\.\d{2}\.\d{2,4}\s+[Tt][Oo]\s+\d{2}\.\d{2}\.\d{2,4})",
                text_block,
            )
            period = m.group(1).strip() if m else ""
        if period:
            meta["Assessment Report Period"] = period

        return meta

    @staticmethod
    def _make_section_sheet_name(sec_idx: int, meta: Dict[str, str], headers: List[str], seen: set) -> str:
        title = (meta.get("Report Title") or "").lower()
        rep_no = (meta.get("Assessment Report No.") or "").strip()
        period = (meta.get("Assessment Report Period") or "").strip()

        if "lab attendance" in title:
            short = "Lab_Atten_Assign"
        elif "supplementary" in title:
            short = "Supplem_Marks"
        elif "assignment" in title:
            short = "Assign_Marks"
        elif "cia i mark" in title:
            short = "CIA_I_Marks"
        elif "cia ii mark" in title:
            short = "CIA_II_Marks"
        elif "cia attendance" in title:
            short = "CIA_Atten"
        elif "attendence" in title or "attendance" in title:
            short = "Atten_Detail"
        else:
            short = "Acad_Report"

        if rep_no and not re.search(rf"(?:^|_){re.escape(rep_no.lower())}(?:$|_)", short.lower()):
            short = f"{short}_{rep_no}"
        if "01.07" in period and "24.10" in period:
            short = f"{short}_JulOct"
        elif "01.07" in period:
            short = f"{short}_JulSep"
        elif "07.09" in period:
            short = f"{short}_SepOct"

        base = re.sub(r'[\\/*?:\[\]]', "_", f"{sec_idx}_{short}").strip("_")[:31]
        cand = base
        suffix = 2
        while cand.lower() in seen:
            tag = f"_{suffix}"
            cand = f"{base[: 31 - len(tag)]}{tag}"
            suffix += 1
        seen.add(cand.lower())
        return cand

    @staticmethod
    def _is_legend_row(row: List[str]) -> bool:
        non = [c.strip() for c in row if str(c or "").strip()]
        if len(non) == 3 and non[0].isdigit() and int(non[0]) <= 25 and _SUBJ_CODE_RX.fullmatch(non[1]):
            return True
        if non and non[0].lower() in ("sl. no.", "sl.no.", "sl no") and any("subject code" in c.lower() for c in non):
            return True
        return False

    @staticmethod
    def _is_summary_stat_row(row: List[str]) -> Optional[str]:
        for cell in row[:4]:
            cl = " ".join(str(cell or "").lower().split()).strip()
            for lbl in _SUMMARY_ROW_LABELS:
                if cl == lbl or cl.startswith(lbl):
                    return str(cell).strip()
        return None

    @staticmethod
    def _format_cell_for_domain(raw_val: str, header: str) -> Any:
        s = str(raw_val or "").strip()
        if not s:
            return ""
        meta = AcademicReportExtractor.parse_subject_header(header)
        if s.upper() in ("AB", "#DIV/0!", "N/A", "-"):
            return s.upper() if s.upper() == "AB" else s
        if meta["metric_type"] == "attendance_pct":
            if re.fullmatch(r"\d{1,3}(?:\.\d+)?", s):
                num = float(s)
                if 0 <= num <= 100:
                    return f"{int(num) if num.is_integer() else round(num, 2)}%"
        return s

    @classmethod
    def extract_reports(
        cls,
        text_pages: List[Dict[str, Any]],
        tables: List[Dict[str, Any]],
    ) -> Dict[str, Any]:
        """
        Groups multi-page tables into distinct Academic Report sections, cleans headers & rows,
        detects ambiguous values (e.g. scientific-notation register numbers -> NEEDS_REVIEW),
        and returns structured DB/RAG records plus section summaries.
        """
        if not tables:
            return {"sections": [], "records": []}

        page_text_map = {int(tp.get("page", 1)): str(tp.get("text") or "") for tp in (text_pages or [])}

        # Group tables into report sections using continuation metadata
        raw_groups: List[List[Dict[str, Any]]] = []
        for tbl in tables:
            if tbl.get("continued_from_page") and raw_groups:
                raw_groups[-1].append(tbl)
            else:
                raw_groups.append([tbl])

        seen_sheets: set = set()
        sections: List[Dict[str, Any]] = []
        records: List[Dict[str, Any]] = []

        for sec_idx, grp in enumerate(raw_groups, start=1):
            lead = grp[0]
            lead_page = int(lead.get("page", 1))
            meta = cls.extract_report_metadata(
                lead.get("report_banner_rows") or [],
                page_text_map.get(lead_page, ""),
            )
            headers = list(lead.get("headers") or [])
            sheet_name = cls._make_section_sheet_name(sec_idx, meta, headers, seen_sheets)

            # Check if a mid-table repeated header inside the group has fuller course codes (e.g. Page 7)
            for t_part in grp:
                for row in t_part.get("rows") or []:
                    first_c = str(row[0] if len(row) > 0 else "").strip().lower()
                    if first_c in ("s.no.", "s.no", "sno") and len(row) == len(headers):
                        cand_codes = sum(1 for c in row if _SUBJ_CODE_RX.search(str(c or "")))
                        curr_codes = sum(1 for h in headers if _SUBJ_CODE_RX.search(str(h or "")))
                        if cand_codes > curr_codes:
                            for ci in range(3, len(headers)):
                                rc = " ".join(str(row[ci] or "").split()).strip()
                                if rc:
                                    # Preserve metric suffix if existing header had "- Atten %" / "- Mark ..."
                                    suffix = ""
                                    if " - " in headers[ci]:
                                        suffix = " - " + headers[ci].split(" - ", 1)[1]
                                    if suffix and suffix.lower() not in rc.lower():
                                        headers[ci] = f"{rc}{suffix}"
                                    else:
                                        headers[ci] = rc

            subject_legend: List[Dict[str, str]] = []
            summary_rows: List[List[str]] = []
            student_rows: List[Tuple[int, List[str]]] = []
            seen_student_keys: set = set()

            for t_part in grp:
                pno = int(t_part.get("page", lead_page))
                for row in t_part.get("rows") or []:
                    padded = [(str(row[i]).strip() if i < len(row) and row[i] is not None else "") for i in range(len(headers))]
                    if not any(padded):
                        continue

                    if cls._is_legend_row(padded):
                        non = [c for c in padded if c]
                        if len(non) >= 3 and non[0].isdigit():
                            subject_legend.append({"sl_no": non[0], "subject_code": non[1], "subject_name": non[2]})
                        continue

                    sum_lbl = cls._is_summary_stat_row(padded)
                    if sum_lbl:
                        summary_rows.append(padded)
                        continue

                    sno = padded[0] if len(padded) > 0 else ""
                    reg_no = padded[1] if len(padded) > 1 else ""
                    stud_name = padded[2] if len(padded) > 2 else ""

                    # Skip stray repeated header / subheader / faculty signature fragments
                    if sno.lower() in ("s.no.", "s.no", "sno", "sl.no.", "sl. no."):
                        continue
                    if any("signature" in c.lower() for c in padded[:3]):
                        continue
                    # Must have either a valid register number or student name + numeric S.NO.
                    if not (reg_no or (sno.isdigit() and stud_name)):
                        continue

                    dedup_key = (
                        sno.strip(),
                        reg_no.strip().lower(),
                        " ".join(stud_name.lower().split()),
                    )
                    if dedup_key in seen_student_keys:
                        continue
                    seen_student_keys.add(dedup_key)
                    student_rows.append((pno, padded))

            if not student_rows:
                continue

            report_label = meta.get("Report Title") or f"Report Section {sec_idx}"
            rep_no = meta.get("Assessment Report No.") or ""
            rep_period = meta.get("Assessment Report Period") or ""
            section_cat = f"{report_label} ({rep_no})".strip() if rep_no else report_label

            review_flagged = 0
            for pno, srow in student_rows:
                sno, reg_no, stud_name = srow[0], srow[1], srow[2]
                issues: List[str] = []
                if not sno:
                    issues.append("Missing S.NO. in source PDF grid")
                if not reg_no:
                    issues.append("Missing REGISTER NO.")
                elif _SCI_REG_RX.match(reg_no):
                    issues.append(f"Register number truncated in scientific notation ({reg_no}) in source PDF")

                row_dict: Dict[str, Any] = {
                    "_worksheet": sheet_name,
                    "_report_metadata": meta,
                    "_sheet_kind": "academic_report",
                }
                metric_summaries: List[str] = []
                for idx_h, hdr_name in enumerate(headers):
                    raw_cell = srow[idx_h] if idx_h < len(srow) else ""
                    if idx_h < 3:
                        row_dict[hdr_name] = raw_cell
                    else:
                        formatted_val = cls._format_cell_for_domain(raw_cell, hdr_name)
                        row_dict[hdr_name] = formatted_val
                        if formatted_val != "" and len(metric_summaries) < 4:
                            code_short = (_SUBJ_CODE_RX.search(hdr_name).group(1) if _SUBJ_CODE_RX.search(hdr_name) else hdr_name[:18])
                            metric_summaries.append(f"{code_short}: {formatted_val}")

                val_status = "needs_review" if issues else "valid"
                if issues:
                    review_flagged += 1
                row_dict["Validation Status"] = "NEEDS_REVIEW" if issues else "VALID"
                if issues:
                    row_dict["Review Note"] = "; ".join(issues)

                records.append({
                    "category": section_cat[:240],
                    "field_name": f"{reg_no or sno} - {stud_name}".strip(" -")[:480],
                    "value": f"Period: {rep_period or '-'} | " + (" | ".join(metric_summaries) if metric_summaries else f"{len(headers)-3} columns"),
                    "unit": "Attendance %" if "atten" in report_label.lower() else "Marks / Attendance",
                    "confidence": 0.94 if not issues else 0.72,
                    "page_number": pno,
                    "source_type": "table",
                    "validation_status": val_status,
                    "validation_note": "; ".join(issues) if issues else None,
                    "structured_row": row_dict,
                })

            # Append summary rows (Pass / Fail / Absent / Pass %) cleanly at the bottom of the report sheet
            for s_idx_r, sum_r in enumerate(summary_rows):
                sum_lbl = cls._is_summary_stat_row(sum_r) or sum_r[0] or f"Summary {s_idx_r + 1}"
                sum_dict: Dict[str, Any] = {
                    "_worksheet": sheet_name,
                    "_report_metadata": meta,
                    "_sheet_kind": "academic_report",
                    headers[0]: "",
                    headers[1] if len(headers) > 1 else "Metric": "",
                    headers[2] if len(headers) > 2 else "Summary": sum_lbl,
                }
                for idx_h in range(3, len(headers)):
                    sum_dict[headers[idx_h]] = sum_r[idx_h] if idx_h < len(sum_r) else ""
                sum_dict["Validation Status"] = "SUMMARY"
                records.append({
                    "category": f"{section_cat[:200]} Summary",
                    "field_name": sum_lbl[:480],
                    "value": " | ".join(c for c in sum_r[3:8] if c),
                    "unit": "Summary",
                    "confidence": 0.95,
                    "page_number": int(grp[-1].get("page", lead_page)),
                    "source_type": "table",
                    "validation_status": "valid",
                    "structured_row": sum_dict,
                })

            sections.append({
                "section_index": sec_idx,
                "worksheet_name": sheet_name,
                "pages": sorted({int(t.get("page", lead_page)) for t in grp}),
                "metadata": meta,
                "headers": headers,
                "student_count": len(student_rows),
                "summary_count": len(summary_rows),
                "review_flagged_count": review_flagged,
                "subject_legend": subject_legend,
            })

        return {"sections": sections, "records": records}
