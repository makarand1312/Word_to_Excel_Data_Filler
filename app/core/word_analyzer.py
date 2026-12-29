"""
Word Document Analyzer Module
Extracts structured information from Microsoft Word documents (.docx),
including paragraphs, headings, tables (2-column, multi-column, labeled inspection tables, merged-cell tables, lifting tackles tables),
headers, footers, key-value pairs, and multi-report items.
"""

import os
import re
from typing import Dict, List, Any, Optional
import docx
from docx.table import Table


class WordAnalyzer:
    """Parses and extracts key-value pairs, structured fields, and inspection reports from Word documents."""

    def __init__(self, file_path: str):
        self.file_path = file_path
        self.file_name = os.path.basename(file_path)

    @staticmethod
    def extract_tackle_info(text: str) -> tuple:
        """Extracts serial number and SWL (Safe Working Load) from tackle description blocks."""
        if not text:
            return None, None

        sr_val = None
        swl_val = None

        trailing_delims = [
            'Safe Working Load', 'Safe', 'SWL', 'Length', 'Effective',
            'Make', 'Size', 'Location', 'Pin', 'Wire', 'Dia', 'Diameter',
            'Capacity', 'Chain'
        ]
        invalid_sr_labels = {
            'sr. no', 'sr no', 'sr, no', 'id. no', 'id no', 'sl. no', 'sl no',
            'no.', 'no', 'serial number', 'serial no'
        }

        def _clean_sr(raw_cand: str) -> Optional[str]:
            cand = raw_cand.strip()
            cand = re.sub(r'^[\s,;:.\-]+', '', cand).strip()
            for delim in trailing_delims:
                m_d = re.search(r'(?:,\s*|\s+)' + re.escape(delim) + r'\b', cand, flags=re.I)
                if m_d:
                    cand = cand[:m_d.start()].strip()
            cand = re.sub(r'^[\s,;:.\-]+', '', cand).strip()
            cand = re.sub(r'[\s,;:.]+$', '', cand).strip()
            if cand and cand.lower().rstrip(': .,') not in invalid_sr_labels:
                return cand
            return None

        sr_label_core = r'(?:Sr[.,]?\s*No|Id[.,]?\s*No|Sl[.,]?\s*No|Serial(?:\s*(?:No|Number))?)'
        pat_sr_line_start = re.compile(r'^\s*' + sr_label_core + r'[.,:\-\s]*(.*)$', re.IGNORECASE)
        pat_sr_inline = re.compile(
            r'\b' + sr_label_core + r'[.,:\-\s]*([A-Za-z0-9\-_\./\(\)\s]+?)(?=\s*(?:Safe|SWL|Length|Effective|Make|Size|Location|Pin|Wire|Dia|Capacity|Chain|\n|$|,\s*(?:Pin|Size|Length|Safe|Make)))',
            re.IGNORECASE
        )

        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

        # Priority 1: Dedicated line starting with Sr. No. / Sr, No, / ID. No. / Sl. No. / Serial No.
        # (Avoids picking up parent tackle Sr. No. referenced in "Bow Shackle attached to ... Sr. No.: ...")
        for ln in lines:
            m_start = pat_sr_line_start.match(ln)
            if m_start:
                cand = _clean_sr(m_start.group(1))
                if cand:
                    sr_val = cand
                    break

        # Priority 2: Inline Sr. No. on lines that do NOT reference another attached parent tackle
        if not sr_val:
            for ln in lines:
                if re.search(r'\battached\b', ln, re.IGNORECASE):
                    continue
                m_in = pat_sr_inline.search(ln)
                if m_in:
                    cand = _clean_sr(m_in.group(1))
                    if cand:
                        sr_val = cand
                        break

        # Priority 3: Last-resort fallback across any remaining text
        if not sr_val:
            m_fb = pat_sr_inline.search(text)
            if m_fb:
                sr_val = _clean_sr(m_fb.group(1))

        pat_swl_pre = re.compile(r'(\d+(?:\.\d+)?\s*(?:Ton|Tons|Kg|Kgs|T|tonne|tonnes))\s*SWL\b', re.IGNORECASE)
        swl_m_pre = pat_swl_pre.search(text)

        pat_swl = re.compile(r'(?:Safe\s*Working\s*Load|SWL)\s*[:.]?\s*([^\n;]+)', re.IGNORECASE)
        swl_m = pat_swl.search(text)
        if swl_m:
            cand = swl_m.group(1).strip()
            for kw in ['Location', 'Pin', 'Size', 'Effective', 'Length', 'Make', 'Webbing', 'Sling', 'Shackle']:
                if kw.lower() in cand.lower():
                    cand = re.split(kw, cand, flags=re.I)[0].strip()
            cand = cand.rstrip(' ,;:')
            if not re.search(r'\d', cand) and swl_m_pre:
                cand = swl_m_pre.group(1).strip().rstrip(' ,;:')
            if cand and cand.lower().rstrip(': .') not in ['swl', 'safe working load', 'load', 'safe load', 'capacity']:
                if re.search(r'\d', cand):
                    swl_val = cand
        elif swl_m_pre:
            cand = swl_m_pre.group(1).strip().rstrip(' ,;:')
            if cand:
                swl_val = cand

        return sr_val, swl_val

    def analyze(self) -> Dict[str, Any]:
        """Analyzes the Word document and returns extracted entries and structural metadata."""
        if not os.path.exists(self.file_path):
            raise FileNotFoundError(f"Document not found: {self.file_path}")

        doc = docx.Document(self.file_path)

        entries: List[Dict[str, Any]] = []
        headings: List[Dict[str, Any]] = []
        reports: List[Dict[str, Any]] = []
        tackles: List[Dict[str, Any]] = []

        # Find main document title / plant name from headings or top paragraphs
        doc_title = ""
        doc_subject = ""
        non_empty_top_paras = [p.text.strip() for p in doc.paragraphs[:6] if p.text.strip()]
        if non_empty_top_paras:
            doc_title = non_empty_top_paras[0]
            # Extract concise subject (e.g. "TAPS PLANT" from "SUMMARY OF ... @ TAPS PLANT",
            # "APOLLO LINE FLT QSK 78" from "APOLLO LINE FLT QSK 78 @ CUMMINS...",
            # or "PLANT A" from "SUMMARY OF LIFTING TACKLES - PLANT A" / "... FOR PLANT A")
            for tp in non_empty_top_paras[:3]:
                if "@" in tp:
                    left, right = tp.split("@", 1)
                    left_clean = left.strip()
                    right_clean = right.strip()
                    if re.match(r"^(?:summary|report|certificate|inspection)\b", left_clean, re.I):
                        doc_subject = right_clean
                    else:
                        doc_subject = left_clean
                    break
            if not doc_subject:
                m_dash = re.match(
                    r"^(?:summary|report|certificate|inspection(?:\s+report)?)\s+(?:of|for)\s+.+?(?:\s*[-–—]\s*|\s+for\s+)(.+)$",
                    doc_title,
                    re.I
                )
                if m_dash:
                    doc_subject = m_dash.group(1).strip()

        # 1. Extract from Headers and Footers
        for sec_idx, section in enumerate(doc.sections):
            try:
                for p_idx, p in enumerate(section.header.paragraphs):
                    text = p.text.strip()
                    if text:
                        kv_pairs = self._extract_key_values_from_text(text)
                        for k, v in kv_pairs:
                            entries.append(self._create_entry(
                                source_type="header",
                                location=f"Section {sec_idx + 1} Header, Line {p_idx + 1}",
                                key=k,
                                value=v,
                                raw_text=text
                            ))
            except Exception:
                pass

            try:
                for p_idx, p in enumerate(section.footer.paragraphs):
                    text = p.text.strip()
                    if text:
                        kv_pairs = self._extract_key_values_from_text(text)
                        for k, v in kv_pairs:
                            entries.append(self._create_entry(
                                source_type="footer",
                                location=f"Section {sec_idx + 1} Footer, Line {p_idx + 1}",
                                key=k,
                                value=v,
                                raw_text=text
                            ))
            except Exception:
                pass

        # 2. Extract from Paragraphs and Headings
        current_section = doc_title or "General"
        for p_idx, p in enumerate(doc.paragraphs):
            text = p.text.strip()
            if not text:
                continue

            style_name = p.style.name if p.style else ""
            if "heading" in style_name.lower() or "title" in style_name.lower() or "SUMMARY OF" in text.upper():
                current_section = text
                headings.append({
                    "text": text,
                    "level": style_name,
                    "paragraph_index": p_idx
                })
                continue

            bold_prefix_pair = self._extract_bold_prefix_pair(p)
            if bold_prefix_pair:
                k, v = bold_prefix_pair
                entries.append(self._create_entry(
                    source_type="paragraph",
                    location=f"Paragraph {p_idx + 1}",
                    key=k,
                    value=v,
                    raw_text=text,
                    section=current_section
                ))
                continue

            kv_pairs = self._extract_key_values_from_text(text)
            for k, v in kv_pairs:
                entries.append(self._create_entry(
                    source_type="paragraph",
                    location=f"Paragraph {p_idx + 1}",
                    key=k,
                    value=v,
                    raw_text=text,
                    section=current_section
                ))

        # 3. Extract from Tables
        global_tackle_idx = 1
        prev_tackle_cols: Optional[tuple] = None
        prev_tackle_headers: List[str] = []
        for t_idx, table in enumerate(doc.tables):
            # Check if this table is a Lifting Tackles register table
            # (columns: Sr. No., Description, Test Date, Due Date, or SWL / Capacity columns)
            first_row_cells = [c.text.strip().lower() for c in table.rows[0].cells] if table.rows else []
            looks_like_header = all(len(c) <= 40 and "\n" not in c for c in first_row_cells)
            is_tackle_table = looks_like_header and (
                (any("description" in c for c in first_row_cells) and any("date" in c for c in first_row_cells)) or
                (any("swl" in c or "safe working" in c for c in first_row_cells) and any("sr" in c or "serial" in c or "desc" in c for c in first_row_cells))
            )
            # Also detect headerless continuation tackle tables created by Word page breaks
            row0_joined = " ".join(first_row_cells)
            is_continuation_tackle_table = (
                not is_tackle_table and
                prev_tackle_cols is not None and
                len(first_row_cells) >= 2 and
                any(k in row0_joined for k in ("safe working load", "swl", "working load limit", "wll", "rated capacity")) and
                bool(re.search(r"\b(?:sr[.,]?\s*no|id[.,]?\s*no|sl[.,]?\s*no|serial)", row0_joined))
            )
            if is_tackle_table or is_continuation_tackle_table:
                if is_tackle_table:
                    # Find column indices from headers if available
                    desc_col_idx = 1
                    test_dt_col_idx = 2
                    due_dt_col_idx = 3
                    for c_i, h_text in enumerate(first_row_cells):
                        if "description" in h_text or "equipment" in h_text or "tackle" in h_text:
                            desc_col_idx = c_i
                        elif "test date" in h_text or "inspection date" in h_text:
                            test_dt_col_idx = c_i
                        elif "due date" in h_text:
                            due_dt_col_idx = c_i
                    prev_tackle_cols = (desc_col_idx, test_dt_col_idx, due_dt_col_idx)
                    prev_tackle_headers = first_row_cells
                    header_ref_cells = first_row_cells
                    row_iter = enumerate(table.rows[1:], 1)
                else:
                    desc_col_idx, test_dt_col_idx, due_dt_col_idx = prev_tackle_cols
                    header_ref_cells = prev_tackle_headers
                    row_iter = enumerate(table.rows, 0)

                # Lifting Tackles Register Table
                for r_idx, row in row_iter:
                    row_cell_texts = [c.text.strip().lower() for c in row.cells]
                    if (any("description" in t for t in row_cell_texts) and any("date" in t or "due" in t or "test" in t for t in row_cell_texts)) or \
                       all(t in ["", "sr. no.", "sr. no", "sr no", "description", "test date", "due date", "swl", "safe working load"] for t in row_cell_texts):
                        continue

                    desc_text = row.cells[desc_col_idx].text.strip() if len(row.cells) > desc_col_idx else ""
                    test_dt = row.cells[test_dt_col_idx].text.strip() if len(row.cells) > test_dt_col_idx else ""
                    due_dt = row.cells[due_dt_col_idx].text.strip() if len(row.cells) > due_dt_col_idx else ""

                    sr_no, swl = self.extract_tackle_info(desc_text)

                    # Check other cells in this row if sr_no or swl is not yet found
                    if not sr_no or not swl:
                        for other_idx, other_cell in enumerate(row.cells):
                            if other_idx == desc_col_idx:
                                continue
                            other_text = other_cell.text.strip()
                            if not other_text:
                                continue
                            if other_text.lower().rstrip(': .') in ['sr. no', 'sr no', 'id. no', 'sl. no', 'no.', 'no', 'serial number', 'serial no', 'swl', 'safe working load', 'load', 'description', 'test date', 'due date']:
                                continue
                            header_for_cell = header_ref_cells[other_idx] if other_idx < len(header_ref_cells) else ""
                            if not swl and any(k in header_for_cell for k in ["swl", "safe working", "capacity"]):
                                swl = other_text.rstrip(' ,;:')
                            elif not sr_no and any(k in header_for_cell for k in ["serial", "sr. no", "sr.no", "id no"]):
                                # Never mistake row sequence numbers like "1", "2.", "4)" in column 0 for serial numbers
                                if other_idx != 0 or not other_text.rstrip('.) ').isdigit():
                                    sr_no = other_text.rstrip(' ,;:')
                            cell_sr, cell_swl = self.extract_tackle_info(other_text)
                            if not sr_no and cell_sr:
                                sr_no = cell_sr
                            if not swl and cell_swl:
                                swl = cell_swl

                    if sr_no and sr_no.lower().rstrip(': .') in ['sr. no', 'sr no', 'id. no', 'sl. no', 'no.', 'no', 'serial number', 'serial no']:
                        sr_no = None
                    if swl and swl.lower().rstrip(': .') in ['swl', 'safe working load', 'load', 'safe load', 'capacity']:
                        swl = None

                    if not sr_no and not swl:
                        continue

                    tackle_item = {
                        "item_index": global_tackle_idx,
                        "table_index": t_idx + 1,
                        "row_index": r_idx,
                        "doc_name": self.file_name,
                        "plant_context": current_section,
                        "sr_no": sr_no,
                        "swl": swl,
                        "full_description": desc_text,
                        "test_date": test_dt,
                        "due_date": due_dt
                    }
                    tackles.append(tackle_item)

                    if sr_no:
                        entries.append(self._create_entry(
                            source_type="table_cell",
                            location=f"Table {t_idx + 1}, Row {r_idx + 1} (Tackle {global_tackle_idx})",
                            key=f"Tackle Sr. No. {global_tackle_idx}",
                            value=f"Sr. No.: {sr_no}",
                            raw_text=desc_text,
                            section=current_section
                        ))
                    if swl:
                        entries.append(self._create_entry(
                            source_type="table_cell",
                            location=f"Table {t_idx + 1}, Row {r_idx + 1} (Tackle {global_tackle_idx} SWL)",
                            key=f"Tackle SWL {global_tackle_idx}",
                            value=f"SWL: {swl}",
                            raw_text=desc_text,
                            section=current_section
                        ))
                    global_tackle_idx += 1
            else:
                table_entries, report_obj = self._analyze_table_and_report(table, t_idx + 1, current_section)
                entries.extend(table_entries)
                if report_obj:
                    reports.append(report_obj)

        return {
            "file_name": self.file_name,
            "file_path": self.file_path,
            "doc_title": doc_title,
            "doc_subject": doc_subject,
            "paragraphs_count": len(doc.paragraphs),
            "tables_count": len(doc.tables),
            "sections_count": len(doc.sections),
            "headings": headings,
            "entries_count": len(entries),
            "entries": entries,
            "reports_count": len(reports),
            "reports": reports,
            "tackles_count": len(tackles),
            "tackles": tackles
        }

    def _create_entry(self, source_type: str, location: str, key: str, value: str,
                      raw_text: str = "", section: str = "General") -> Dict[str, Any]:
        clean_key = key.strip().rstrip(":- ")
        clean_val = value.strip()
        data_type = self._infer_data_type(clean_val)

        return {
            "doc_name": self.file_name,
            "source_type": source_type,
            "location": location,
            "key": clean_key,
            "value": clean_val,
            "raw_text": raw_text or f"{clean_key}: {clean_val}",
            "section": section,
            "data_type": data_type
        }

    def _extract_bold_prefix_pair(self, paragraph) -> Optional[tuple]:
        runs = paragraph.runs
        if not runs or len(runs) < 2:
            return None

        first_run = runs[0]
        if first_run.bold and ":" in first_run.text:
            key = first_run.text.replace(":", "").strip()
            rest_text = "".join(r.text for r in runs[1:]).strip()
            if key and rest_text:
                return key, rest_text

        if first_run.bold and 2 < len(first_run.text.strip()) < 50:
            key = first_run.text.strip().rstrip(":-")
            rest_text = "".join(r.text for r in runs[1:]).strip().lstrip(":- ").strip()
            if key and rest_text:
                return key, rest_text

        return None

    def _extract_key_values_from_text(self, text: str) -> List[tuple]:
        pairs = []
        lines = text.split("\n")
        for line in lines:
            line = line.strip()
            if not line:
                continue

            match = re.match(r"^([A-Za-z0-9\s\(\)/#\.\-_]{2,45})\s*[:=]\s*(.+)$", line)
            if match:
                k, v = match.groups()
                k = k.strip()
                v = v.strip()
                if k.lower() not in ["http", "https", "ftp", "note", "warning"] and v:
                    pairs.append((k, v))
            else:
                match_bullet = re.match(r"^[\*\-•]\s*([A-Za-z0-9\s\(\)/#\.\-_]{2,45})\s*[:=]\s*(.+)$", line)
                if match_bullet:
                    k, v = match_bullet.groups()
                    if v:
                        pairs.append((k.strip(), v.strip()))

        return pairs

    def _analyze_table_and_report(self, table: Table, table_idx: int, section_context: str) -> tuple:
        entries: List[Dict[str, Any]] = []
        rows = table.rows
        if not rows:
            return entries, None

        report_fields: Dict[str, str] = {}

        for r_idx, row in enumerate(rows):
            raw_cells = [c.text.strip() for c in row.cells]
            dedup = []
            for text_chunk in raw_cells:
                if not dedup or text_chunk != dedup[-1]:
                    dedup.append(text_chunk)
            dedup = [x for x in dedup if x]

            if not dedup:
                continue

            if len(dedup) >= 4 and dedup[2] == ":":
                key_text = dedup[1].rstrip(":- .")
                val_text = dedup[3]
                entries.append(self._create_entry(
                    source_type="table_cell",
                    location=f"Table {table_idx}, Row {r_idx + 1} ({key_text})",
                    key=key_text,
                    value=val_text,
                    raw_text=f"{key_text}: {val_text}",
                    section=section_context
                ))
                report_fields[key_text.lower()] = val_text

            elif len(dedup) >= 3 and dedup[1] == ":":
                key_text = dedup[0].rstrip(":- .")
                val_text = dedup[2]
                entries.append(self._create_entry(
                    source_type="table_cell",
                    location=f"Table {table_idx}, Row {r_idx + 1} ({key_text})",
                    key=key_text,
                    value=val_text,
                    raw_text=f"{key_text}: {val_text}",
                    section=section_context
                ))
                report_fields[key_text.lower()] = val_text

            elif len(dedup) == 2:
                key_text = dedup[0].rstrip(":- .")
                val_text = dedup[1]
                if r_idx == 0 and any(h in key_text.lower() for h in ["parameter", "field", "item", "description", "property"]):
                    continue
                entries.append(self._create_entry(
                    source_type="table_cell",
                    location=f"Table {table_idx}, Row {r_idx + 1} ({key_text})",
                    key=key_text,
                    value=val_text,
                    raw_text=f"{key_text}: {val_text}",
                    section=section_context
                ))
                report_fields[key_text.lower()] = val_text

        report_obj = None
        id_key = next((v for k, v in report_fields.items() if "identification" in k or "description of the storage rack" in k or "serial" in k or "asset id" in k), None)
        app_key = next((v for k, v in report_fields.items() if "application" in k), None)
        loc_key = next((v for k, v in report_fields.items() if "location" in k), None)
        swl_key = next((v for k, v in report_fields.items() if "safe working load" in k or "swl" in k or "capacity" in k), None)
        dt_key = next((v for k, v in report_fields.items() if "date of inspection" in k or "test date" in k or "inspection date" in k), None)
        due_key = next((v for k, v in report_fields.items() if "due date" in k), None)
        details_key = next((v for k, v in report_fields.items() if "details of storage rack" in k or "equipment details" in k), None)

        if id_key or (app_key and loc_key):
            clean_id = (id_key or f"Item {table_idx}").strip()
            report_obj = {
                "report_index": table_idx,
                "table_index": table_idx,
                "id": clean_id,
                "application": (app_key or "").strip(),
                "details": (details_key or "").strip(),
                "location": (loc_key or "").strip(),
                "safe_working_load": (swl_key or "").strip(),
                "date_of_inspection": (dt_key or "").strip(),
                "due_date_of_inspection": (due_key or "").strip(),
                "all_fields": report_fields
            }

        return entries, report_obj

    def _infer_data_type(self, val: str) -> str:
        if not val:
            return "empty"

        date_patterns = [
            r"^\d{1,2}[-/\.]\d{1,2}[-/\.]\d{2,4}$",
            r"^\d{4}[-/\.]\d{1,2}[-/\.]\d{1,2}$",
            r"^\d{1,2}\s+(January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+\d{2,4}$"
        ]
        for pat in date_patterns:
            if re.match(pat, val, re.IGNORECASE):
                return "date"

        if re.search(r"\b(kg|lbs|bar|psi|mm|cm|m|v|kw|hz|tonnes|tons|kpa|mpa|c|f)\b", val, re.IGNORECASE):
            return "measurement"

        clean_num = val.replace(",", "").replace("$", "").replace("€", "").replace("£", "").strip()
        try:
            float(clean_num)
            return "numeric"
        except ValueError:
            pass

        return "string"
