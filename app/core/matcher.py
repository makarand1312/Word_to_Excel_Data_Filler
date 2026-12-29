"""
Intelligent Document Matching Engine
Matches Word document content with Excel worksheet cells using
exact matching, normalized matching, semantic synonym clusters,
RapidFuzz fuzzy similarity, contextual heuristics, conflict detection,
and multi-row tabular register composite matching.
"""

import re
from typing import Dict, List, Any, Optional, Tuple, Set
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string
from rapidfuzz import fuzz
from app.core.doc_sheet_matcher import DocumentWorksheetMatcher
from app.core.word_analyzer import WordAnalyzer


class DocumentMatcher:
    """Matches Word document extracted entries to Excel template fields."""

    RAW_SYNONYM_CLUSTERS = [
        {"company name", "name of organization", "organization", "client", "customer", "entity", "company", "firm name"},
        {"certificate number", "certificate reference no", "certificate ref no", "cert no", "certificate no", "cert id", "reference number", "ref no", "certificate #"},
        {"inspection date", "date of inspection", "audit date", "test date", "date inspected", "examination date", "survey date"},
        {"due date", "due date of inspection", "expiry date", "valid until", "valid to", "expiration date"},
        {"equipment description", "description of equipment", "equipment name", "machine description", "item description", "asset description", "apparatus description"},
        {"maximum load", "rated capacity", "safe working load", "swl", "maximum capacity", "working load limit", "wll", "load capacity", "design load"},
        {"test result", "inspection result", "test status", "inspection status", "findings", "test findings", "pass fail", "verdict"},
        {"serial number", "serial no", "s n", "equipment s n", "serial #", "sr no"},
        {"manufacturer", "make", "oem", "brand", "producer", "supplier", "vendor"},
        {"model number", "model", "model no", "equipment model", "model #"},
        {"inspector name", "inspected by", "auditor", "technician", "examiner", "surveyor", "certified by"},
        {"remarks", "comments", "notes", "observations", "recommendations", "notes remarks", "general remarks"},
        {"location", "site", "facility", "installation location", "plant location", "workplace address", "address"},
        {"operating pressure", "working pressure", "design pressure", "test pressure", "max pressure", "pressure rating"},
        {"power rating", "rated power", "electrical rating", "power output", "motor power", "voltage rating"},
        {"issue date", "date of issue", "issued on", "certification date", "approval date"}
    ]

    _NORMALIZED_CLUSTERS: Optional[List[Set[str]]] = None

    @classmethod
    def _get_normalized_clusters(cls) -> List[Set[str]]:
        if cls._NORMALIZED_CLUSTERS is None:
            clusters = []
            for raw_cluster in cls.RAW_SYNONYM_CLUSTERS:
                norm_set = set()
                for phrase in raw_cluster:
                    cleaned = cls.static_normalize(phrase)
                    if cleaned:
                        norm_set.add(cleaned)
                clusters.append(norm_set)
            cls._NORMALIZED_CLUSTERS = clusters
        return cls._NORMALIZED_CLUSTERS

    @staticmethod
    def static_normalize(text: str) -> str:
        if not text:
            return ""
        t = text.lower()
        t = re.sub(r"[\.:\-_/,\(\)#\*•]", " ", t)
        words = [w for w in t.split() if w not in {"the", "of", "for", "a", "an", "and", "in", "to", "is"}]
        return " ".join(words)

    @classmethod
    def is_swl_or_sr_field(cls, label_text: str) -> bool:
        """
        Determines if a field qualifies as an SWL (Safe Working Load) or Serial Number field.
        Used for strict filtering under 'SWL Mapping' processing scope.
        """
        if not label_text:
            return False
        cleaned = cls.static_normalize(label_text).lower()
        tokens = set(cleaned.split())

        # Serial Number indicators
        sr_tokens = {"sr", "serial", "sn", "sno"}
        if bool(sr_tokens & tokens) or "sr no" in cleaned or "serial number" in cleaned or "serial no" in cleaned:
            return True

        # SWL / Capacity indicators
        swl_phrases = [
            "swl", "safe working load", "rated capacity", "maximum load",
            "working load limit", "wll", "max load", "max swl", "load capacity"
        ]
        if any(p in cleaned for p in swl_phrases):
            return True

        return False

    def __init__(
        self,
        excel_data: Dict[str, Any],
        word_docs_data: List[Dict[str, Any]],
        confirmed_doc_sheet_map: Optional[Dict[str, str]] = None,
        scenario_name: str = "SWL Mapping",
        sheet_processing_scopes: Optional[Dict[str, str]] = None
    ):
        self.excel_data = excel_data
        self.word_docs_data = word_docs_data
        self.confirmed_doc_sheet_map = confirmed_doc_sheet_map or {}
        self.scenario_name = "SWL Mapping"
        self.sheet_processing_scopes = {}

        # 1. Stage A: Run Document-to-Worksheet Matcher
        self.doc_sheet_proposals = DocumentWorksheetMatcher.match_documents(word_docs_data, excel_data)

        # 2. Build active document-to-worksheet map
        self.active_doc_sheet_map: Dict[str, str] = dict(self.confirmed_doc_sheet_map)
        for p in self.doc_sheet_proposals:
            d_name = p["doc_name"]
            p_sheet = p.get("proposed_sheet")
            if d_name not in self.active_doc_sheet_map and p_sheet and (p.get("approved") or p.get("status") in ["Confirmed", "Needs Review"]):
                self.active_doc_sheet_map[d_name] = p_sheet

        # Annotate doc_sheet_proposals with SWL Mapping scope
        for p in self.doc_sheet_proposals:
            p["processing_scope"] = "SWL Mapping"
            p["available_scopes"] = ["SWL Mapping"]

        # Invert to map: sheet_name -> list of doc_names
        self.sheet_to_docs_map: Dict[str, List[str]] = {}
        for dname, sname in self.active_doc_sheet_map.items():
            if sname not in self.sheet_to_docs_map:
                self.sheet_to_docs_map[sname] = []
            self.sheet_to_docs_map[sname].append(dname)

        # Support Section 4 safely: only allow context fallback for UNASSIGNED documents
        # (never steal a document that is already mapped to another worksheet!)
        assigned_doc_names = set(self.active_doc_sheet_map.keys())
        for sheet_dict in excel_data.get("sheets", []):
            s_name = sheet_dict.get("name")
            if s_name and s_name not in self.sheet_to_docs_map:
                best_doc = None
                best_overlap = 0
                sheet_tokens = DocumentWorksheetMatcher.extract_sheet_context_keywords(sheet_dict)
                for doc in word_docs_data:
                    d_fname = doc.get("file_name")
                    if d_fname in assigned_doc_names:
                        continue
                    doc_tokens = DocumentWorksheetMatcher.extract_document_context_keywords(doc)
                    overlap = len(sheet_tokens & doc_tokens)
                    if overlap > best_overlap:
                        best_overlap = overlap
                        best_doc = d_fname
                if best_doc and best_overlap >= 3:
                    self.sheet_to_docs_map[s_name] = [best_doc]
                    self.active_doc_sheet_map[best_doc] = s_name
                    assigned_doc_names.add(best_doc)

        self.docs_by_name: Dict[str, Dict[str, Any]] = {d.get("file_name"): d for d in word_docs_data}

        self.all_word_entries: List[Dict[str, Any]] = []
        self.all_word_reports: List[Dict[str, Any]] = []
        self.all_word_tackles: List[Dict[str, Any]] = []

        for doc in word_docs_data:
            self.all_word_entries.extend(doc.get("entries", []))
            self.all_word_reports.extend(doc.get("reports", []))
            self.all_word_tackles.extend(doc.get("tackles", []))

    def get_sheet_scope(self, sheet_name: str, doc_name: Optional[str] = None) -> str:
        """Returns the effective processing scope: always 'SWL Mapping'."""
        return "SWL Mapping"

    def _get_tackles_for_sheet(self, sheet_name: str) -> List[Dict[str, Any]]:
        if not self.all_word_tackles:
            return []

        s_words = set(re.findall(r'[a-zA-Z0-9]+', sheet_name.lower()))
        specific_sheet_words = {w for w in s_words if w not in {'lt', 'sheet', 'summary', 'data', 'plant'}}
        if not specific_sheet_words:
            specific_sheet_words = {w for w in s_words if w not in {'lt', 'sheet', 'summary', 'data'}}

        groups: Dict[Tuple[str, str], List[Dict[str, Any]]] = {}
        for t in self.all_word_tackles:
            key = (t.get("doc_name", ""), t.get("plant_context", ""))
            if key not in groups:
                groups[key] = []
            groups[key].append(t)

        if len(groups) == 1:
            return list(groups.values())[0]

        best_tackles: List[Dict[str, Any]] = []
        best_overlap = -1

        for (dname, context), t_list in groups.items():
            combined_text = f"{dname} {context}".lower()
            context_words = set(re.findall(r'[a-zA-Z0-9]+', combined_text))
            overlap = len(specific_sheet_words & context_words)
            if overlap > best_overlap:
                best_overlap = overlap
                best_tackles = t_list

        return best_tackles

    def normalize_text(self, text: str) -> str:
        return self.static_normalize(text)

    def are_synonyms(self, norm_a: str, norm_b: str) -> bool:
        if not norm_a or not norm_b:
            return False

        if norm_a == norm_b:
            return True

        for cluster in self._get_normalized_clusters():
            if norm_a in cluster and norm_b in cluster:
                return True

        return False

    def build_composite_description(self, report: Dict[str, Any]) -> str:
        """Builds a multi-line composite description block matching standard register cards."""
        lines = []
        app = report.get("application", "").strip()
        if app:
            lines.append(app)

        rep_id = report.get("id", "").strip()
        if rep_id:
            if rep_id.lower().startswith("rack ") or rep_id.lower().startswith("sr. no"):
                lines.append(f"Sr. No.: {rep_id.replace('Rack ', 'Rack ')}")
            else:
                lines.append(f"Sr. No.: {rep_id}")

        details = report.get("details", "").strip()
        if details:
            lines.append(details)

        loc = report.get("location", "").strip()
        if loc:
            lines.append(f"Location: {loc}")

        swl = report.get("safe_working_load", "").strip()
        if swl:
            lines.append(f"Safe Working Load: {swl}")

        return "\n".join(lines)

    def calculate_match_score(self, excel_field: Dict[str, Any], word_entry: Dict[str, Any]) -> Tuple[float, str]:
        excel_label = excel_field.get("base_label") or excel_field.get("label", "")
        word_key = word_entry.get("key", "")

        norm_excel = self.normalize_text(excel_label)
        norm_word = self.normalize_text(word_key)

        if not norm_excel or not norm_word:
            return 0.0, "None"

        if len(norm_excel) > 60:
            return 0.0, "None"

        base_score = 0.0
        method = "None"

        if excel_label.strip().lower() == word_key.strip().lower():
            base_score = 0.99
            method = "Exact Match"
        elif norm_excel == norm_word:
            base_score = 0.97
            method = "Normalized Match"
        elif self.are_synonyms(norm_excel, norm_word):
            base_score = 0.95
            method = "Semantic Synonym"
        else:
            token_sort = fuzz.token_sort_ratio(norm_excel, norm_word) / 100.0
            token_set = fuzz.token_set_ratio(norm_excel, norm_word) / 100.0
            max_fuzz = max(token_sort, token_set)

            if max_fuzz >= 0.88:
                base_score = max_fuzz * 0.90
                method = "Fuzzy Label Match"
            elif max_fuzz >= 0.75:
                base_score = max_fuzz * 0.80
                method = "Partial Text Match"
            else:
                base_score = max_fuzz * 0.50
                method = "Weak Match"

        sheet_name = excel_field.get("sheet", "").lower()
        doc_name = word_entry.get("doc_name", "").lower()
        section_name = word_entry.get("section", "").lower()

        context_boost = 0.0
        norm_sheet = self.normalize_text(sheet_name)
        if norm_sheet:
            if norm_sheet in doc_name or any(w in doc_name for w in norm_sheet.split() if len(w) > 3):
                context_boost += 0.04
            if norm_sheet in section_name or any(w in section_name for w in norm_sheet.split() if len(w) > 3):
                context_boost += 0.04

        final_score = min(1.0, base_score + context_boost)
        return round(final_score, 3), method

    def match(self) -> Dict[str, Any]:
        """
        Executes matching across both standard form fields and multi-row tabular registers.
        """
        excel_fields = self.excel_data.get("fields", [])
        proposals: List[Dict[str, Any]] = []
        conflicts: List[Dict[str, Any]] = []
        unmatched_fields: List[Dict[str, Any]] = []

        mapping_id = 1

        # Track sheets processed via SWL Multi-Record Register Matcher
        swl_processed_sheets = set()

        for sheet_dict in self.excel_data.get("sheets", []):
            s_name = sheet_dict.get("name")
            if not s_name:
                continue

            assigned_docs = self.sheet_to_docs_map.get(s_name, [])
            if not assigned_docs:
                continue

            sheet_scope = self.get_sheet_scope(s_name, assigned_docs[0])
            if sheet_scope != "SWL Mapping":
                continue

            # Gather all tackles from assigned documents
            scoped_tackles = []
            for dname in assigned_docs:
                doc_obj = self.docs_by_name.get(dname)
                if doc_obj:
                    scoped_tackles.extend(doc_obj.get("tackles", []))

            if not scoped_tackles:
                continue

            swl_processed_sheets.add(s_name)

            # Determine Table Layout
            t_layout = sheet_dict.get("table_layout") or {}
            sr_col = t_layout.get("sr_col") or 3
            swl_col = t_layout.get("swl_col") or 4
            start_row = t_layout.get("start_row") or 1

            sr_col_letter = get_column_letter(sr_col)
            swl_col_letter = get_column_letter(swl_col)

            cell_map = sheet_dict.get("cell_data_map", {})
            max_cand_row = max(sheet_dict.get("max_row", 1), start_row + len(scoped_tackles) - 1)

            # Two-Tier Matching:
            # Tier 1: Identifier Match
            # Tier 2: Sequential Slot Match
            available_tackles = list(scoped_tackles)
            claimed_rows = set()
            row_to_tackle: Dict[int, Dict[str, Any]] = {}

            # Priority 1: Match by Serial Number Identifier
            for r in range(start_row, max_cand_row + 1):
                cur_sr_raw = str(cell_map.get(f"{sr_col_letter}{r}", "") or "").strip()
                clean_cur_sr = cur_sr_raw.lower().rstrip(" :.-")
                if clean_cur_sr not in ["", "sr. no", "sr.no", "sr no", "serial no", "serial number", "id. no", "no"]:
                    cand_id, _ = WordAnalyzer.extract_tackle_info(cur_sr_raw)
                    existing_id = cand_id or re.sub(r'^(?:sr|serial|id|sl)\.?\s*no\.?:?\s*', '', cur_sr_raw, flags=re.I).strip()
                    if existing_id:
                        norm_ex_id = self.normalize_text(existing_id)
                        for t in list(available_tackles):
                            t_sr = t.get("sr_no", "")
                            if t_sr and (self.normalize_text(t_sr) == norm_ex_id or t_sr.lower() == existing_id.lower()):
                                row_to_tackle[r] = {
                                    "tackle": t,
                                    "method": "Serial Number Identifier Match",
                                    "confidence": 99.0
                                }
                                claimed_rows.add(r)
                                available_tackles.remove(t)
                                break

            # Priority 2: Sequential Slot Matching for Remaining Tackles
            curr_row = start_row
            for t in available_tackles:
                while curr_row in claimed_rows:
                    curr_row += 1
                row_to_tackle[curr_row] = {
                    "tackle": t,
                    "method": f"Sequential Tackle Match (Record #{t.get('item_index', 1)})",
                    "confidence": 98.0
                }
                claimed_rows.add(curr_row)
                curr_row += 1

            # Generate Proposals for each matched record
            conflicts_in_sheet = 0
            approved_in_sheet = 0

            for r, info in sorted(row_to_tackle.items()):
                t = info["tackle"]
                method = info["method"]
                conf = info["confidence"]

                cell_sr = f"{sr_col_letter}{r}"
                cell_swl = f"{swl_col_letter}{r}"

                cur_sr_val = str(cell_map.get(cell_sr, "") or "").strip()
                cur_swl_val = str(cell_map.get(cell_swl, "") or "").strip()

                sr_val = t.get("sr_no")
                swl_val = t.get("swl")

                # Format values strictly preserving labels and exact string representation
                clean_sr_id = re.sub(r'^(?:sr|serial|id|sl)\.?\s*no\.?[:\s\-]*', '', str(sr_val), flags=re.I).strip() if sr_val else ""
                clean_sr_id = re.sub(r'^[:\-\s.]+', '', clean_sr_id).strip()
                clean_swl_val = re.sub(r'^(?:swl|safe\s*working\s*load|safe\s*load|capacity)\.?:?\s*', '', str(swl_val), flags=re.I).strip() if swl_val else ""
                clean_swl_val = re.sub(r'^[:\-\s.]+', '', clean_swl_val).strip()

                prop_sr = f"Sr. No.: {clean_sr_id}" if clean_sr_id else ""
                prop_swl = f"SWL: {clean_swl_val}" if clean_swl_val else ""

                # Serial Number validation
                clean_sr = cur_sr_val.lower().rstrip(" :.-")
                is_sr_ph = clean_sr in ["", "sr. no", "sr.no", "sr no", "serial no", "serial number", "id. no", "no"]
                is_sr_same = (cur_sr_val.strip().lower() == prop_sr.strip().lower())

                if not sr_val:
                    sr_status = "Needs Review"
                    sr_approved = False
                    sr_warning = "Serial number missing from source document record"
                    conflicts_in_sheet += 1
                elif is_sr_ph or not cur_sr_val:
                    sr_status = "Approved"
                    sr_approved = True
                    sr_warning = None
                elif is_sr_same:
                    sr_status = "Matched"
                    sr_approved = False
                    sr_warning = None
                else:
                    sr_status = "Needs Review"
                    sr_approved = False
                    sr_warning = f"Target cell already contains different serial number: '{cur_sr_val}'"
                    conflicts_in_sheet += 1

                # SWL validation
                clean_swl = cur_swl_val.lower().rstrip(" :.-")
                is_swl_ph = clean_swl in ["", "swl", "safe working load", "safe load", "capacity"]
                is_swl_same = (cur_swl_val.strip().lower() == prop_swl.strip().lower())

                if not swl_val:
                    swl_status = "Needs Review"
                    swl_approved = False
                    swl_warning = "SWL value missing from source document record"
                    conflicts_in_sheet += 1
                elif is_swl_ph or not cur_swl_val:
                    swl_status = "Approved"
                    swl_approved = True
                    swl_warning = None
                elif is_swl_same:
                    swl_status = "Matched"
                    swl_approved = False
                    swl_warning = None
                else:
                    swl_status = "Needs Review"
                    swl_approved = False
                    swl_warning = f"Target cell already contains different SWL value: '{cur_swl_val}'"
                    conflicts_in_sheet += 1

                if sr_approved and swl_approved:
                    approved_in_sheet += 1

                src_loc = f"Table {t.get('table_index', 1)}, Row {t.get('row_index', 1)}"
                if t.get("plant_context"):
                    src_loc += f" ({t.get('plant_context')})"

                proposals.append({
                    "id": f"map_{mapping_id}",
                    "sheet": s_name,
                    "cell": cell_sr,
                    "label": f"Sr. No. (Item {t['item_index']})",
                    "label_cell": None,
                    "current_value": cur_sr_val,
                    "proposed_value": prop_sr,
                    "source_doc": t.get("doc_name", assigned_docs[0]),
                    "source_location": src_loc,
                    "source_key": "Sr. No.",
                    "source_type": "tackle_register",
                    "confidence": conf,
                    "confidence_tier": "high",
                    "method": method,
                    "processing_scope": "SWL Mapping",
                    "status": sr_status,
                    "approved": sr_approved,
                    "is_formula": False,
                    "formula_text": None,
                    "has_conflict": bool(sr_warning),
                    "warning": sr_warning,
                    "alternatives": []
                })
                mapping_id += 1

                proposals.append({
                    "id": f"map_{mapping_id}",
                    "sheet": s_name,
                    "cell": cell_swl,
                    "label": f"SWL (Item {t['item_index']})",
                    "label_cell": None,
                    "current_value": cur_swl_val,
                    "proposed_value": prop_swl,
                    "source_doc": t.get("doc_name", assigned_docs[0]),
                    "source_location": src_loc,
                    "source_key": "SWL",
                    "source_type": "tackle_register",
                    "confidence": conf if swl_val else 50.0,
                    "confidence_tier": "high" if swl_val else "low",
                    "method": method,
                    "processing_scope": "SWL Mapping",
                    "status": swl_status,
                    "approved": swl_approved,
                    "is_formula": False,
                    "formula_text": None,
                    "has_conflict": bool(swl_warning),
                    "warning": swl_warning,
                    "alternatives": []
                })
                mapping_id += 1

            # Attach per-sheet record statistics & detect preformatted row shortage
            preformatted_count = t_layout.get("preformatted_rows", sheet_dict.get("max_row", 1))
            extracted_count = len(scoped_tackles)
            shortage = max(0, extracted_count - preformatted_count)
            row_shortage_detected = (shortage > 0)

            shortage_msg = None
            if row_shortage_detected:
                shortage_msg = (
                    f"Template row shortage: {extracted_count} equipment records extracted from '{assigned_docs[0]}', "
                    f"but worksheet '{s_name}' has only {preformatted_count} preformatted row(s). "
                    f"Shortage of {shortage} row(s) flagged (layout preserved without inserting rows)."
                )

            for match_prop in self.doc_sheet_proposals:
                if match_prop.get("proposed_sheet") == s_name:
                    match_prop["record_stats"] = {
                        "extracted": extracted_count,
                        "matched": len(row_to_tackle),
                        "preformatted_rows": preformatted_count,
                        "shortage": shortage,
                        "row_shortage_detected": row_shortage_detected,
                        "shortage_message": shortage_msg,
                        "unmatched": max(0, extracted_count - len(row_to_tackle)),
                        "conflicts": conflicts_in_sheet,
                        "approved": approved_in_sheet,
                        "written": 0
                    }
                    if row_shortage_detected and not match_prop.get("warning"):
                        match_prop["warning"] = shortage_msg
                        match_prop["has_shortage"] = True

        for f in excel_fields:
            sheet_name = f.get("sheet")
            if sheet_name in swl_processed_sheets:
                continue
            cell_coord = f.get("cell")
            label = f.get("label")
            base_label = f.get("base_label") or label
            current_val = f.get("current_value", "")
            is_formula = f.get("is_formula", False)
            is_tabular = f.get("is_tabular_row", False)
            is_blank = f.get("is_blank", False)
            is_placeholder = f.get("is_placeholder", False)
            row_num_str = f.get("row_number")
            existing_id = f.get("existing_id")

            # ---------------------------------------------------------
            # STRICT BOUNDARY: Enforce Document-to-Worksheet Assignment
            # Only extract and write data from the confirmed document for this sheet!
            # ---------------------------------------------------------
            assigned_docs = self.sheet_to_docs_map.get(sheet_name, [])
            if not assigned_docs:
                unmatched_fields.append({
                    "sheet": sheet_name,
                    "cell": cell_coord,
                    "label": label,
                    "current_value": current_val,
                    "is_formula": is_formula,
                    "reason": "No confirmed Word document assigned to this worksheet"
                })
                continue

            # Gather data strictly scoped to the assigned document(s)
            scoped_entries: List[Dict[str, Any]] = []
            scoped_reports: List[Dict[str, Any]] = []
            scoped_tackles: List[Dict[str, Any]] = []
            for dname in assigned_docs:
                doc_obj = self.docs_by_name.get(dname)
                if doc_obj:
                    scoped_entries.extend(doc_obj.get("entries", []))
                    scoped_reports.extend(doc_obj.get("reports", []))
                    scoped_tackles.extend(doc_obj.get("tackles", []))

            # Determine processing scope for this worksheet
            sheet_scope = self.get_sheet_scope(sheet_name, assigned_docs[0] if assigned_docs else None)

            # SWL Mapping Scope Filter: Populate ONLY Sr. No. and SWL fields!
            if sheet_scope == "SWL Mapping":
                if not (self.is_swl_or_sr_field(base_label) or self.is_swl_or_sr_field(label)):
                    continue

            # ---------------------------------------------------------
            # CASE 1: Tabular Lifting Tackle Register Matching
            # ---------------------------------------------------------
            if is_tabular and row_num_str and scoped_tackles:
                target_tackle = None
                try:
                    row_idx = int(row_num_str)
                    for t in scoped_tackles:
                        if t.get("item_index") == row_idx:
                            target_tackle = t
                            break
                except ValueError:
                    pass

                norm_base = self.normalize_text(base_label)
                val_to_use = None
                method_to_use = "Tackle Register Match"
                src_key = base_label

                if target_tackle:
                    if any(k in norm_base for k in ["sr", "serial"]):
                        sr_val = target_tackle.get("sr_no")
                        if sr_val:
                            val_to_use = f"Sr. No.: {sr_val}"
                            method_to_use = "Lifting Tackle Serial Number"
                            src_key = "Sr. No."
                    elif any(k in norm_base for k in ["swl", "safe", "load"]):
                        swl_val = target_tackle.get("swl")
                        if swl_val:
                            val_to_use = f"SWL: {swl_val}"
                            method_to_use = "Lifting Tackle SWL (Safe Working Load)"
                            src_key = "SWL"

                if target_tackle and val_to_use:
                    clean_cur = current_val.strip().rstrip(": -. ").lower()
                    is_placeholder = clean_cur in ["sr. no", "sr.no", "sr no", "swl", "safe working load", "safe load"]
                    is_current_empty = is_blank or not current_val.strip() or is_placeholder
                    is_same = (current_val.strip().lower() == val_to_use.strip().lower())

                    if is_current_empty:
                        status = "Approved"
                        approved = True
                        warning = None
                    elif is_same:
                        status = "Matched"
                        approved = False
                        warning = None
                    else:
                        status = "Needs Review"
                        approved = False
                        warning = "Cell already contains different value."

                    proposals.append({
                        "id": f"map_{mapping_id}",
                        "sheet": sheet_name,
                        "cell": cell_coord,
                        "label": label,
                        "label_cell": f.get("label_cell"),
                        "current_value": current_val,
                        "proposed_value": val_to_use,
                        "source_doc": target_tackle.get("doc_name", "Word Document"),
                        "source_location": f"Item #{target_tackle.get('item_index')} ({target_tackle.get('plant_context', '')})",
                        "source_key": src_key,
                        "source_type": "tackle_register",
                        "confidence": 99.0,
                        "confidence_tier": "high",
                        "method": method_to_use,
                        "processing_scope": sheet_scope,
                        "status": status,
                        "approved": approved,
                        "is_formula": is_formula,
                        "formula_text": f.get("formula_text"),
                        "has_conflict": False,
                        "warning": warning,
                        "alternatives": []
                    })
                    mapping_id += 1
                    continue
                elif not target_tackle and any(k in norm_base for k in ["sr", "serial", "swl", "safe", "load"]):
                    unmatched_fields.append({
                        "sheet": sheet_name,
                        "cell": cell_coord,
                        "label": label,
                        "current_value": current_val,
                        "is_formula": is_formula
                    })
                    continue

            # ---------------------------------------------------------
            # CASE 2: Multi-Row Tabular Register Matching (Rack Reports)
            # ---------------------------------------------------------
            if is_tabular and row_num_str and scoped_reports:
                target_report = None
                method_suffix = ""

                # Priority 1: Match by existing rack identification in this row
                if existing_id:
                    norm_existing = self.normalize_text(existing_id)
                    for r_cand in scoped_reports:
                        r_id = r_cand.get("id", "")
                        if self.normalize_text(r_id) == norm_existing or existing_id.lower() == r_id.lower():
                            target_report = r_cand
                            method_suffix = " (Matched by Rack ID)"
                            break

                # Priority 2: Match by sequential row index if no existing ID or not found
                if not target_report:
                    try:
                        row_idx = int(row_num_str)
                        if 1 <= row_idx <= len(scoped_reports):
                            target_report = scoped_reports[row_idx - 1]
                            method_suffix = " (Sequential Index)"
                    except ValueError:
                        pass

                if target_report:
                    norm_base = self.normalize_text(base_label)
                    val_to_use = None
                    method_to_use = "Tabular Record Match"

                    if "description" in norm_base:
                        val_to_use = self.build_composite_description(target_report)
                        method_to_use = "Composite Record Card" + method_suffix
                    elif "due date" in norm_base or "expiry" in norm_base:
                        val_to_use = target_report.get("due_date_of_inspection")
                        method_to_use = "Tabular Due Date Match" + method_suffix
                    elif "test date" in norm_base or "inspection date" in norm_base or "date" in norm_base:
                        val_to_use = target_report.get("date_of_inspection")
                        method_to_use = "Tabular Date Match" + method_suffix

                    if val_to_use:
                        should_auto_approve = is_blank or is_placeholder
                        proposals.append({
                            "id": f"map_{mapping_id}",
                            "sheet": sheet_name,
                            "cell": cell_coord,
                            "label": label,
                            "label_cell": f.get("label_cell"),
                            "current_value": current_val,
                            "proposed_value": val_to_use,
                            "source_doc": target_report.get("doc_name") or assigned_docs[0],
                            "source_location": f"Report #{target_report.get('report_index')} ({target_report.get('id')})",
                            "source_key": base_label,
                            "source_type": "tabular_report",
                            "confidence": 99.0 if "Rack ID" in method_suffix else 98.0,
                            "confidence_tier": "high",
                            "method": method_to_use,
                            "processing_scope": sheet_scope,
                            "status": "Approved" if should_auto_approve else "Matched",
                            "approved": should_auto_approve,
                            "is_formula": is_formula,
                            "formula_text": f.get("formula_text"),
                            "has_conflict": False,
                            "warning": None,
                            "alternatives": []
                        })
                        mapping_id += 1
                        continue

            # ---------------------------------------------------------
            # CASE 3: Standard Field Matching (Exact, Normalized, Synonyms, Fuzzy)
            # ---------------------------------------------------------
            candidates = []
            for entry in scoped_entries:
                score, method = self.calculate_match_score(f, entry)
                if score >= 0.65:
                    candidates.append({
                        "entry": entry,
                        "score": score,
                        "method": method
                    })

            candidates.sort(key=lambda c: c["score"], reverse=True)

            if not candidates:
                unmatched_fields.append({
                    "sheet": sheet_name,
                    "cell": cell_coord,
                    "label": label,
                    "current_value": current_val,
                    "is_formula": is_formula
                })
                continue

            best = candidates[0]
            best_entry = best["entry"]
            confidence = best["score"]
            method = best["method"]

            alternatives = []
            for alt in candidates[1:4]:
                alt_e = alt["entry"]
                if alt_e["value"] != best_entry["value"]:
                    alternatives.append({
                        "doc_name": alt_e["doc_name"],
                        "location": alt_e["location"],
                        "key": alt_e["key"],
                        "value": alt_e["value"],
                        "confidence": round(alt["score"] * 100, 1),
                        "method": alt["method"]
                    })

            doc_values: Dict[str, str] = {}
            for c in candidates:
                e = c["entry"]
                dname = e["doc_name"]
                if dname not in doc_values:
                    doc_values[dname] = e["value"]

            has_conflict = False
            unique_vals = set(doc_values.values())
            if len(unique_vals) > 1 and len(doc_values) > 1 and confidence >= 0.80:
                has_conflict = True
                conflicts.append({
                    "sheet": sheet_name,
                    "cell": cell_coord,
                    "label": label,
                    "conflicting_values": [
                        {"doc_name": d, "value": v} for d, v in doc_values.items()
                    ]
                })

            if is_formula:
                status = "Needs Review"
                warning = "Target cell contains an Excel formula. Review before modifying."
            elif has_conflict:
                status = "Needs Review"
                warning = "Multiple Word documents contain conflicting values for this field."
            elif confidence >= 0.85:
                status = "Matched"
                warning = None
            else:
                status = "Needs Review"
                warning = "Confidence is moderate; verify extracted value."

            proposals.append({
                "id": f"map_{mapping_id}",
                "sheet": sheet_name,
                "cell": cell_coord,
                "label": label,
                "label_cell": f.get("label_cell"),
                "current_value": current_val,
                "proposed_value": best_entry["value"],
                "source_doc": best_entry["doc_name"],
                "source_location": best_entry["location"],
                "source_key": best_entry["key"],
                "source_type": best_entry["source_type"],
                "confidence": round(confidence * 100, 1),
                "confidence_tier": "high" if confidence >= 0.85 else ("medium" if confidence >= 0.65 else "low"),
                "method": method,
                "processing_scope": sheet_scope,
                "status": status,
                "approved": False,
                "is_formula": is_formula,
                "formula_text": f.get("formula_text"),
                "has_conflict": has_conflict,
                "warning": warning,
                "alternatives": alternatives
            })
            mapping_id += 1

        for match_prop in self.doc_sheet_proposals:
            if "record_stats" not in match_prop:
                target_sheet = match_prop.get("proposed_sheet")
                target_doc = match_prop.get("doc_name")
                doc_obj = self.docs_by_name.get(target_doc)
                reps = doc_obj.get("reports", []) if doc_obj else []
                ents = doc_obj.get("entries", []) if doc_obj else []
                ext_count = len(reps) if reps else (len(ents) if ents else 1)

                sheet_proposals = [p for p in proposals if p.get("sheet") == target_sheet]
                matched_c = len(sheet_proposals)
                app_c = sum(1 for p in sheet_proposals if p.get("approved"))
                conf_c = sum(1 for p in sheet_proposals if p.get("has_conflict"))

                match_prop["record_stats"] = {
                    "extracted": ext_count,
                    "matched": matched_c,
                    "preformatted_rows": 1,
                    "shortage": 0,
                    "row_shortage_detected": False,
                    "shortage_message": None,
                    "unmatched": 0,
                    "conflicts": conf_c,
                    "approved": app_c,
                    "written": 0
                }

        all_sheets = [s.get("name", "") for s in self.excel_data.get("sheets", [])]
        matched_sheets = {p.get("proposed_sheet") for p in self.doc_sheet_proposals if p.get("proposed_sheet")}
        unmatched_worksheets = [s for s in all_sheets if s and s not in matched_sheets]
        unmatched_documents = [
            {"doc_name": p.get("doc_name"), "warning": p.get("warning") or "No matching worksheet found"}
            for p in self.doc_sheet_proposals if p.get("status") == "Unmatched" or not p.get("proposed_sheet")
        ]
        uncertain_matches = [
            p for p in self.doc_sheet_proposals
            if p.get("status") in ["Ambiguous", "Needs Review"] or p.get("confidence", 0) < 85
        ]

        return {
            "scenario_name": "SWL Mapping",
            "sheet_processing_scopes": {
                (p.get("proposed_sheet") or p.get("doc_name")): "SWL Mapping"
                for p in self.doc_sheet_proposals
            },
            "doc_sheet_proposals": self.doc_sheet_proposals,
            "active_doc_sheet_map": self.active_doc_sheet_map,
            "unmatched_worksheets": unmatched_worksheets,
            "unmatched_documents": unmatched_documents,
            "uncertain_matches": uncertain_matches,
            "proposals": proposals,
            "conflicts": conflicts,
            "unmatched_fields": unmatched_fields,
            "total_proposals": len(proposals),
            "high_confidence_count": sum(1 for p in proposals if p["confidence_tier"] == "high"),
            "needs_review_count": sum(1 for p in proposals if p["status"] == "Needs Review"),
            "conflicts_count": len(conflicts),
            "unmatched_count": len(unmatched_fields)
        }
