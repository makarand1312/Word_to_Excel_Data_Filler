"""
Document-to-Worksheet Matching Engine
Identifies corresponding Excel worksheets for uploaded Word documents using:
1. Filename & worksheet name normalization (extension removal, whitespace trimming, case-insensitivity)
2. Configurable generic prefix removal ('Summary of', 'Report of', etc.)
3. Normalized exact equality matching
4. Partial, token overlap, RapidFuzz similarity, abbreviation expansion, and deep contextual matching
5. Safe ambiguity and duplicate resolution
"""

import os
import re
from typing import Dict, List, Any, Optional, Tuple, Set
from rapidfuzz import fuzz


class DocumentWorksheetMatcher:
    """Intelligently matches Word documents to corresponding Excel worksheets."""

    DEFAULT_GENERIC_PREFIXES = [
        "summary of",
        "summary for",
        "report of",
        "report for",
        "certificate of",
        "certificate for",
        "inspection report for",
        "inspection report of",
        "inspection of"
    ]

    ABBREVIATION_MAP = {
        "lt": "lifting tackles",
        "rt": "rock tools",
        "smc": "smc store",
        "swl": "safe working load",
        "cert": "certificate"
    }

    @staticmethod
    def normalize_name(name: str) -> str:
        """
        Step 1: Normalizes filenames and worksheet names.
        Removes extension, trims whitespace, converts to lowercase,
        treats hyphens/underscores as spaces, collapses multiple spaces.
        """
        if not name:
            return ""
        # Remove Word extension if present
        cleaned = re.sub(r"\.(docx?|xlsx?|xlsm)$", "", name.strip(), flags=re.IGNORECASE)
        # Treat underscores, hyphens, and periods as spaces
        cleaned = re.sub(r"[-_\.]+", " ", cleaned)
        # Collapse multiple spaces and lowercase
        cleaned = re.sub(r"\s+", " ", cleaned).strip().lower()
        return cleaned

    @classmethod
    def strip_generic_prefix(cls, normalized_name: str, custom_prefixes: Optional[List[str]] = None) -> Tuple[str, Optional[str]]:
        """
        Step 2: Removes recognized generic prefixes when appearing at the beginning as a complete phrase.
        """
        prefixes = custom_prefixes or cls.DEFAULT_GENERIC_PREFIXES
        # Sort prefixes by length descending so longer phrases match first
        sorted_prefixes = sorted(prefixes, key=len, reverse=True)

        for p in sorted_prefixes:
            norm_p = p.strip().lower()
            pattern = r"^" + re.escape(norm_p) + r"\s+"
            if re.match(pattern, normalized_name):
                stripped = re.sub(pattern, "", normalized_name).strip()
                if stripped:  # Ensure we do not remove meaningful words leaving an empty string
                    return stripped, p.title()

        return normalized_name, None

    @classmethod
    def extract_document_context_keywords(cls, word_data: Dict[str, Any]) -> Set[str]:
        """Extracts key tokens from Word document title, headings, and tables for contextual matching."""
        keywords: Set[str] = set()

        doc_title = word_data.get("doc_title", "")
        if doc_title:
            keywords.update(re.findall(r"[a-z0-9]+", doc_title.lower()))

        for h in word_data.get("headings", []):
            h_text = h.get("text", "")
            keywords.update(re.findall(r"[a-z0-9]+", h_text.lower()))

        for e in word_data.get("entries", []):
            k = e.get("key", "")
            if k:
                keywords.update(re.findall(r"[a-z0-9]+", k.lower()))

        for r in word_data.get("reports", []):
            app = r.get("application", "")
            if app:
                keywords.update(re.findall(r"[a-z0-9]+", app.lower()))

        for t in word_data.get("tackles", []):
            ctx = t.get("plant_context", "")
            if ctx:
                keywords.update(re.findall(r"[a-z0-9]+", ctx.lower()))

        # Remove common stop words
        stop_words = {"the", "of", "for", "a", "an", "and", "in", "to", "at", "by", "is", "on", "with"}
        return keywords - stop_words

    @classmethod
    def extract_sheet_context_keywords(cls, sheet_dict: Dict[str, Any]) -> Set[str]:
        """Extracts key tokens from worksheet name, detected field labels, and sample cell values."""
        keywords: Set[str] = set()
        s_name = sheet_dict.get("name", "")
        keywords.update(re.findall(r"[a-z0-9]+", s_name.lower()))

        for f in sheet_dict.get("fields", []):
            lbl = f.get("label", "")
            if lbl:
                keywords.update(re.findall(r"[a-z0-9]+", lbl.lower()))
            c_val = f.get("current_value", "")
            if c_val and len(c_val) < 200:
                keywords.update(re.findall(r"[a-z0-9]+", c_val.lower()))
            tmpl = f.get("sample_template", "")
            if tmpl and len(tmpl) < 200:
                keywords.update(re.findall(r"[a-z0-9]+", tmpl.lower()))

        stop_words = {"the", "of", "for", "a", "an", "and", "in", "to", "at", "by", "is", "on", "with", "col", "item"}
        return keywords - stop_words

    @classmethod
    def match_documents(
        cls,
        word_analyses: List[Dict[str, Any]],
        excel_analysis: Dict[str, Any],
        custom_prefixes: Optional[List[str]] = None
    ) -> List[Dict[str, Any]]:
        """
        Executes 5-step intelligent document-to-worksheet matching pipeline.
        Returns a structured list of document-to-worksheet matching proposals.
        """
        excel_sheets = excel_analysis.get("sheets", [])
        sheet_names = [s.get("name", "") for s in excel_sheets]
        sheet_map = {s.get("name", ""): s for s in excel_sheets}

        results: List[Dict[str, Any]] = []

        # Track assignments to detect potential duplicates
        sheet_assigned_docs: Dict[str, List[str]] = {s: [] for s in sheet_names}

        for doc_data in word_analyses:
            raw_filename = doc_data.get("file_name", "")
            doc_context_tokens = cls.extract_document_context_keywords(doc_data)

            # Step 1: Normalize filename
            norm_doc = cls.normalize_name(raw_filename)

            # Step 2: Strip recognized generic prefix
            stripped_doc, prefix_removed = cls.strip_generic_prefix(norm_doc, custom_prefixes)

            # Extract normalized document subject (from title/header, e.g. "APOLLO LINE FLT QSK 78")
            raw_subject = doc_data.get("doc_subject", "")
            norm_subject = cls.normalize_name(raw_subject) if raw_subject else ""
            norm_subject_words = [w for w in norm_subject.split() if w not in {"summary", "of", "lt", "sheet"}]
            core_subject = " ".join(norm_subject_words)

            # Evaluate each candidate worksheet
            candidates: List[Dict[str, Any]] = []

            for sheet_name in sheet_names:
                sheet_info = sheet_map[sheet_name]
                norm_sheet = cls.normalize_name(sheet_name)
                norm_sheet_words = [w for w in norm_sheet.split() if w not in {"summary", "of", "lt", "sheet"}]
                core_sheet = " ".join(norm_sheet_words)
                sheet_context_tokens = cls.extract_sheet_context_keywords(sheet_info)

                # --- Step 3: Normalized Exact Name Matching ---
                if stripped_doc == norm_sheet:
                    method = "Normalized Name Match (Prefix Stripped)" if prefix_removed else "Normalized Exact Match"
                    evidence = f"Normalized filename '{stripped_doc}' exactly matches worksheet '{norm_sheet}'"
                    if prefix_removed:
                        evidence += f" after stripping prefix '{prefix_removed}'."
                    candidates.append({
                        "sheet_name": sheet_name,
                        "score": 0.99,
                        "confidence": 99.0,
                        "method": method,
                        "evidence": evidence,
                        "is_deterministic": True
                    })
                    continue

                if norm_doc == norm_sheet:
                    candidates.append({
                        "sheet_name": sheet_name,
                        "score": 0.98,
                        "confidence": 98.0,
                        "method": "Normalized Exact Match",
                        "evidence": f"Normalized filename '{norm_doc}' matches worksheet '{norm_sheet}'.",
                        "is_deterministic": True
                    })
                    continue

                # --- Step 3b: Exact Document Subject Heading Match ---
                if norm_subject and (norm_subject == norm_sheet or (core_subject and core_subject == core_sheet)):
                    candidates.append({
                        "sheet_name": sheet_name,
                        "score": 0.99,
                        "confidence": 99.0,
                        "method": "Exact Document Subject Match",
                        "evidence": f"Document heading subject '{raw_subject}' exactly matches worksheet '{sheet_name}'.",
                        "is_deterministic": True
                    })
                    continue

                # --- Step 4: Partial, Token Overlap, Fuzzy & Contextual Matching ---
                # Token overlap between stripped doc name and normalized sheet name
                doc_words = set(stripped_doc.split())
                sheet_words = set(norm_sheet.split())

                token_overlap = len(doc_words & sheet_words)
                total_unique_words = len(doc_words | sheet_words)
                jaccard = (token_overlap / total_unique_words) if total_unique_words > 0 else 0.0

                fuzz_ratio = fuzz.ratio(stripped_doc, norm_sheet) / 100.0
                fuzz_token_sort = fuzz.token_sort_ratio(stripped_doc, norm_sheet) / 100.0
                fuzz_token_set = fuzz.token_set_ratio(stripped_doc, norm_sheet) / 100.0
                best_fuzz = max(fuzz_ratio, fuzz_token_sort, fuzz_token_set)

                # Contextual overlap between document contents/headings and worksheet keywords
                context_overlap = len(doc_context_tokens & sheet_context_tokens)
                context_score = min(1.0, context_overlap / 3.0) if context_overlap > 0 else 0.0

                # Check abbreviation/acronym alignment
                abbrev_boost = 0.0
                for abbr, expanded in cls.ABBREVIATION_MAP.items():
                    if (abbr in doc_words and any(w in sheet_words for w in expanded.split())) or \
                       (abbr in sheet_words and any(w in doc_words for w in expanded.split())):
                        abbrev_boost += 0.15

                # Step 4: Partial and approximate matches
                # 4a. Check if non-generic words in sheet name appear in document title/headings/context
                sheet_specific_words = {w for w in sheet_words if w not in {"summary", "sheet", "of", "lt", "table", "data"}}
                matched_specific_words = doc_context_tokens & sheet_specific_words if sheet_specific_words else set()

                has_name_overlap = bool(doc_words & sheet_words)
                
                if sheet_specific_words and len(matched_specific_words) >= min(2, len(sheet_specific_words)):
                    # Document headings/content match the specific subject in sheet name
                    coverage = len(matched_specific_words) / len(sheet_specific_words)
                    combined_score = min(0.96, 0.88 + (0.08 * coverage))
                    method = "Contextual Subject Alignment"
                    evidence = f"Document content/headings match subject keywords {list(matched_specific_words)} of worksheet name."
                elif has_name_overlap and (doc_words.issubset(sheet_words) or sheet_words.issubset(doc_words)):
                    combined_score = 0.92 + (0.05 * jaccard)
                    method = "Token Subset Match"
                    evidence = f"Tokens {list(doc_words & sheet_words)} completely overlap between filename and worksheet."
                elif best_fuzz >= 0.85:
                    combined_score = min(0.96, (best_fuzz * 0.70) + (context_score * 0.20) + abbrev_boost)
                    method = "Fuzzy String Similarity"
                    evidence = f"High string similarity ({int(best_fuzz*100)}%) with sheet name."
                elif has_name_overlap:
                    # Shared words in the actual filename and sheet name
                    combined_score = 0.82 + (0.10 * jaccard) + (0.05 * context_score)
                    method = "Filename & Sheet Name Token Match"
                    evidence = f"Shared keywords {list(doc_words & sheet_words)} between filename and worksheet name."
                elif context_overlap >= 3:
                    combined_score = 0.58 + (0.05 * min(3, context_overlap))
                    method = "Secondary Field Content Match"
                    evidence = f"Document content shares field terms {list(doc_context_tokens & sheet_context_tokens)[:3]} with worksheet."
                elif len(excel_sheets) == 1 and len(word_analyses) == 1:
                    combined_score = 0.98
                    method = "Single-Worksheet Dedicated Match"
                    evidence = f"Single worksheet '{sheet_name}' directly matches uploaded document '{raw_filename}'."
                else:
                    combined_score = max(best_fuzz * 0.4, context_score * 0.3)
                    method = "Weak Match"
                    evidence = "Minimal name or contextual correlation."

                combined_score = min(0.96, round(combined_score, 3))
                if combined_score >= 0.45:
                    candidates.append({
                        "sheet_name": sheet_name,
                        "score": combined_score,
                        "confidence": round(combined_score * 100, 1),
                        "method": method,
                        "evidence": evidence,
                        "is_deterministic": False
                    })

            # Sort candidate sheets by score descending
            candidates.sort(key=lambda c: c["score"], reverse=True)

            # --- Step 5: Resolve Ambiguity Safely ---
            proposed_sheet: Optional[str] = None
            status = "Unmatched"
            approved = False
            warning = None
            method_used = "None"
            evidence_used = "No plausible worksheet found."
            confidence_val = 0.0
            alternatives: List[Dict[str, Any]] = []

            if not candidates or candidates[0]["score"] < 0.60:
                status = "Unmatched"
                warning = f"No corresponding worksheet found for '{raw_filename}'."
            else:
                top = candidates[0]
                alternatives = candidates[1:4]

                # Check ambiguity: second candidate is close to top candidate
                is_ambiguous = False
                if len(candidates) > 1 and candidates[1]["score"] >= 0.60:
                    diff = top["score"] - candidates[1]["score"]
                    if diff < 0.15 and not top.get("is_deterministic", False):
                        is_ambiguous = True

                if is_ambiguous:
                    proposed_sheet = top["sheet_name"]
                    status = "Ambiguous"
                    approved = False
                    confidence_val = top["confidence"]
                    method_used = top["method"]
                    evidence_used = top["evidence"]
                    warning = f"Multiple plausible worksheets ({top['sheet_name']}, {candidates[1]['sheet_name']}). Manual confirmation required."
                else:
                    proposed_sheet = top["sheet_name"]
                    confidence_val = top["confidence"]
                    method_used = top["method"]
                    evidence_used = top["evidence"]
                    if top.get("is_deterministic", False) or top["score"] >= 0.85:
                        status = "Confirmed"
                        approved = True
                        warning = None
                    else:
                        status = "Needs Review"
                        approved = False
                        warning = "Moderate confidence; please review proposed worksheet assignment."

            if proposed_sheet:
                sheet_assigned_docs[proposed_sheet].append(raw_filename)

            results.append({
                "doc_name": raw_filename,
                "proposed_sheet": proposed_sheet,
                "confidence": confidence_val,
                "confidence_tier": "high" if confidence_val >= 85 else ("medium" if confidence_val >= 60 else "low"),
                "method": method_used,
                "evidence": evidence_used,
                "status": status,
                "approved": approved,
                "warning": warning,
                "alternatives": alternatives,
                "available_sheets": sheet_names
            })

        # Post-check: Flag duplicate assignments where multiple Word docs mapped to the same worksheet
        for sheet_name, docs in sheet_assigned_docs.items():
            if len(docs) > 1:
                for res in results:
                    if res.get("proposed_sheet") == sheet_name:
                        res["has_duplicate"] = True
                        res["status"] = "Needs Review"
                        res["approved"] = False
                        other_docs = [d for d in docs if d != res["doc_name"]]
                        res["warning"] = f"Multiple documents ({', '.join(docs)}) map to worksheet '{sheet_name}'. Confirmation required."

        return results
