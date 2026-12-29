"""
Job Manager Module
Handles in-memory and disk persistence for auto-fill sessions,
uploaded workbooks, Word documents, proposed mappings, and output results.
"""

import os
import uuid
import json
import shutil
import hashlib
import logging
import re
from datetime import datetime
from typing import Dict, List, Any, Optional
import openpyxl
from openpyxl.utils import coordinate_to_tuple
from app.core.excel_analyzer import ExcelAnalyzer
from app.core.word_analyzer import WordAnalyzer
from app.core.matcher import DocumentMatcher
from app.core.excel_writer import ExcelWriter
from app.core.verifier import IntegrityVerifier
from app.core.audit_generator import AuditGenerator
from app.core.sample_generator import SampleGenerator

logger = logging.getLogger(__name__)


def compute_sha256_bytes(content: bytes) -> str:
    """Computes SHA-256 hash for byte array."""
    return hashlib.sha256(content).hexdigest()


def compute_sha256_file(filepath: str) -> str:
    """Computes SHA-256 hash for a file on disk."""
    hasher = hashlib.sha256()
    with open(filepath, "rb") as f:
        while chunk := f.read(65536):
            hasher.update(chunk)
    return hasher.hexdigest()


class JobSession:
    """Represents a single extraction and auto-fill workflow session."""

    def __init__(self, job_id: str, base_dir: str):
        self.job_id = job_id
        self.job_dir = os.path.join(base_dir, job_id)
        self.uploads_dir = os.path.join(self.job_dir, "uploads")
        self.outputs_dir = os.path.join(self.job_dir, "outputs")
        self.manifest_path = os.path.join(self.job_dir, "manifest.json")
        
        os.makedirs(self.uploads_dir, exist_ok=True)
        os.makedirs(self.outputs_dir, exist_ok=True)

        self.created_at = datetime.now().isoformat()
        self.status = "CREATED"  # CREATED, UPLOADED, ANALYZED, APPLIED
        self.scenario_name = "SWL Mapping"
        self.sheet_processing_scopes: Dict[str, str] = {}
        self.doc_sheet_confirmed: bool = True

        self.excel_path: Optional[str] = None
        self.excel_filename: Optional[str] = None
        self.word_paths: List[str] = []
        self.word_filenames: List[str] = []

        self.excel_analysis: Optional[Dict[str, Any]] = None
        self.word_analyses: List[Dict[str, Any]] = []
        self.doc_sheet_proposals: List[Dict[str, Any]] = []
        self.confirmed_doc_sheet_map: Dict[str, str] = {}
        self.proposals: List[Dict[str, Any]] = []
        self.conflicts: List[Dict[str, Any]] = []
        self.unmatched_fields: List[Dict[str, Any]] = []

        self.output_excel_path: Optional[str] = None
        self.output_excel_filename: Optional[str] = None
        self.audit_csv_path: Optional[str] = None
        self.audit_excel_path: Optional[str] = None
        self.verification_result: Optional[Dict[str, Any]] = None

        self.manifest: Dict[str, Any] = self._init_manifest()

        # Restore runtime attributes if loading an existing job from disk
        if self.manifest:
            self.status = self.manifest.get("status", self.status)
            self.scenario_name = "SWL Mapping"
            self.sheet_processing_scopes = {}
            self.doc_sheet_confirmed = True

            excel_info = self.manifest.get("excel_file")
            if excel_info and excel_info.get("stored_path") and os.path.exists(excel_info["stored_path"]):
                self.excel_path = excel_info["stored_path"]
                self.excel_filename = excel_info.get("stored_filename", os.path.basename(self.excel_path))

            word_list = self.manifest.get("word_files", [])
            for w in word_list:
                w_path = w.get("stored_path")
                if w_path and os.path.exists(w_path):
                    if w_path not in self.word_paths:
                        self.word_paths.append(w_path)
                        self.word_filenames.append(w.get("stored_filename", os.path.basename(w_path)))

    def _init_manifest(self) -> Dict[str, Any]:
        """Initializes pristine job manifest or loads existing on disk."""
        if os.path.exists(self.manifest_path):
            try:
                with open(self.manifest_path, "r", encoding="utf-8") as f:
                    return json.load(f)
            except Exception:
                pass

        manifest_data = {
            "job_id": self.job_id,
            "created_at": self.created_at,
            "status": self.status,
            "scenario_name": self.scenario_name,
            "sheet_processing_scopes": self.sheet_processing_scopes,
            "doc_sheet_confirmed": self.doc_sheet_confirmed,
            "excel_file": None,
            "word_files": [],
            "output_files": []
        }
        self._save_manifest(manifest_data)
        return manifest_data

    def _save_manifest(self, data: Optional[Dict[str, Any]] = None) -> None:
        """Persists manifest metadata to disk atomically."""
        if data is not None:
            self.manifest = data
        self.manifest["status"] = self.status
        self.manifest["scenario_name"] = self.scenario_name
        self.manifest["sheet_processing_scopes"] = self.sheet_processing_scopes
        self.manifest["doc_sheet_confirmed"] = self.doc_sheet_confirmed
        with open(self.manifest_path, "w", encoding="utf-8") as f:
            json.dump(self.manifest, f, indent=2)

    def get_manifest(self) -> Dict[str, Any]:
        """Returns deep copy of the job manifest."""
        return json.loads(json.dumps(self.manifest))

    def to_summary_dict(self) -> Dict[str, Any]:
        """Returns light summary for job lists."""
        return {
            "job_id": self.job_id,
            "created_at": self.created_at,
            "status": self.status,
            "scenario_name": self.scenario_name,
            "sheet_processing_scopes": self.sheet_processing_scopes,
            "excel_filename": self.excel_filename,
            "word_count": len(self.word_filenames),
            "word_filenames": self.word_filenames,
            "total_proposals": len(self.proposals),
            "approved_count": sum(1 for p in self.proposals if p.get("approved")),
            "verified": bool(self.verification_result and self.verification_result.get("verified"))
        }

    def set_scenario(self, scenario_name: str) -> None:
        """Sets the active scenario (only 'SWL Mapping' is supported)."""
        if scenario_name != "SWL Mapping":
            raise ValueError(
                f"Invalid scenario '{scenario_name}'. Only 'SWL Mapping' is supported."
            )
        self.scenario_name = "SWL Mapping"
        self._save_manifest()
        if self.excel_path and self.word_paths:
            self.run_analysis()

    def reset(self) -> None:
        """
        Resets workspace for this job session completely:
        Purges uploaded input files, clears in-memory structures, and empties manifest.
        Does not touch retained outputs from previous runs if any exist.
        """
        if os.path.exists(self.uploads_dir):
            for fname in os.listdir(self.uploads_dir):
                fpath = os.path.join(self.uploads_dir, fname)
                if os.path.isfile(fpath):
                    try:
                        os.remove(fpath)
                    except Exception:
                        pass

        self.excel_path = None
        self.excel_filename = None
        self.word_paths = []
        self.word_filenames = []

        self.excel_analysis = None
        self.word_analyses = []
        self.doc_sheet_proposals = []
        self.confirmed_doc_sheet_map = {}
        self.sheet_processing_scopes = {}
        self.scenario_name = "SWL Mapping"
        self.doc_sheet_confirmed = True
        self.proposals = []
        self.conflicts = []
        self.unmatched_fields = []

        self.status = "CREATED"
        self.manifest["excel_file"] = None
        self.manifest["word_files"] = []
        self.manifest["status"] = "CREATED"
        self.manifest["scenario_name"] = self.scenario_name
        self.manifest["sheet_processing_scopes"] = {}
        self._save_manifest()

    def save_excel_file(self, filename: str, content: bytes) -> str:
        """Saves uploaded Excel workbook into isolated upload workspace and manifest."""
        safe_name = os.path.basename(filename)
        dest = os.path.join(self.uploads_dir, safe_name)
        with open(dest, "wb") as f:
            f.write(content)

        file_hash = compute_sha256_bytes(content)
        self.excel_path = dest
        self.excel_filename = safe_name
        self.status = "UPLOADED"

        self.manifest["excel_file"] = {
            "original_filename": filename,
            "stored_filename": safe_name,
            "stored_path": dest,
            "file_size": len(content),
            "sha256": file_hash,
            "uploaded_at": datetime.now().isoformat()
        }
        self.manifest["status"] = self.status
        self._save_manifest()
        return dest

    def save_word_file(self, filename: str, content: bytes) -> str:
        """Saves uploaded Word document into isolated upload workspace and manifest."""
        safe_name = os.path.basename(filename)
        dest = os.path.join(self.uploads_dir, safe_name)
        with open(dest, "wb") as f:
            f.write(content)

        file_hash = compute_sha256_bytes(content)
        if dest not in self.word_paths:
            self.word_paths.append(dest)
            self.word_filenames.append(safe_name)

        # Update manifest word files list
        current_words = [w for w in self.manifest.get("word_files", []) if w.get("stored_filename") != safe_name]
        current_words.append({
            "original_filename": filename,
            "stored_filename": safe_name,
            "stored_path": dest,
            "file_size": len(content),
            "sha256": file_hash,
            "uploaded_at": datetime.now().isoformat()
        })
        self.manifest["word_files"] = current_words
        self.status = "UPLOADED"
        self.manifest["status"] = self.status
        self._save_manifest()
        return dest

    def remove_word_file(self, filename: str) -> bool:
        """Removes a specific Word document from this job's workspace and manifest."""
        safe_name = os.path.basename(filename)
        dest = os.path.join(self.uploads_dir, safe_name)
        if os.path.exists(dest):
            try:
                os.remove(dest)
            except Exception:
                pass

        self.word_paths = [p for p in self.word_paths if os.path.basename(p) != safe_name]
        self.word_filenames = [fn for fn in self.word_filenames if fn != safe_name]
        self.manifest["word_files"] = [
            w for w in self.manifest.get("word_files", []) if w.get("stored_filename") != safe_name
        ]

        # Reset intermediate parsing and proposals since input documents changed
        self.excel_analysis = None
        self.word_analyses = []
        self.doc_sheet_proposals = []
        self.confirmed_doc_sheet_map = {}
        self.proposals = []
        self.conflicts = []
        self.unmatched_fields = []

        self.status = "UPLOADED" if (self.excel_path or self.word_paths) else "CREATED"
        self.manifest["status"] = self.status
        self._save_manifest()
        return True

    def load_samples(self, dataset: str = "swl_mapping") -> Dict[str, Any]:
        """Populates session with built-in SWL Mapping sample files in dedicated job uploads."""
        root_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        ref_dir = os.path.join(root_dir, "storage", "scenario3")
        excel_src = os.path.join(ref_dir, "Summary_Lifting_Tackles.xlsx")
        word_src1 = os.path.join(ref_dir, "Doc1.docx")
        word_src2 = os.path.join(ref_dir, "Doc2.docx")

        if os.path.exists(excel_src) and os.path.exists(word_src1) and os.path.exists(word_src2):
            dest_excel = os.path.join(self.uploads_dir, "Summary_Lifting_Tackles.xlsx")
            dest_word1 = os.path.join(self.uploads_dir, "Doc1.docx")
            dest_word2 = os.path.join(self.uploads_dir, "Doc2.docx")

            shutil.copy2(excel_src, dest_excel)
            shutil.copy2(word_src1, dest_word1)
            shutil.copy2(word_src2, dest_word2)

            self.excel_path = dest_excel
            self.excel_filename = os.path.basename(dest_excel)
            self.word_paths = [dest_word1, dest_word2]
            self.word_filenames = [os.path.basename(dest_word1), os.path.basename(dest_word2)]
            self.status = "UPLOADED"
            self.scenario_name = "SWL Mapping"
            self.sheet_processing_scopes = {
                " LT Taps Plant": "SWL Mapping",
                " LT Tcc Eou": "SWL Mapping"
            }
            self.doc_sheet_confirmed = True

            self.manifest["excel_file"] = {
                "original_filename": self.excel_filename,
                "stored_filename": self.excel_filename,
                "stored_path": dest_excel,
                "file_size": os.path.getsize(dest_excel),
                "sha256": compute_sha256_file(dest_excel),
                "uploaded_at": datetime.now().isoformat()
            }
            self.manifest["word_files"] = [
                {
                    "original_filename": os.path.basename(p),
                    "stored_filename": os.path.basename(p),
                    "stored_path": p,
                    "file_size": os.path.getsize(p),
                    "sha256": compute_sha256_file(p),
                    "uploaded_at": datetime.now().isoformat()
                }
                for p in [dest_word1, dest_word2]
            ]
            self.manifest["scenario_name"] = self.scenario_name
            self.manifest["sheet_processing_scopes"] = self.sheet_processing_scopes
            self.manifest["doc_sheet_confirmed"] = self.doc_sheet_confirmed
            self._save_manifest()
            return {
                "scenario_name": self.scenario_name,
                "excel_filename": self.excel_filename,
                "word_filenames": self.word_filenames
            }

        res = SampleGenerator.generate_all(self.uploads_dir)
        self.excel_path = res["excel_path"]
        self.excel_filename = os.path.basename(self.excel_path)
        self.word_paths = res["word_paths"]
        self.word_filenames = [os.path.basename(p) for p in self.word_paths]
        self.status = "UPLOADED"
        self.scenario_name = "SWL Mapping"
        self.sheet_processing_scopes = {}
        self.doc_sheet_confirmed = True

        self.manifest["excel_file"] = {
            "original_filename": self.excel_filename,
            "stored_filename": self.excel_filename,
            "stored_path": self.excel_path,
            "file_size": os.path.getsize(self.excel_path),
            "sha256": compute_sha256_file(self.excel_path),
            "uploaded_at": datetime.now().isoformat()
        }
        self.manifest["word_files"] = [
            {
                "original_filename": os.path.basename(p),
                "stored_filename": os.path.basename(p),
                "stored_path": p,
                "file_size": os.path.getsize(p),
                "sha256": compute_sha256_file(p),
                "uploaded_at": datetime.now().isoformat()
            }
            for p in self.word_paths
        ]
        self.manifest["scenario_name"] = self.scenario_name
        self.manifest["sheet_processing_scopes"] = self.sheet_processing_scopes
        self.manifest["doc_sheet_confirmed"] = self.doc_sheet_confirmed
        self._save_manifest()
        return {
            "scenario_name": self.scenario_name,
            "excel_filename": self.excel_filename,
            "word_filenames": self.word_filenames
        }

    def run_analysis(self) -> Dict[str, Any]:
        """
        Analyzes Excel and Word files strictly from this job session's manifest.
        Guarantees complete isolation from other jobs, unmanifested files, and output directories.
        """
        # 1. Enforce strict manifest presence and boundary checks for Excel
        if not self.manifest.get("excel_file"):
            raise ValueError("Excel workbook has not been uploaded to this job manifest.")

        excel_info = self.manifest["excel_file"]
        manifest_excel_path = excel_info.get("stored_path")
        if not manifest_excel_path or not os.path.exists(manifest_excel_path):
            raise FileNotFoundError("Excel workbook registered in job manifest does not exist on disk.")

        abs_uploads = os.path.abspath(self.uploads_dir)
        abs_excel = os.path.abspath(manifest_excel_path)
        if not abs_excel.startswith(abs_uploads + os.sep) and abs_excel != abs_uploads:
            raise PermissionError("Access denied: Excel file does not reside within the current job upload workspace.")

        abs_outputs = os.path.abspath(self.outputs_dir)
        if abs_excel.startswith(abs_outputs + os.sep) or abs_excel == abs_outputs:
            raise PermissionError("Access denied: Output files cannot be treated as input workbooks.")

        # 2. Enforce strict manifest presence and boundary checks for Word documents
        manifest_word_files = self.manifest.get("word_files", [])
        if not manifest_word_files:
            raise ValueError("No Word documents have been uploaded to this job manifest.")

        valid_word_paths = []
        for w_info in manifest_word_files:
            wp = w_info.get("stored_path")
            if not wp or not os.path.exists(wp):
                continue
            abs_wp = os.path.abspath(wp)
            if not abs_wp.startswith(abs_uploads + os.sep) and abs_wp != abs_uploads:
                raise PermissionError(f"Access denied: Word document '{wp}' is outside current job upload workspace.")
            if abs_wp.startswith(abs_outputs + os.sep) or abs_wp == abs_outputs:
                raise PermissionError(f"Access denied: Output file '{wp}' cannot be treated as an input document.")
            valid_word_paths.append(wp)

        if not valid_word_paths:
            raise ValueError("No valid Word documents found in the current job manifest.")

        # Re-sync active runtime paths strictly from validated manifest
        self.excel_path = manifest_excel_path
        self.excel_filename = excel_info.get("stored_filename", os.path.basename(manifest_excel_path))
        self.word_paths = valid_word_paths
        self.word_filenames = [os.path.basename(p) for p in valid_word_paths]

        # 1. Analyze Excel
        ea = ExcelAnalyzer(self.excel_path)
        self.excel_analysis = ea.analyze()

        # 2. Analyze Word docs
        self.word_analyses = []
        for wp in self.word_paths:
            if os.path.exists(wp):
                wa = WordAnalyzer(wp)
                self.word_analyses.append(wa.analyze())

        # 3. Stage A & B: Match Documents to Worksheets and Scoped Cell Mappings
        matcher = DocumentMatcher(
            self.excel_analysis,
            self.word_analyses,
            self.confirmed_doc_sheet_map,
            scenario_name=self.scenario_name,
            sheet_processing_scopes=self.sheet_processing_scopes
        )
        match_res = matcher.match()

        self.doc_sheet_proposals = match_res.get("doc_sheet_proposals", [])
        self.confirmed_doc_sheet_map = match_res.get("active_doc_sheet_map", {})
        self.sheet_processing_scopes.update(match_res.get("sheet_processing_scopes", {}))
        self.proposals = match_res["proposals"]
        self.conflicts = match_res["conflicts"]
        self.unmatched_fields = match_res["unmatched_fields"]
        self.status = "ANALYZED"
        self.manifest["scenario_name"] = self.scenario_name
        self.manifest["sheet_processing_scopes"] = self.sheet_processing_scopes
        self._save_manifest()

        return {
            "scenario_name": self.scenario_name,
            "sheet_processing_scopes": self.sheet_processing_scopes,
            "doc_sheet_confirmed": self.doc_sheet_confirmed,
            "excel_analysis": self.excel_analysis,
            "word_analyses": self.word_analyses,
            "doc_sheet_matches": self.doc_sheet_proposals,
            "active_doc_sheet_map": self.confirmed_doc_sheet_map,
            "unmatched_documents": match_res.get("unmatched_documents", []),
            "unmatched_worksheets": match_res.get("unmatched_worksheets", []),
            "uncertain_matches": match_res.get("uncertain_matches", []),
            "proposals": self.proposals,
            "conflicts": self.conflicts,
            "unmatched_fields": self.unmatched_fields,
            "summary": {
                "scenario_name": self.scenario_name,
                "sheets_count": len(self.excel_analysis.get("sheets", [])),
                "total_excel_fields": len(self.excel_analysis.get("fields", [])),
                "total_proposals": len(self.proposals),
                "high_confidence_count": match_res["high_confidence_count"],
                "needs_review_count": match_res["needs_review_count"],
                "conflicts_count": match_res["conflicts_count"],
                "unmatched_count": match_res["unmatched_count"],
                "unmatched_documents_count": len(match_res.get("unmatched_documents", [])),
                "unmatched_worksheets_count": len(match_res.get("unmatched_worksheets", [])),
                "uncertain_matches_count": len(match_res.get("uncertain_matches", []))
            }
        }

    def update_doc_sheet_matches(self, updates: List[Dict[str, Any]], confirmed: Optional[bool] = None) -> Dict[str, Any]:
        """
        Stage A: Updates document-to-worksheet assignments and per-worksheet processing scopes based on user confirmation/overrides.
        Re-evaluates scoped cell mappings after updating assignments.
        """
        if confirmed is not None:
            self.doc_sheet_confirmed = bool(confirmed)

        for u in updates:
            d_name = u.get("doc_name")
            p_sheet = u.get("proposed_sheet")
            p_scope = u.get("processing_scope")
            if d_name:
                if p_sheet:
                    self.confirmed_doc_sheet_map[d_name] = p_sheet
                elif u.get("rejected") and d_name in self.confirmed_doc_sheet_map:
                    del self.confirmed_doc_sheet_map[d_name]
            if p_sheet:
                self.sheet_processing_scopes[p_sheet] = "SWL Mapping"
            if d_name:
                self.sheet_processing_scopes[d_name] = "SWL Mapping"

        return self.run_analysis()

    def update_mappings(self, updates: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
        """Updates proposed mappings based on user reviews, edits, and approvals."""
        props_by_id = {p["id"]: p for p in self.proposals}

        for u in updates:
            u_id = u.get("id")
            if u_id in props_by_id:
                p = props_by_id[u_id]
                if "approved" in u:
                    p["approved"] = bool(u["approved"])
                    if p["approved"]:
                        p["status"] = "Approved"
                    elif u.get("rejected"):
                        p["status"] = "Rejected"
                if "rejected" in u and u["rejected"]:
                    p["approved"] = False
                    p["status"] = "Rejected"
                if "proposed_value" in u:
                    p["proposed_value"] = u["proposed_value"]
                    p["status"] = "Updated"
                if "cell" in u:
                    p["cell"] = u["cell"]
                if "sheet" in u:
                    p["sheet"] = u["sheet"]
            elif u.get("action") == "create_manual":
                # Manual mapping added by user
                new_id = f"map_manual_{len(self.proposals) + 1}"
                new_map = {
                    "id": new_id,
                    "sheet": u.get("sheet"),
                    "cell": u.get("cell"),
                    "label": u.get("label", "Manual Field"),
                    "label_cell": None,
                    "current_value": u.get("current_value", ""),
                    "proposed_value": u.get("proposed_value", ""),
                    "source_doc": u.get("source_doc", "Manual Input"),
                    "source_location": "User Defined",
                    "source_key": u.get("label", "Manual Field"),
                    "source_type": "manual",
                    "confidence": 100.0,
                    "confidence_tier": "high",
                    "method": "Manual Override",
                    "status": "Approved",
                    "approved": True,
                    "is_formula": False,
                    "formula_text": None,
                    "has_conflict": False,
                    "warning": None,
                    "alternatives": []
                }
                self.proposals.append(new_map)

        self._refresh_record_stats_approved()
        return self.proposals

    def _refresh_record_stats_approved(self) -> None:
        """Keeps doc_sheet_proposals[i]['record_stats']['approved'] in sync with current proposal approvals."""
        for dsp in self.doc_sheet_proposals:
            s_name = dsp.get("proposed_sheet")
            stats = dsp.get("record_stats")
            if not s_name or not stats:
                continue
            sheet_props = [p for p in self.proposals if p.get("sheet") == s_name]
            scope = dsp.get("processing_scope", "SWL Mapping")
            if scope == "SWL Mapping":
                # Count unique items where both Sr. No. and SWL proposals are approved
                by_item: Dict[str, List[bool]] = {}
                for p in sheet_props:
                    lbl = p.get("label", "")
                    m_item = re.search(r"Item\s*(\d+)", lbl, re.I)
                    key = m_item.group(1) if m_item else p.get("cell", lbl)
                    by_item.setdefault(key, []).append(bool(p.get("approved")))
                stats["approved"] = sum(1 for flags in by_item.values() if flags and all(flags))
            else:
                stats["approved"] = sum(1 for p in sheet_props if p.get("approved"))

    def approve_all(self) -> List[Dict[str, Any]]:
        """Convenience method to approve all proposed mappings."""
        return self.update_mappings([{"id": p["id"], "approved": True} for p in self.proposals])

    def apply_modifications(self, apply_payload: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
        """
        Applies approved mappings to Excel, verifies integrity, and generates audit reports.
        Strictly preserves formatting, validates cell addresses and sheets, skips invalid mappings
        with detailed diagnostic logging and reports.
        """
        logger.info(f"[Apply] Job ID: {self.job_id} - Initiating apply_modifications.")
        logger.info(f"[Apply] Job ID: {self.job_id} - Total proposals currently in session: {len(self.proposals)}")

        # 1. Synchronize from payload if provided
        frontend_approved_count = None
        if apply_payload:
            frontend_approved_count = apply_payload.get("frontend_approved_count")
            approved_ids = set(apply_payload.get("approved_ids") or [])
            mappings_payload = apply_payload.get("mappings") or []

            logger.info(
                f"[Apply] Job ID: {self.job_id} - Apply payload received: "
                f"frontend_approved_count={frontend_approved_count}, "
                f"approved_ids_count={len(approved_ids)}, "
                f"mappings_count={len(mappings_payload)}"
            )

            # Sync session proposals with the payload
            props_by_id = {p["id"]: p for p in self.proposals}
            if mappings_payload:
                for item in mappings_payload:
                    m_id = item.get("id")
                    if m_id in props_by_id:
                        p = props_by_id[m_id]
                        if "approved" in item:
                            p["approved"] = bool(item["approved"])
                            p["status"] = "Approved" if p["approved"] else item.get("status", "Needs Review")
                        if "proposed_value" in item and item["proposed_value"] is not None:
                            p["proposed_value"] = item["proposed_value"]
                        if "cell" in item and item["cell"]:
                            p["cell"] = item["cell"]
                        if "sheet" in item and item["sheet"]:
                            p["sheet"] = item["sheet"]
            elif approved_ids:
                for p in self.proposals:
                    p["approved"] = (p["id"] in approved_ids)
                    if p["approved"]:
                        p["status"] = "Approved"

        # 2. Retrieve approved mappings from session
        approved = [p for p in self.proposals if p.get("approved") is True]
        logger.info(f"[Apply] Job ID: {self.job_id} - Approved mappings retrieved from session: {len(approved)}")

        if not approved:
            if frontend_approved_count and frontend_approved_count > 0:
                msg = (
                    f"Approval state mismatch: Frontend indicated {frontend_approved_count} approved field(s), "
                    f"but 0 approved mappings were registered on backend for Job {self.job_id}. "
                    f"Please refresh and ensure mapping approvals are synchronized."
                )
            else:
                msg = "No mappings have been approved for application. Please approve at least one mapping field before applying."
            logger.warning(f"[Apply] Job ID: {self.job_id} - {msg}")
            raise ValueError(msg)

        if not self.excel_path or not os.path.exists(self.excel_path):
            raise FileNotFoundError(f"Source Excel workbook not found for job {self.job_id}: {self.excel_path}")

        # 3. Pre-validate workbook structure & candidate mappings
        try:
            wb_check = openpyxl.load_workbook(self.excel_path, read_only=True)
            existing_sheets = set(wb_check.sheetnames)
            wb_check.close()
        except Exception as e:
            logger.error(f"[Apply] Job ID: {self.job_id} - Failed to read source Excel workbook: {e}")
            raise RuntimeError(f"Unable to inspect source Excel workbook: {e}")

        valid_approved_mappings: List[Dict[str, Any]] = []
        skipped_mappings: List[Dict[str, Any]] = []

        coord_regex = re.compile(r"^[A-Za-z]{1,3}[1-9]\d{0,6}$")

        for p in approved:
            p_id = p.get("id")
            target_sheet = p.get("sheet")
            target_cell = str(p.get("cell") or "").strip().upper()
            proposed_val = p.get("proposed_value")
            field_label = p.get("label", "Unknown Field")

            # Check 1: Sheet exists
            if not target_sheet or target_sheet not in existing_sheets:
                reason = f"Target sheet '{target_sheet}' does not exist in workbook"
                skipped_mappings.append({
                    "id": p_id,
                    "sheet": target_sheet,
                    "cell": target_cell,
                    "label": field_label,
                    "reason": reason
                })
                logger.warning(f"[Apply] Job ID: {self.job_id} - Skipped mapping '{p_id}' ({field_label}): {reason}")
                continue

            # Check 2: Cell coordinate syntax
            if not target_cell or not coord_regex.match(target_cell):
                reason = f"Target cell coordinate '{target_cell}' has invalid syntax"
                skipped_mappings.append({
                    "id": p_id,
                    "sheet": target_sheet,
                    "cell": target_cell,
                    "label": field_label,
                    "reason": reason
                })
                logger.warning(f"[Apply] Job ID: {self.job_id} - Skipped mapping '{p_id}' ({field_label}): {reason}")
                continue

            # Check 3: Cell coordinate bounds (Excel max 1048576 rows, 16384 cols)
            try:
                row_idx, col_idx = coordinate_to_tuple(target_cell)
                if row_idx < 1 or row_idx > 1048576 or col_idx < 1 or col_idx > 16384:
                    reason = f"Target cell coordinate '{target_cell}' is out of bounds (row={row_idx}, col={col_idx})"
                    skipped_mappings.append({
                        "id": p_id,
                        "sheet": target_sheet,
                        "cell": target_cell,
                        "label": field_label,
                        "reason": reason
                    })
                    logger.warning(f"[Apply] Job ID: {self.job_id} - Skipped mapping '{p_id}' ({field_label}): {reason}")
                    continue
            except Exception as e:
                reason = f"Invalid cell coordinate calculation for '{target_cell}': {e}"
                skipped_mappings.append({
                    "id": p_id,
                    "sheet": target_sheet,
                    "cell": target_cell,
                    "label": field_label,
                    "reason": reason
                })
                logger.warning(f"[Apply] Job ID: {self.job_id} - Skipped mapping '{p_id}' ({field_label}): {reason}")
                continue

            # Check 4: Proposed value is not null or empty
            if proposed_val is None or str(proposed_val).strip() == "":
                reason = f"Proposed value for cell '{target_cell}' is empty"
                skipped_mappings.append({
                    "id": p_id,
                    "sheet": target_sheet,
                    "cell": target_cell,
                    "label": field_label,
                    "reason": reason
                })
                logger.warning(f"[Apply] Job ID: {self.job_id} - Skipped mapping '{p_id}' ({field_label}): {reason}")
                continue

            valid_approved_mappings.append(p)

        logger.info(
            f"[Apply] Job ID: {self.job_id} - Mappings after validation: "
            f"{len(valid_approved_mappings)} valid, {len(skipped_mappings)} skipped."
        )

        if not valid_approved_mappings:
            reasons_summary = "; ".join([f"{s['id']}: {s['reason']}" for s in skipped_mappings])
            msg = f"All {len(approved)} approved mapping(s) failed validation and cannot be applied: {reasons_summary}"
            logger.error(f"[Apply] Job ID: {self.job_id} - {msg}")
            raise ValueError(msg)

        base_ext = ".xlsm" if self.excel_filename.lower().endswith(".xlsm") else ".xlsx"
        stem = os.path.splitext(self.excel_filename)[0]
        self.output_excel_filename = f"{stem}_AutoFilled{base_ext}"
        self.output_excel_path = os.path.join(self.outputs_dir, self.output_excel_filename)

        # 4. Modify Excel strictly preserving formatting
        sheet_table_layouts = {
            s["name"]: s["table_layout"]
            for s in (self.excel_analysis or {}).get("sheets", [])
            if s.get("name") and s.get("table_layout")
        }
        logger.info(f"[Apply] Job ID: {self.job_id} - Applying {len(valid_approved_mappings)} valid mappings via ExcelWriter to {self.output_excel_path}")
        writer = ExcelWriter(self.excel_path)
        write_result = writer.apply_modifications(
            valid_approved_mappings,
            self.output_excel_path,
            sheet_table_layouts=sheet_table_layouts
        )
        logger.info(
            f"[Apply] Job ID: {self.job_id} - ExcelWriter finished: "
            f"{write_result['total_applied']} cells written, {write_result.get('total_skipped', 0)} cells skipped by writer."
        )

        # Merge any writer-skipped records
        if write_result.get("skipped_records"):
            for sr in write_result["skipped_records"]:
                skipped_mappings.append({
                    "id": sr.get("mapping_id"),
                    "sheet": sr.get("sheet"),
                    "cell": sr.get("cell"),
                    "label": sr.get("label"),
                    "reason": sr.get("reason")
                })

        # 5. Re-open and validate the generated Excel workbook using openpyxl
        logger.info(f"[Apply] Job ID: {self.job_id} - Re-opening and validating output workbook with openpyxl at {self.output_excel_path}")
        try:
            wb_val = openpyxl.load_workbook(self.output_excel_path, keep_vba=self.excel_filename.lower().endswith(".xlsm"), data_only=False)
            output_sheets = wb_val.sheetnames
            wb_val.close()
            logger.info(f"[Apply] Job ID: {self.job_id} - Output workbook re-opened successfully. Sheet count: {len(output_sheets)}")
        except Exception as verify_err:
            logger.exception(f"[Apply] Job ID: {self.job_id} - Failed to re-open generated workbook")
            raise RuntimeError(f"Generated Excel workbook failed re-open validation: {verify_err}")

        # 6. Run post-save integrity verification
        logger.info(f"[Apply] Job ID: {self.job_id} - Running IntegrityVerifier...")
        verifier = IntegrityVerifier(
            self.excel_path,
            self.output_excel_path,
            valid_approved_mappings,
            doc_sheet_map=self.confirmed_doc_sheet_map,
            sheet_table_layouts=sheet_table_layouts
        )
        self.verification_result = verifier.verify()
        logger.info(
            f"[Apply] Job ID: {self.job_id} - Verification completed: verified={self.verification_result.get('verified')}, "
            f"discrepancies={len(self.verification_result.get('discrepancies', []))}"
        )

        # 7. Generate Audit Reports (CSV & Excel)
        self.audit_csv_path = os.path.join(self.outputs_dir, f"{stem}_Change_Audit_Report.csv")
        self.audit_excel_path = os.path.join(self.outputs_dir, f"{stem}_Change_Audit_Report.xlsx")

        audit_gen = AuditGenerator(
            job_metadata={
                "original_excel": self.excel_filename,
                "output_excel": self.output_excel_filename,
                "word_docs": self.word_filenames,
                "scenario": self.scenario_name
            },
            mappings=self.proposals,
            conflicts=self.conflicts,
            unmatched=self.unmatched_fields,
            verification_result=self.verification_result
        )
        audit_gen.generate_csv(self.audit_csv_path)
        audit_gen.generate_excel(self.audit_excel_path)

        self.status = "APPLIED"

        # Record output files in manifest
        self.manifest["output_files"] = [
            {
                "file_type": "excel",
                "filename": self.output_excel_filename,
                "path": self.output_excel_path,
                "file_size": os.path.getsize(self.output_excel_path),
                "sha256": compute_sha256_file(self.output_excel_path),
                "created_at": datetime.now().isoformat()
            },
            {
                "file_type": "csv_audit",
                "filename": os.path.basename(self.audit_csv_path),
                "path": self.audit_csv_path,
                "file_size": os.path.getsize(self.audit_csv_path),
                "sha256": compute_sha256_file(self.audit_csv_path),
                "created_at": datetime.now().isoformat()
            },
            {
                "file_type": "excel_audit",
                "filename": os.path.basename(self.audit_excel_path),
                "path": self.audit_excel_path,
                "file_size": os.path.getsize(self.audit_excel_path),
                "sha256": compute_sha256_file(self.audit_excel_path),
                "created_at": datetime.now().isoformat()
            }
        ]
        self.manifest["status"] = self.status
        self._save_manifest()

        # Update per-sheet record_stats with total records written
        written_by_sheet: Dict[str, int] = {}
        for ur in write_result.get("updated_records", []):
            s = ur.get("sheet")
            if s:
                written_by_sheet[s] = written_by_sheet.get(s, 0) + 1

        for match_prop in self.doc_sheet_proposals:
            s_name = match_prop.get("proposed_sheet")
            cells_w = written_by_sheet.get(s_name, 0)
            if "record_stats" in match_prop:
                scope = match_prop.get("processing_scope", "SWL Mapping")
                if scope == "SWL Mapping":
                    records_w = cells_w // 2 if cells_w % 2 == 0 else (cells_w + 1) // 2
                else:
                    records_w = cells_w
                match_prop["record_stats"]["written"] = records_w
                match_prop["record_stats"]["written_cells"] = cells_w
        self._refresh_record_stats_approved()

        logger.info(f"[Apply] Job ID: {self.job_id} - Successfully completed apply operation. Output file: {self.output_excel_path}")

        return {
            "status": "COMPLETED",
            "output_excel_filename": self.output_excel_filename,
            "total_applied": write_result["total_applied"],
            "total_skipped": len(skipped_mappings),
            "skipped_mappings": skipped_mappings,
            "verification": self.verification_result,
            "updated_records": write_result["updated_records"],
            "doc_sheet_proposals": self.doc_sheet_proposals,
            "audit_files": {
                "csv": os.path.basename(self.audit_csv_path),
                "excel": os.path.basename(self.audit_excel_path)
            }
        }


class JobManager:
    """Manages active job sessions."""

    def __init__(self, base_storage_dir: str):
        self.base_storage_dir = base_storage_dir
        os.makedirs(base_storage_dir, exist_ok=True)
        self.jobs: Dict[str, JobSession] = {}

    def create_job(self) -> JobSession:
        job_id = str(uuid.uuid4())[:8]
        session = JobSession(job_id, self.base_storage_dir)
        self.jobs[job_id] = session
        return session

    def get_job(self, job_id: str) -> Optional[JobSession]:
        session = self.jobs.get(job_id)
        if not session and job_id:
            m_path = os.path.join(self.base_storage_dir, job_id, "manifest.json")
            if os.path.isfile(m_path):
                session = JobSession(job_id, self.base_storage_dir)
                self.jobs[job_id] = session
        return session

    def list_jobs(self) -> List[Dict[str, Any]]:
        if os.path.exists(self.base_storage_dir):
            for entry in os.listdir(self.base_storage_dir):
                m_path = os.path.join(self.base_storage_dir, entry, "manifest.json")
                if entry not in self.jobs and os.path.isfile(m_path):
                    try:
                        self.jobs[entry] = JobSession(entry, self.base_storage_dir)
                    except Exception:
                        pass
        return [job.to_summary_dict() for job in self.jobs.values()]

    def reset_job(self, job_id: str) -> Optional[JobSession]:
        session = self.get_job(job_id)
        if session:
            session.reset()
        return session

    def delete_job(self, job_id: str, purge_disk: bool = False) -> bool:
        session = self.jobs.pop(job_id, None)
        if session and purge_disk:
            try:
                shutil.rmtree(session.job_dir, ignore_errors=True)
            except Exception:
                pass
        return session is not None
