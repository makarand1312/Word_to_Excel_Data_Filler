"""
Comprehensive Automated Test Suite for Intelligent Excel-Word Platform
Tests:
1. Excel Template Structure & Formula Analysis
2. Word Document Extraction (Paragraphs, Tables, Headers)
3. Semantic, Fuzzy & Contextual Matching
4. Strict Excel Formatting & Formula Preservation
5. Audit Report Generation (CSV & Excel)
6. Verification Engine
7. Scenario 1: Rock Tools Storage Racks (25 Reports into 25 Rows)
8. Scenario 2: SMC Storage Racks (97 Reports into 98 Rows with Dual Rack ID & Sequential Matching)
"""

import os
import pytest
import openpyxl
from app.core.sample_generator import SampleGenerator
from app.core.excel_analyzer import ExcelAnalyzer
from app.core.word_analyzer import WordAnalyzer
from app.core.matcher import DocumentMatcher
from app.core.excel_writer import ExcelWriter
from app.core.verifier import IntegrityVerifier
from app.core.audit_generator import AuditGenerator
from app.job_manager import JobManager


@pytest.fixture(scope="session")
def sample_files(tmp_path_factory):
    tmp_dir = str(tmp_path_factory.mktemp("sample_data"))
    files = SampleGenerator.generate_all(tmp_dir)
    return files


def test_excel_analyzer(sample_files):
    """Verifies that ExcelAnalyzer detects sheets, merged headers, and protected formulas."""
    excel_path = sample_files["excel_path"]
    analyzer = ExcelAnalyzer(excel_path)
    data = analyzer.analyze()

    assert data["sheet_names"] == ["Summary", "Equipment Details", "Inspection Results", "Certification Details"]
    assert len(data["sheets"]) == 4

    summary_sheet = next(s for s in data["sheets"] if s["name"] == "Summary")
    assert len(summary_sheet["merged_ranges"]) > 0

    formula_fields = [f for f in summary_sheet["fields"] if f["is_formula"]]
    assert len(formula_fields) > 0
    assert formula_fields[0]["formula_text"].startswith("=")


def test_word_analyzer(sample_files):
    """Verifies Word document extraction of tables, key-values, and sections."""
    for wp in sample_files["word_paths"]:
        analyzer = WordAnalyzer(wp)
        res = analyzer.analyze()
        assert res["entries_count"] > 0
        assert len(res["entries"]) > 0

        for entry in res["entries"]:
            assert "doc_name" in entry
            assert "location" in entry
            assert "key" in entry
            assert "value" in entry


def test_intelligent_semantic_matching(sample_files):
    """Verifies semantic similarity matching for SWL Mapping fields (Sr. No. & SWL / Maximum Load)."""
    excel_analyzer = ExcelAnalyzer(sample_files["excel_path"])
    excel_data = excel_analyzer.analyze()

    word_analyses = []
    for wp in sample_files["word_paths"]:
        wa = WordAnalyzer(wp)
        word_analyses.append(wa.analyze())

    matcher = DocumentMatcher(excel_data, word_analyses)
    res = matcher.match()

    proposals = res["proposals"]
    assert len(proposals) > 0

    # Strictly SWL Mapping fields only (no non-SWL description fields like Company Name)
    assert all(DocumentMatcher.is_swl_or_sr_field(p["label"]) for p in proposals)
    assert all(p["processing_scope"] == "SWL Mapping" for p in proposals)

    load_match = next((p for p in proposals if p["label"].lower() == "maximum load"), None)
    assert load_match is not None
    assert "5,000 kg" in load_match["proposed_value"]


def test_strict_excel_preservation(tmp_path, sample_files):
    """
    Critical Test: Verifies that ONLY approved cells are modified,
    and all formulas, merged ranges, styles, and unapproved cells remain intact.
    """
    orig_path = sample_files["excel_path"]
    out_path = str(tmp_path / "Filled_Output.xlsx")

    excel_analyzer = ExcelAnalyzer(orig_path)
    excel_data = excel_analyzer.analyze()

    word_analyses = [WordAnalyzer(wp).analyze() for wp in sample_files["word_paths"]]
    matcher = DocumentMatcher(excel_data, word_analyses)
    match_res = matcher.match()

    approved = [p for p in match_res["proposals"] if p["confidence_tier"] == "high" and not p["is_formula"]]
    for a in approved:
        a["approved"] = True

    writer = ExcelWriter(orig_path)
    writer.apply_modifications(approved, out_path)

    verifier = IntegrityVerifier(orig_path, out_path, approved)
    verif_res = verifier.verify()

    assert verif_res["verified"] is True
    assert verif_res["status"] == "VERIFIED_INTEGRITY_PRESERVED"
    assert verif_res["checks"]["sheets_preserved"]["passed"] is True
    assert verif_res["checks"]["merged_ranges_preserved"]["passed"] is True
    assert verif_res["checks"]["formulas_preserved"]["passed"] is True
    assert verif_res["checks"]["unapproved_modifications"]["passed"] is True
    assert verif_res["checks"]["unapproved_modifications"]["count"] == 0


def test_audit_report_generation(tmp_path, sample_files):
    """Verifies generation of CSV and Excel audit reports."""
    orig_path = sample_files["excel_path"]
    out_path = str(tmp_path / "Filled_Output.xlsx")
    csv_path = str(tmp_path / "Audit.csv")
    excel_audit_path = str(tmp_path / "Audit.xlsx")

    excel_data = ExcelAnalyzer(orig_path).analyze()
    word_analyses = [WordAnalyzer(wp).analyze() for wp in sample_files["word_paths"]]
    match_res = DocumentMatcher(excel_data, word_analyses).match()

    approved = match_res["proposals"]
    for a in approved:
        a["approved"] = True

    ExcelWriter(orig_path).apply_modifications(approved, out_path)
    verifier = IntegrityVerifier(orig_path, out_path, approved)
    verif_res = verifier.verify()

    audit_gen = AuditGenerator(
        job_metadata={"original_excel": "template.xlsx", "output_excel": "output.xlsx", "word_docs": ["doc1.docx"]},
        mappings=approved,
        conflicts=match_res["conflicts"],
        unmatched=match_res["unmatched_fields"],
        verification_result=verif_res
    )

    audit_gen.generate_csv(csv_path)
    audit_gen.generate_excel(excel_audit_path)

    assert os.path.exists(csv_path)
    assert os.path.exists(excel_audit_path)
    assert os.path.getsize(csv_path) > 0
    assert os.path.getsize(excel_audit_path) > 0


def test_job_manager_flow(tmp_path):
    """Verifies end-to-end session workflow via JobManager."""
    storage_dir = str(tmp_path / "jobs")
    manager = JobManager(storage_dir)

    session = manager.create_job()
    assert session.status == "CREATED"

    sample_res = session.load_samples()
    assert session.status == "UPLOADED"
    assert len(session.word_filenames) >= 1

    analysis_res = session.run_analysis()
    assert session.status == "ANALYZED"
    assert len(session.proposals) > 0

    updates = [{"id": p["id"], "approved": True} for p in session.proposals if p["confidence_tier"] == "high"]
    session.update_mappings(updates)

    apply_res = session.apply_modifications()
    assert apply_res["status"] == "COMPLETED"
    assert session.status == "APPLIED"
    assert session.verification_result["verified"] is True


def test_scenario1_sandvik_rock_tools(tmp_path):
    """
    Scenario 1 Test: Verifies filling 25 Rack Inspection Reports into
    the 25 sequential rows of Summary_of_Rack_at_Rock_Tools.xlsx with strict formatting preservation.
    """
    excel_path = "storage/user_reference/Summary_of_Rack_at_Rock_Tools.xlsx"
    word_path = "storage/user_reference/Rack_Inspection_Reports.docx"
    output_excel = str(tmp_path / "Filled_Sandvik_Rock_Tools.xlsx")

    e_data = ExcelAnalyzer(excel_path).analyze()
    w_data = [WordAnalyzer(word_path).analyze()]

    matcher = DocumentMatcher(e_data, w_data)
    match_res = matcher.match()

    empty_proposals = [p for p in match_res["proposals"] if p["current_value"] == ""]
    assert len(empty_proposals) == 72

    for p in empty_proposals:
        p["approved"] = True

    writer = ExcelWriter(excel_path)
    write_res = writer.apply_modifications(empty_proposals, output_excel)
    assert write_res["total_applied"] == 72

    verifier = IntegrityVerifier(excel_path, output_excel, empty_proposals)
    verif = verifier.verify()

    assert verif["verified"] is True
    assert verif["summary"]["target_cells_verified"] == 72
    assert verif["summary"]["unapproved_cells_modified"] == 0


def test_scenario2_sandvik_smc(tmp_path):
    """
    Scenario 2 Test: Verifies filling 97 Rack Inspection Reports into
    the 98 rows of Summary_of_Rack_at_SMC.xlsx using dual Rack ID and sequential matching.
    """
    excel_path = "storage/scenario2/Summary_of_Rack_at_SMC.xlsx"
    word_path = "storage/scenario2/Rack_Inspection_Reports_SMC.docx"
    output_excel = str(tmp_path / "Filled_Sandvik_SMC.xlsx")

    e_data = ExcelAnalyzer(excel_path).analyze()
    w_data = [WordAnalyzer(word_path).analyze()]

    assert len(w_data[0]["reports"]) == 97

    matcher = DocumentMatcher(e_data, w_data)
    match_res = matcher.match()

    assert match_res["high_confidence_count"] >= 290

    # Auto-approved targets (blank Test Date, Due Date, and placeholder Descriptions)
    approved_targets = [p for p in match_res["proposals"] if p.get("approved")]
    assert len(approved_targets) >= 250

    writer = ExcelWriter(excel_path)
    write_res = writer.apply_modifications(approved_targets, output_excel)
    assert write_res["total_applied"] == len(approved_targets)

    verifier = IntegrityVerifier(excel_path, output_excel, approved_targets)
    verif = verifier.verify()

    assert verif["verified"] is True
    assert verif["summary"]["unapproved_cells_modified"] == 0


def test_scenario3_lifting_tackles(tmp_path):
    """
    Scenario 3 Test: Verifies filling Lifting Tackles info from Doc1.docx (TAPS Plant)
    and Doc2.docx (TCC EOU) into Summary_Lifting_Tackles.xlsx across both worksheets.
    Maps Sr. No. to Col C and Safe Working Load (SWL) to Col D, preserving existing rows 1-2.
    """
    excel_path = "storage/scenario3/Summary_Lifting_Tackles.xlsx"
    doc1_path = "storage/scenario3/Doc1.docx"
    doc2_path = "storage/scenario3/Doc2.docx"
    output_excel = str(tmp_path / "Filled_Summary_Lifting_Tackles.xlsx")

    e_data = ExcelAnalyzer(excel_path).analyze()
    w1_data = WordAnalyzer(doc1_path).analyze()
    w2_data = WordAnalyzer(doc2_path).analyze()

    assert len(w1_data["tackles"]) == 8
    assert len(w2_data["tackles"]) == 17

    matcher = DocumentMatcher(e_data, [w1_data, w2_data])
    match_res = matcher.match()

    assert match_res["total_proposals"] == 50  # (8 + 17) tackles * 2 cols (all records preserved)
    assert sum(1 for p in match_res["proposals"] if p["approved"]) == 42  # 50 - 8 already matched

    # Check key mappings in both sheets
    prop_dict = {(p["sheet"], p["cell"]): p["proposed_value"] for p in match_res["proposals"]}
    assert prop_dict[(" LT Tcc Eou", "C3")] == "Sr. No.: 230893"
    assert prop_dict[(" LT Tcc Eou", "D3")] == "SWL: 12 Ton"
    assert prop_dict[(" LT Tcc Eou", "C4")] == "Sr. No.: 11"
    assert prop_dict[(" LT Tcc Eou", "D4")] == "SWL: 4.75 Ton"
    assert prop_dict[(" LT Taps Plant", "C3")] == "Sr. No.: GW 03"
    assert prop_dict[(" LT Taps Plant", "D3")] == "SWL: 200 Kgs."
    assert prop_dict[(" LT Taps Plant", "C8")] == "Sr. No.: PWS 01"
    assert prop_dict[(" LT Taps Plant", "D8")] == "SWL: 1 Ton"

    # Write approved modifications
    approved_targets = [p for p in match_res["proposals"] if p.get("approved")]
    assert len(approved_targets) == 42

    writer = ExcelWriter(excel_path)
    write_res = writer.apply_modifications(approved_targets, output_excel)
    assert write_res["total_applied"] == 42

    # Integrity verification
    verifier = IntegrityVerifier(excel_path, output_excel, approved_targets)
    verif = verifier.verify()

    assert verif["verified"] is True
    assert verif["summary"]["target_cells_verified"] == 42
    assert verif["summary"]["unapproved_cells_modified"] == 0
