"""
Automated Test Suite for Final Feature Specification
Tests all 13 required scenarios + Mandatory Test Cases:
1. Exact filename and worksheet-name match
2. Leading and trailing whitespace in worksheet names
3. Case differences
4. Generic prefixes (Summary of, Report of, Certificate of, etc.)
5. Underscores, hyphens, and repeated spaces
6. Different filenames that require contextual matching
7. Multiple Word documents and multiple Excel worksheets (strict data isolation)
8. Ambiguous matches
9. Unmatched Word documents and worksheets
10. Duplicate document-to-worksheet candidates
11. Existing non-empty cells and formulas preservation
12. Preservation of formatting, merged cells, and workbook structure
13. Successful output validation (0 unapproved edits, strict isolation confirmed)
14. Mandatory Test Case: 'Summary of LT Taps Plant.docx' & 'Summary of LT Tcc Eou.docx'
"""

import os
import shutil
import pytest
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import docx

from app.core.doc_sheet_matcher import DocumentWorksheetMatcher
from app.core.excel_analyzer import ExcelAnalyzer
from app.core.word_analyzer import WordAnalyzer
from app.core.matcher import DocumentMatcher
from app.core.excel_writer import ExcelWriter
from app.core.verifier import IntegrityVerifier
from app.core.audit_generator import AuditGenerator


# ==============================================================================
# SCENARIO 1: Exact Filename & Worksheet Match
# ==============================================================================
def test_scenario_1_exact_match():
    word_docs = [{"file_name": "Inspection_Results.docx", "doc_title": "", "headings": [], "reports": [], "tackles": []}]
    excel_analysis = {"sheets": [{"name": "Inspection Results", "fields": []}]}

    matches = DocumentWorksheetMatcher.match_documents(word_docs, excel_analysis)
    assert len(matches) == 1
    assert matches[0]["proposed_sheet"] == "Inspection Results"
    assert matches[0]["status"] == "Confirmed"
    assert matches[0]["confidence"] >= 98.0
    assert "Normalized Exact Match" in matches[0]["method"]


# ==============================================================================
# SCENARIO 2: Leading & Trailing Whitespace in Worksheet Names
# ==============================================================================
def test_scenario_2_whitespace_tolerance():
    word_docs = [{"file_name": "LT Taps Plant.docx", "doc_title": "", "headings": [], "reports": [], "tackles": []}]
    excel_analysis = {"sheets": [{"name": "   LT Taps Plant  ", "fields": []}]}

    matches = DocumentWorksheetMatcher.match_documents(word_docs, excel_analysis)
    assert len(matches) == 1
    assert matches[0]["proposed_sheet"] == "   LT Taps Plant  "
    assert matches[0]["status"] == "Confirmed"
    assert matches[0]["confidence"] >= 98.0


# ==============================================================================
# SCENARIO 3: Case Differences
# ==============================================================================
def test_scenario_3_case_differences():
    word_docs = [{"file_name": "summary of lt tcc eou.docx", "doc_title": "", "headings": [], "reports": [], "tackles": []}]
    excel_analysis = {"sheets": [{"name": " LT TCC EOU", "fields": []}]}

    matches = DocumentWorksheetMatcher.match_documents(word_docs, excel_analysis)
    assert len(matches) == 1
    assert matches[0]["proposed_sheet"] == " LT TCC EOU"
    assert matches[0]["status"] == "Confirmed"
    assert matches[0]["confidence"] >= 98.0


# ==============================================================================
# SCENARIO 4: Generic Prefixes (Summary of, Report for, Certificate of)
# ==============================================================================
def test_scenario_4_generic_prefixes():
    word_docs = [
        {"file_name": "Summary of LT Taps Plant.docx", "doc_title": "", "headings": [], "reports": [], "tackles": []},
        {"file_name": "Report for Equipment Details.docx", "doc_title": "", "headings": [], "reports": [], "tackles": []},
        {"file_name": "Certificate of Quality Signoff.docx", "doc_title": "", "headings": [], "reports": [], "tackles": []}
    ]
    excel_analysis = {"sheets": [
        {"name": "LT Taps Plant", "fields": []},
        {"name": "Equipment Details", "fields": []},
        {"name": "Quality Signoff", "fields": []}
    ]}

    matches = DocumentWorksheetMatcher.match_documents(word_docs, excel_analysis)
    sheet_by_doc = {m["doc_name"]: m["proposed_sheet"] for m in matches}
    assert sheet_by_doc["Summary of LT Taps Plant.docx"] == "LT Taps Plant"
    assert sheet_by_doc["Report for Equipment Details.docx"] == "Equipment Details"
    assert sheet_by_doc["Certificate of Quality Signoff.docx"] == "Quality Signoff"
    for m in matches:
        assert m["status"] == "Confirmed"
        assert "Prefix Stripped" in m["method"]


# ==============================================================================
# SCENARIO 5: Underscores, Hyphens, and Repeated Spaces
# ==============================================================================
def test_scenario_5_punctuation_and_repeated_spaces():
    word_docs = [{"file_name": "Summary__of--LT---Taps   Plant.docx", "doc_title": "", "headings": [], "reports": [], "tackles": []}]
    excel_analysis = {"sheets": [{"name": " LT Taps Plant", "fields": []}]}

    matches = DocumentWorksheetMatcher.match_documents(word_docs, excel_analysis)
    assert len(matches) == 1
    assert matches[0]["proposed_sheet"] == " LT Taps Plant"
    assert matches[0]["status"] == "Confirmed"
    assert matches[0]["confidence"] >= 98.0


# ==============================================================================
# SCENARIO 6: Different Filenames Requiring Contextual Matching
# ==============================================================================
def test_scenario_6_contextual_matching():
    word_docs = [{
        "file_name": "Rack_Stability_Certificate_Sept_2026.docx",
        "doc_title": "Sandvik Rock Tools Stability Audit",
        "headings": [{"text": "Rack Rock Tool Inspection"}],
        "reports": [{"application": "Rock Tools Storage"}],
        "tackles": []
    }]
    excel_analysis = {"sheets": [
        {"name": "Summary Rack Rock Tool", "fields": [{"label": "Rack ID"}, {"label": "Rock Tool"}]}
    ]}

    matches = DocumentWorksheetMatcher.match_documents(word_docs, excel_analysis)
    assert len(matches) == 1
    assert matches[0]["proposed_sheet"] == "Summary Rack Rock Tool"
    assert matches[0]["status"] == "Confirmed"
    assert matches[0]["confidence"] >= 88.0
    assert "Contextual" in matches[0]["method"]


# ==============================================================================
# SCENARIO 7: Multiple Word Docs & Multiple Worksheets (Strict Isolation)
# ==============================================================================
def test_scenario_7_multi_doc_multi_sheet_isolation():
    word_docs = [
        {"file_name": "Summary of LT Taps Plant.docx", "doc_title": "", "headings": [], "reports": [],
         "tackles": [{"item_index": 1, "doc_name": "Summary of LT Taps Plant.docx", "plant_context": "TAPS", "sr_no": "TAPS-99", "swl": "1 Ton"}]},
        {"file_name": "Summary of LT Tcc Eou.docx", "doc_title": "", "headings": [], "reports": [],
         "tackles": [{"item_index": 1, "doc_name": "Summary of LT Tcc Eou.docx", "plant_context": "TCC", "sr_no": "TCC-88", "swl": "2 Ton"}]}
    ]

    excel_data = {
        "sheets": [{"name": " LT Taps Plant"}, {"name": " LT Tcc Eou"}],
        "fields": [
            {"sheet": " LT Taps Plant", "cell": "C1", "label": "Sr. No. (Item 1)", "base_label": "Sr. No.", "row_number": "1", "current_value": "", "is_blank": True, "is_tabular_row": True, "is_formula": False},
            {"sheet": " LT Tcc Eou", "cell": "C1", "label": "Sr. No. (Item 1)", "base_label": "Sr. No.", "row_number": "1", "current_value": "", "is_blank": True, "is_tabular_row": True, "is_formula": False}
        ]
    }

    matcher = DocumentMatcher(excel_data, word_docs)
    match_res = matcher.match()

    props = {(p["sheet"], p["cell"]): p for p in match_res["proposals"]}
    # Verify Sheet TAPS only has TAPS-99 from Taps Plant doc
    assert props[(" LT Taps Plant", "C1")]["proposed_value"] == "Sr. No.: TAPS-99"
    assert props[(" LT Taps Plant", "C1")]["source_doc"] == "Summary of LT Taps Plant.docx"

    # Verify Sheet TCC only has TCC-88 from TCC Eou doc
    assert props[(" LT Tcc Eou", "C1")]["proposed_value"] == "Sr. No.: TCC-88"
    assert props[(" LT Tcc Eou", "C1")]["source_doc"] == "Summary of LT Tcc Eou.docx"


# ==============================================================================
# SCENARIO 8: Ambiguous Matches Handled Safely
# ==============================================================================
def test_scenario_8_ambiguous_matches():
    word_docs = [{"file_name": "Facility_Audit.docx", "doc_title": "Facility Audit Report", "headings": [], "reports": [], "tackles": []}]
    excel_analysis = {"sheets": [
        {"name": "Facility Audit North", "fields": []},
        {"name": "Facility Audit South", "fields": []}
    ]}

    matches = DocumentWorksheetMatcher.match_documents(word_docs, excel_analysis)
    assert len(matches) == 1
    assert matches[0]["status"] == "Ambiguous"
    assert matches[0]["approved"] is False
    assert "Manual confirmation required" in matches[0]["warning"]
    assert len(matches[0]["alternatives"]) >= 1


# ==============================================================================
# SCENARIO 9: Unmatched Word Documents & Worksheets
# ==============================================================================
def test_scenario_9_unmatched_handling():
    word_docs = [
        {"file_name": "Unknown_Audit_Log.docx", "doc_title": "Random Data", "headings": [], "reports": [], "tackles": []}
    ]
    excel_data = {
        "sheets": [{"name": "Specialized Boiler Certs"}],
        "fields": [{"sheet": "Specialized Boiler Certs", "cell": "A1", "label": "Boiler Serial", "current_value": "OLD", "is_formula": False}]
    }

    matcher = DocumentMatcher(excel_data, word_docs)
    res = matcher.match()

    # Unmatched document must not produce any proposals
    assert res["total_proposals"] == 0
    # Unmatched worksheet fields must be left untouched
    assert len(res["unmatched_fields"]) == 1
    assert res["unmatched_fields"][0]["sheet"] == "Specialized Boiler Certs"


# ==============================================================================
# SCENARIO 10: Duplicate Document-to-Worksheet Candidates Flagged
# ==============================================================================
def test_scenario_10_duplicate_candidates():
    word_docs = [
        {"file_name": "Plant_Inspection_A.docx", "doc_title": "Plant 1 Report", "headings": [], "reports": [], "tackles": []},
        {"file_name": "Plant_Inspection_B.docx", "doc_title": "Plant 1 Report", "headings": [], "reports": [], "tackles": []}
    ]
    excel_analysis = {"sheets": [{"name": "Plant 1", "fields": []}]}

    matches = DocumentWorksheetMatcher.match_documents(word_docs, excel_analysis)
    assert len(matches) == 2
    for m in matches:
        assert m["status"] == "Needs Review"
        assert m["approved"] is False
        assert m.get("has_duplicate") is True
        assert "Multiple documents" in m["warning"]


# ==============================================================================
# SCENARIO 11: Existing Non-Empty Cells & Formulas Preserved
# ==============================================================================
def test_scenario_11_existing_cells_and_formulas(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DataSheet"
    ws["A1"] = "Existing Header"
    ws["B1"] = "Sample Original Value"
    ws["A2"] = "Total Count"
    ws["B2"] = "=SUM(10, 20)"
    ws["B3"] = None  # Blank target
    excel_file = str(tmp_path / "Template_With_Formulas.xlsx")
    output_file = str(tmp_path / "Filled_Template_With_Formulas.xlsx")
    wb.save(excel_file)
    wb.close()

    # Only propose modification to B3
    approved_mappings = [{
        "sheet": "DataSheet",
        "cell": "B3",
        "current_value": "",
        "proposed_value": "New Inserted Value",
        "source_doc": "Doc1.docx"
    }]

    writer = ExcelWriter(excel_file)
    writer.apply_modifications(approved_mappings, output_file)

    wb_res = openpyxl.load_workbook(output_file, data_only=False)
    ws_res = wb_res["DataSheet"]

    assert ws_res["A1"].value == "Existing Header"
    assert ws_res["B1"].value == "Sample Original Value"
    assert ws_res["B2"].value == "=SUM(10, 20)"  # Formula strictly preserved
    assert ws_res["B3"].value == "New Inserted Value"  # Blank target filled
    wb_res.close()


# ==============================================================================
# SCENARIO 12: Preservation of Formatting, Merged Cells, and Workbook Structure
# ==============================================================================
def test_scenario_12_formatting_merged_cells_preservation(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "FormatSheet"
    ws.merge_cells("A1:C2")
    ws["A1"] = "MERGED BANNER"
    ws["A1"].font = Font(name="Arial", size=14, bold=True, color="FF0000")
    ws["A1"].fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    ws["D1"] = None

    excel_file = str(tmp_path / "Merged_Template.xlsx")
    output_file = str(tmp_path / "Filled_Merged_Template.xlsx")
    wb.save(excel_file)
    wb.close()

    approved_mappings = [{
        "sheet": "FormatSheet",
        "cell": "D1",
        "current_value": "",
        "proposed_value": "Filled D1",
        "source_doc": "Doc.docx"
    }]

    writer = ExcelWriter(excel_file)
    writer.apply_modifications(approved_mappings, output_file)

    wb_res = openpyxl.load_workbook(output_file)
    ws_res = wb_res["FormatSheet"]
    assert "A1:C2" in [str(r) for r in ws_res.merged_cells.ranges]
    assert ws_res["A1"].font.bold is True
    assert "FF0000" in str(ws_res["A1"].font.color.rgb)
    assert ws_res["D1"].value == "Filled D1"
    wb_res.close()


# ==============================================================================
# SCENARIO 13: Successful Post-Processing Validation
# ==============================================================================
def test_scenario_13_post_processing_validation(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet A"
    ws["A1"] = "Key 1"
    ws["B1"] = ""
    orig_path = str(tmp_path / "Orig.xlsx")
    out_path = str(tmp_path / "Out.xlsx")
    wb.save(orig_path)
    wb.close()

    approved = [{
        "sheet": "Sheet A",
        "cell": "B1",
        "current_value": "",
        "proposed_value": "Val 1",
        "source_doc": "Doc A.docx"
    }]

    writer = ExcelWriter(orig_path)
    writer.apply_modifications(approved, out_path)

    verifier = IntegrityVerifier(orig_path, out_path, approved, doc_sheet_map={"Doc A.docx": "Sheet A"})
    verif = verifier.verify()

    assert verif["verified"] is True
    assert verif["summary"]["target_cells_verified"] == 1
    assert verif["summary"]["unapproved_cells_modified"] == 0
    assert verif["checks"]["document_worksheet_isolation"]["passed"] is True


# ==============================================================================
# MANDATORY TEST CASE: Summary of LT Taps Plant.docx & Summary of LT Tcc Eou.docx
# ==============================================================================
def test_mandatory_taps_and_tcc_eou_pipeline(tmp_path):
    """
    Mandatory Test Case from Specification:
    Input Word files:
      - 'Summary of LT Taps Plant.docx'
      - 'Summary of LT Tcc Eou.docx'
    Input Excel worksheets:
      - ' LT Taps Plant'
      - ' LT Tcc Eou'

    Expected result:
      - The first Word file maps to ' LT Taps Plant'.
      - The second Word file maps to ' LT Tcc Eou'.
      - Each file populates only its corresponding worksheet.
      - Both worksheets retain their original formatting.
    """
    orig_excel = "storage/scenario3/Summary_Lifting_Tackles.xlsx"
    doc1_src = "storage/scenario3/Doc1.docx"
    doc2_src = "storage/scenario3/Doc2.docx"

    # Copy files with the exact mandatory filenames
    mandatory_word1 = str(tmp_path / "Summary of LT Taps Plant.docx")
    mandatory_word2 = str(tmp_path / "Summary of LT Tcc Eou.docx")
    shutil.copy2(doc1_src, mandatory_word1)
    shutil.copy2(doc2_src, mandatory_word2)

    output_excel = str(tmp_path / "Mandatory_Filled_Summary_Lifting_Tackles.xlsx")

    # Step 1: Parse and inspect
    ea = ExcelAnalyzer(orig_excel).analyze()
    w1 = WordAnalyzer(mandatory_word1).analyze()
    w2 = WordAnalyzer(mandatory_word2).analyze()

    assert " LT Taps Plant" in [s["name"] for s in ea["sheets"]]
    assert " LT Tcc Eou" in [s["name"] for s in ea["sheets"]]

    # Step 2: Stage A Document-to-Worksheet Matching
    doc_matches = DocumentWorksheetMatcher.match_documents([w1, w2], ea)
    matches_by_doc = {m["doc_name"]: m for m in doc_matches}

    # Verify First file maps to ' LT Taps Plant'
    assert matches_by_doc["Summary of LT Taps Plant.docx"]["proposed_sheet"] == " LT Taps Plant"
    assert matches_by_doc["Summary of LT Taps Plant.docx"]["status"] == "Confirmed"
    assert matches_by_doc["Summary of LT Taps Plant.docx"]["confidence"] >= 98.0
    assert "Prefix Stripped" in matches_by_doc["Summary of LT Taps Plant.docx"]["method"]

    # Verify Second file maps to ' LT Tcc Eou'
    assert matches_by_doc["Summary of LT Tcc Eou.docx"]["proposed_sheet"] == " LT Tcc Eou"
    assert matches_by_doc["Summary of LT Tcc Eou.docx"]["status"] == "Confirmed"
    assert matches_by_doc["Summary of LT Tcc Eou.docx"]["confidence"] >= 98.0
    assert "Prefix Stripped" in matches_by_doc["Summary of LT Tcc Eou.docx"]["method"]

    # Step 3: Stage B Cell-Level Scoped Matching
    matcher = DocumentMatcher(ea, [w1, w2])
    cell_results = matcher.match()
    proposals = cell_results["proposals"]

    # Auto-approved blank cells (all 8 + 17 = 25 tackles; 8 already matched on rows 1-2 -> 42 approved)
    approved_targets = [p for p in proposals if p["approved"]]
    assert len(approved_targets) == 42

    # Confirm that ' LT Taps Plant' receives ONLY data from 'Summary of LT Taps Plant.docx'
    taps_proposals = [p for p in proposals if p["sheet"] == " LT Taps Plant"]
    for p in taps_proposals:
        assert p["source_doc"] == "Summary of LT Taps Plant.docx"

    # Confirm that ' LT Tcc Eou' receives ONLY data from 'Summary of LT Tcc Eou.docx'
    tcc_proposals = [p for p in proposals if p["sheet"] == " LT Tcc Eou"]
    for p in tcc_proposals:
        assert p["source_doc"] == "Summary of LT Tcc Eou.docx"

    # Step 4: Write approved modifications to Excel
    writer = ExcelWriter(orig_excel)
    write_res = writer.apply_modifications(approved_targets, output_excel)
    assert write_res["total_applied"] == 42

    # Step 5: Post-Save Verification
    doc_sheet_map = {
        "Summary of LT Taps Plant.docx": " LT Taps Plant",
        "Summary of LT Tcc Eou.docx": " LT Tcc Eou"
    }
    verifier = IntegrityVerifier(orig_excel, output_excel, approved_targets, doc_sheet_map=doc_sheet_map)
    verif = verifier.verify()

    assert verif["verified"] is True
    assert verif["summary"]["target_cells_verified"] == 42
    assert verif["summary"]["unapproved_cells_modified"] == 0
    assert verif["checks"]["document_worksheet_isolation"]["passed"] is True
    assert verif["checks"]["sheets_preserved"]["passed"] is True
    assert verif["checks"]["formulas_preserved"]["passed"] is True
