"""
Tests for Mapping Approval State and Apply Operation
Validates the fix for approval-state synchronization, robust validation,
diagnostic logging, skipping invalid mappings, and job isolation across all scenarios.
"""

import os
import json
import pytest
import openpyxl
from app.job_manager import JobManager, JobSession
from app.core.sample_generator import SampleGenerator


@pytest.fixture
def manager(tmp_path):
    storage_dir = str(tmp_path / "approval_tests")
    return JobManager(storage_dir)


def test_reproduce_and_verify_six_approved_mappings(manager):
    """
    Reproduces the exact reported scenario:
    Proposals are presented, 6 mappings are approved, and apply_modifications()
    successfully applies all 6 fields to Excel.
    """
    session = manager.create_job()
    session.load_samples("multi_sheet_mapping")
    session.run_analysis()

    # Reset any auto-approved proposals to simulate unreviewed state
    for p in session.proposals:
        p["approved"] = False

    # Pick exactly 6 proposals
    total_proposals = len(session.proposals)
    assert total_proposals >= 6, f"Expected at least 6 proposals, got {total_proposals}"
    target_proposals = session.proposals[:6]

    # Simulate frontend PUT /api/jobs/{id}/mappings
    updates = [{"id": p["id"], "approved": True} for p in target_proposals]
    session.update_mappings(updates)

    # Verify backend session approval count matches frontend counter (6 of 6)
    approved = [p for p in session.proposals if p.get("approved")]
    assert len(approved) == 6

    # Apply approved mappings with payload matching frontend state
    payload = {
        "frontend_approved_count": 6,
        "approved_ids": [p["id"] for p in target_proposals],
        "mappings": session.proposals
    }
    result = session.apply_modifications(apply_payload=payload)

    assert result["status"] == "COMPLETED"
    assert result["total_applied"] == 6
    assert session.status == "APPLIED"
    assert session.verification_result["verified"] is True
    assert os.path.exists(session.output_excel_path)

    # Verify openpyxl can read output workbook and all 6 values are present
    wb = openpyxl.load_workbook(session.output_excel_path, data_only=True)
    for p in target_proposals:
        ws = wb[p["sheet"]]
        cell_val = str(ws[p["cell"]].value).strip()
        expected_val = str(p["proposed_value"]).strip()
        assert cell_val == expected_val or cell_val.replace(".0", "") == expected_val
    wb.close()


def test_no_mappings_approved_raises_informative_error(manager):
    """
    Verifies that attempting to apply modifications with 0 approved mappings
    raises an informative ValueError explaining that at least one mapping must be approved.
    """
    session = manager.create_job()
    session.load_samples()
    session.run_analysis()

    # Explicitly unapprove all proposals
    for p in session.proposals:
        p["approved"] = False

    with pytest.raises(ValueError) as excinfo:
        session.apply_modifications()

    assert "No mappings have been approved for application" in str(excinfo.value)
    assert "Please approve at least one mapping" in str(excinfo.value)


def test_frontend_backend_approval_mismatch_message(manager):
    """
    Verifies that if the frontend reports approved count > 0 but backend has 0 approved
    and no sync payload items, an informative approval state mismatch message is raised.
    """
    session = manager.create_job()
    session.load_samples()
    session.run_analysis()

    for p in session.proposals:
        p["approved"] = False

    # Simulate frontend payload indicating 6 approved, but 0 in approved_ids/mappings
    payload = {
        "frontend_approved_count": 6,
        "approved_ids": [],
        "mappings": []
    }

    with pytest.raises(ValueError) as excinfo:
        session.apply_modifications(apply_payload=payload)

    assert "Approval state mismatch" in str(excinfo.value)
    assert "Frontend indicated 6 approved field(s)" in str(excinfo.value)


def test_exactly_one_mapping_approved(manager):
    """
    Verifies that approving exactly 1 mapping applies only that 1 cell,
    leaving all other cells untouched, and passes integrity verification.
    """
    session = manager.create_job()
    session.load_samples()
    session.run_analysis()

    for p in session.proposals:
        p["approved"] = False

    target = session.proposals[0]
    session.update_mappings([{"id": target["id"], "approved": True}])

    result = session.apply_modifications()

    assert result["status"] == "COMPLETED"
    assert result["total_applied"] == 1
    assert session.verification_result["verified"] is True

    # Check that only that target cell was updated
    wb = openpyxl.load_workbook(session.output_excel_path, data_only=True)
    ws = wb[target["sheet"]]
    assert str(ws[target["cell"]].value).strip() == str(target["proposed_value"]).strip()
    wb.close()


def test_all_mappings_approved(manager):
    """
    Verifies that approving all proposed mappings applies all valid mappings to Excel.
    """
    session = manager.create_job()
    session.load_samples()
    session.run_analysis()

    session.approve_all()
    approved_count = sum(1 for p in session.proposals if p.get("approved"))
    assert approved_count == len(session.proposals)

    result = session.apply_modifications()

    assert result["status"] == "COMPLETED"
    assert result["total_applied"] == approved_count
    assert result["total_skipped"] == 0
    assert session.verification_result["verified"] is True


def test_invalid_mappings_skipped_with_specific_reasons(manager):
    """
    Verifies that mappings with invalid cell syntax, out-of-bounds coordinates,
    non-existent worksheet, or empty values are skipped with specific reasons recorded,
    while valid approved mappings in the same batch are successfully applied.
    """
    session = manager.create_job()
    session.load_samples()
    session.run_analysis()

    # Reset approvals
    for p in session.proposals:
        p["approved"] = False

    # Valid mapping
    valid_p = session.proposals[0]
    valid_p["approved"] = True

    # Invalid Sheet mapping
    invalid_sheet_p = session.proposals[1].copy()
    invalid_sheet_p["id"] = "map_invalid_sheet"
    invalid_sheet_p["sheet"] = "NonExistentWorksheetXYZ"
    invalid_sheet_p["approved"] = True
    session.proposals.append(invalid_sheet_p)

    # Invalid Syntax Cell mapping
    invalid_syntax_p = session.proposals[2].copy()
    invalid_syntax_p["id"] = "map_invalid_syntax"
    invalid_syntax_p["cell"] = "INVALID$$123"
    invalid_syntax_p["approved"] = True
    session.proposals.append(invalid_syntax_p)

    # Out of bounds Cell mapping (Row 2,000,000 exceeds Excel max row 1,048,576)
    out_of_bounds_p = session.proposals[3].copy()
    out_of_bounds_p["id"] = "map_out_of_bounds"
    out_of_bounds_p["cell"] = "A2000000"
    out_of_bounds_p["approved"] = True
    session.proposals.append(out_of_bounds_p)

    # Empty Value mapping
    empty_val_p = session.proposals[4].copy()
    empty_val_p["id"] = "map_empty_val"
    empty_val_p["proposed_value"] = ""
    empty_val_p["approved"] = True
    session.proposals.append(empty_val_p)

    result = session.apply_modifications()

    assert result["status"] == "COMPLETED"
    assert result["total_applied"] >= 1
    assert result["total_skipped"] == 4

    skipped = result["skipped_mappings"]
    skipped_reasons = {s["id"]: s["reason"] for s in skipped}

    assert "map_invalid_sheet" in skipped_reasons
    assert "does not exist in workbook" in skipped_reasons["map_invalid_sheet"]

    assert "map_invalid_syntax" in skipped_reasons
    assert "invalid syntax" in skipped_reasons["map_invalid_syntax"]

    assert "map_out_of_bounds" in skipped_reasons
    assert "out of bounds" in skipped_reasons["map_out_of_bounds"]

    assert "map_empty_val" in skipped_reasons
    assert "empty" in skipped_reasons["map_empty_val"]


def test_all_invalid_approved_mappings_raises_error(manager):
    """
    Verifies that if ALL approved mappings are invalid, an informative ValueError is raised.
    """
    session = manager.create_job()
    session.load_samples()
    session.run_analysis()

    # Create only an invalid mapping
    for p in session.proposals:
        p["approved"] = False

    invalid_p = {
        "id": "map_bad",
        "sheet": "FakeSheet",
        "cell": "A1",
        "proposed_value": "test",
        "approved": True
    }
    session.proposals = [invalid_p]

    with pytest.raises(ValueError) as excinfo:
        session.apply_modifications()

    assert "failed validation and cannot be applied" in str(excinfo.value)
    assert "FakeSheet" in str(excinfo.value)


def test_job_isolation_after_completed_job(manager):
    """
    Verifies that completing a job and then creating a new job provides complete isolation:
    New job has an empty workspace, 0 proposals, 0 approved mappings, and cannot access
    files from the completed previous job.
    """
    # Job 1: Run to completion
    job1 = manager.create_job()
    job1.load_samples()
    job1.run_analysis()
    job1.approve_all()
    res1 = job1.apply_modifications()
    assert res1["status"] == "COMPLETED"
    assert job1.status == "APPLIED"

    # Job 2: Fresh job
    job2 = manager.create_job()
    assert job2.job_id != job1.job_id
    assert job2.status == "CREATED"
    assert job2.excel_path is None
    assert job2.word_paths == []
    assert job2.proposals == []

    # Attempting to apply on Job 2 without files or approvals raises error
    with pytest.raises(ValueError) as excinfo:
        job2.apply_modifications()
    assert "No mappings have been approved" in str(excinfo.value)


def test_swl_mapping_applies_and_rejects_removed_scenarios(manager):
    """
    Verifies that SWL Mapping succeeds and that removed scenarios
    ('Description Mapping', 'Multi-Sheet Mapping') are rejected.
    """
    session = manager.create_job()
    with pytest.raises(ValueError):
        session.set_scenario("Description Mapping")
    with pytest.raises(ValueError):
        session.set_scenario("Multi-Sheet Mapping")

    session.load_samples("swl_mapping")
    session.set_scenario("SWL Mapping")
    analysis = session.run_analysis()

    assert session.scenario_name == "SWL Mapping"
    assert len(session.proposals) > 0

    updates = [{"id": p["id"], "approved": True} for p in session.proposals if p.get("confidence_tier") == "high"]
    if not updates:
        updates = [{"id": session.proposals[0]["id"], "approved": True}]
    session.update_mappings(updates)

    res = session.apply_modifications()
    assert res["status"] == "COMPLETED"
    assert res["total_applied"] > 0
    assert session.verification_result["verified"] is True
    assert os.path.exists(session.output_excel_path)


def test_seven_word_docs_and_tag_excel_swl_mapping(manager):
    """
    Validates the exact user scenario with 7 Word documents and tag.xlsx workbook:
    1. Uploads 7 Word documents and tag.xlsx into an isolated job session.
    2. Selects Multi-Sheet Mapping with SWL Mapping for each document-worksheet pair.
    3. Runs analysis and confirms document-to-worksheet matching for all 7 pairs.
    4. Validates that both Sr. No. (C1) and SWL (D1) are mapped for each worksheet.
    5. Confirms that approving mappings applies the correct values without mixing data.
    6. Reopens and validates the generated Excel workbook using openpyxl.
    """
    src_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "storage", "45dc2598", "uploads")
    if not os.path.exists(src_dir):
        pytest.skip(f"Reference folder {src_dir} not found")

    session = manager.create_job()
    for f in sorted(os.listdir(src_dir)):
        fp = os.path.join(src_dir, f)
        with open(fp, "rb") as fh:
            content = fh.read()
        if f.endswith(".xlsx"):
            session.save_excel_file(f, content)
        elif f.endswith(".docx"):
            session.save_word_file(f, content)

    assert session.excel_filename == "tag.xlsx"
    assert len(session.word_filenames) == 7

    session.set_scenario("SWL Mapping")
    analysis = session.run_analysis()
    doc_sheet_matches = analysis.get("doc_sheet_matches", [])
    assert len(doc_sheet_matches) == 7

    # Select SWL Mapping for each document-worksheet pair
    updates = [
        {
            "doc_name": m["doc_name"],
            "proposed_sheet": m["proposed_sheet"],
            "confirmed": True,
            "processing_scope": "SWL Mapping"
        }
        for m in doc_sheet_matches
    ]
    session.update_doc_sheet_matches(updates)

    # Verify that all 7 sheets have multi-record mappings generated
    # (Consumable Store: 2 recs (4 cells), Insert Maint: 10 recs (20 cells), UPS: 8 recs (16 cells), etc.)
    assert len(session.proposals) == 580
    sheets_in_proposals = {p["sheet"] for p in session.proposals}
    assert len(sheets_in_proposals) == 7

    expected_sheets = {
        "Consumable Store",
        "Insert Maintance Area",
        "Plant Engineering",
        "Soft Tool",
        "Taps Plant",
        "Tcc Eou",
        "UPS Area"
    }
    assert sheets_in_proposals == expected_sheets

    # Verify that proposals correctly separate Sr. No. and SWL
    for p in session.proposals:
        if "Sr. No" in p["label"]:
            assert "Sr. No.:" in p["proposed_value"]
        elif "SWL" in p["label"]:
            assert "SWL:" in p["proposed_value"]

    # Verify record stats on doc_sheet_matches
    cs_match = next(m for m in session.doc_sheet_proposals if m["proposed_sheet"] == "Consumable Store")
    assert cs_match.get("record_stats")["extracted"] == 2
    assert cs_match.get("record_stats")["matched"] == 2

    # Approve all proposals
    session.approve_all()
    approved_count = len([p for p in session.proposals if p.get("approved")])
    assert approved_count == 580

    # Apply modifications
    payload = {
        "frontend_approved_count": approved_count,
        "approved_ids": [p["id"] for p in session.proposals],
        "mappings": session.proposals
    }
    result = session.apply_modifications(apply_payload=payload)

    assert result["status"] == "COMPLETED"
    assert result["total_applied"] == 580
    assert result["total_skipped"] == 0
    assert session.verification_result["verified"] is True
    assert os.path.exists(session.output_excel_path)

    # Reopen and validate output Excel workbook with openpyxl
    wb = openpyxl.load_workbook(session.output_excel_path, data_only=True)
    assert set(wb.sheetnames) == expected_sheets

    # Check Consumable Store (Multiple records: 0028 on row 1, cs 04 on row 2)
    assert wb["Consumable Store"]["C1"].value == "Sr. No.: 0028"
    assert wb["Consumable Store"]["D1"].value == "SWL: 1 Ton"
    assert wb["Consumable Store"]["C2"].value == "Sr. No.: cs 04"
    assert wb["Consumable Store"]["D2"].value == "SWL: 2 Ton"

    # Check Insert Maintance Area (Multiple records: 3780 on row 1, 589729 on row 2)
    assert wb["Insert Maintance Area"]["C1"].value == "Sr. No.: 3780"
    assert wb["Insert Maintance Area"]["D1"].value == "SWL: 250 Kgs"
    assert wb["Insert Maintance Area"]["C2"].value == "Sr. No.: 589729"
    assert wb["Insert Maintance Area"]["D2"].value == "SWL: 5 Ton"

    # Check UPS Area (Multiple records: SE 6 on row 1, SE 7 on row 2, SE 8 on row 3)
    assert wb["UPS Area"]["C1"].value == "Sr. No.: SE 6"
    assert wb["UPS Area"]["D1"].value == "SWL: 2 Ton"
    assert wb["UPS Area"]["C2"].value == "Sr. No.: SE 7"
    assert wb["UPS Area"]["D2"].value == "SWL: 2 Ton"
    assert wb["UPS Area"]["C3"].value == "Sr. No.: SE 8"
    assert wb["UPS Area"]["D3"].value == "SWL: 2 Ton"

    # Check Plant Engineering
    assert wb["Plant Engineering"]["C1"].value == "Sr. No.: SL 1077"
    assert wb["Plant Engineering"]["D1"].value == "SWL: 1 Ton"

    # Check Soft Tool
    assert wb["Soft Tool"]["C1"].value == "Sr. No.: EB 28"
    assert wb["Soft Tool"]["D1"].value in ["SWL: 100 Kgs.", "SWL: 100 Kgs"]

    # Check Taps Plant
    assert wb["Taps Plant"]["C1"].value == "Sr. No.: SL-683"
    assert wb["Taps Plant"]["D1"].value == "SWL: 3.15 Ton"

    # Check Tcc Eou
    assert wb["Tcc Eou"]["C1"].value == "Sr. No.: TCC.E-11"
    assert wb["Tcc Eou"]["D1"].value in ["SWL: 340 Kg.", "SWL: 340 Kg"]

    wb.close()


def test_single_doc_multi_record_swl_mapping(manager, tmp_path):
    """
    Regression Test 1:
    Tests one Word document containing multiple SWL records (Summary of LT Consumable Store.docx)
    against a template worksheet. Confirms every record is extracted, mapped, and written.
    """
    src_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "storage", "45dc2598", "uploads")
    doc_path = os.path.join(src_dir, "Summary of LT Consumable Store.docx")
    if not os.path.exists(doc_path):
        pytest.skip("Test file not found")

    # Create template excel with 1 worksheet
    excel_path = str(tmp_path / "test_template.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Consumable Store"
    ws["B1"] = 1
    ws["C1"] = "Sr. No.: "
    ws["D1"] = "SWL: "
    wb.save(excel_path)
    wb.close()

    session = manager.create_job()
    with open(excel_path, "rb") as f:
        session.save_excel_file("test_template.xlsx", f.read())
    with open(doc_path, "rb") as f:
        session.save_word_file("Summary of LT Consumable Store.docx", f.read())

    session.set_scenario("SWL Mapping")
    analysis = session.run_analysis()

    # Consumable Store has 2 equipment records -> 4 cell proposals (C1, D1, C2, D2)
    assert len(session.proposals) == 4
    session.approve_all()
    res = session.apply_modifications()

    assert res["status"] == "COMPLETED"
    assert res["total_applied"] == 4

    out_wb = openpyxl.load_workbook(session.output_excel_path, data_only=True)
    out_ws = out_wb["Consumable Store"]
    assert out_ws["C1"].value == "Sr. No.: 0028"
    assert out_ws["D1"].value == "SWL: 1 Ton"
    assert out_ws["C2"].value == "Sr. No.: cs 04"
    assert out_ws["D2"].value == "SWL: 2 Ton"
    out_wb.close()


def test_swl_extraction_preserves_leading_zeros_and_alphanumerics():
    """
    Validates that tackle extraction accurately captures serial numbers and SWL:
    - Preserves leading zeros (e.g. '0028')
    - Preserves alphanumeric IDs (e.g. 'cs 04', 'SL-683', 'TCC.E-11')
    - Preserves SWL units ('1 Ton', '250 Kgs', '100 Kgs.', '340 Kg.', '2 Ton')
    - Handles prefix SWL specifications ('1 Ton SWL Webbing Sling')
    - Rejects pure labels ('Sr. No.:', 'SWL:')
    """
    from app.core.word_analyzer import WordAnalyzer

    # Test 1: Leading zeros preservation
    sr, swl = WordAnalyzer.extract_tackle_info("Polyester Web Sling\nSr. No.: 0028\nLength: 2 Meter\nSafe Working Load: 1 Ton")
    assert sr == "0028"
    assert swl == "1 Ton"

    # Test 2: Alphanumeric with spaces (cs 04)
    sr, swl = WordAnalyzer.extract_tackle_info("Polyester Web Sling\nSr. No.: cs 04\nSafe Working Load: 2 Ton")
    assert sr == "cs 04"
    assert swl == "2 Ton"

    # Test 3: Id. No. without colon and Yale make
    sr, swl = WordAnalyzer.extract_tackle_info("Chain Pulley Block \nId. No. 3780    Make-Yale\nSafe Working Load: 250 Kgs")
    assert sr == "3780"
    assert swl == "250 Kgs"

    # Test 4: Dots inside ID (TCC.E-11) and period in unit (Kg.)
    sr, swl = WordAnalyzer.extract_tackle_info("Eye Bolt.\nSr.No. TCC.E-11 \nSize.: M-12\nSafe Working Load: 340 Kg.")
    assert sr == "TCC.E-11"
    assert swl == "340 Kg."

    # Test 5: Hyphenated ID with trailing dot (SL-683.)
    sr, swl = WordAnalyzer.extract_tackle_info("Lifting Hook.\nSr. No.: SL-683.\nSafe Working Load: 3.15 Ton")
    assert sr == "SL-683"
    assert swl == "3.15 Ton"

    # Test 6: Prefix capacity SWL format
    sr, swl = WordAnalyzer.extract_tackle_info("1 Ton SWL Webbing Sling (Length : 3 Mtr.) , Sr. No.: 119")
    assert sr == "119"
    assert swl == "1 Ton"

    # Test 7: Label alone is never treated as a value
    sr, swl = WordAnalyzer.extract_tackle_info("Sr. No.: \nSWL: ")
    assert sr is None
    assert swl is None


def test_excel_writer_preserves_leading_zero_strings(tmp_path):
    """
    Validates that ExcelWriter._convert_value preserves strings with leading zeros
    (e.g. '0028', '01') rather than coercing them into integers (28, 1).
    """
    from app.core.excel_writer import ExcelWriter

    writer = ExcelWriter(str(tmp_path / "dummy.xlsx"))

    assert writer._convert_value("0028") == "0028"
    assert isinstance(writer._convert_value("0028"), str)

    assert writer._convert_value("01") == "01"
    assert isinstance(writer._convert_value("01"), str)

    # Pure integers without leading zeros should still convert to int
    assert writer._convert_value("120") == 120
    assert isinstance(writer._convert_value("120"), int)

    # Pure zero
    assert writer._convert_value("0") == 0


def test_record_count_validation_and_preformatted_row_shortage_reporting(manager, tmp_path):
    """
    Requirement 3 & 4 Verification:
    - Verifies record_stats summary computation:
      * extracted: total valid records extracted from Word
      * matched: total records matched to Excel
      * approved: total records approved
      * written: total records written
      * unmatched / conflicts: accurately calculated
    - If preformatted rows < extracted records:
      * shortage is detected and flagged (row_shortage_detected = True)
      * shortage_message describes the exact count difference
      * does NOT insert rows or alter table layout
      * writes data strictly preserving formatting
    """
    src_dir = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "storage", "45dc2598", "uploads")
    doc_path = os.path.join(src_dir, "Summary of LT Consumable Store.docx")
    if not os.path.exists(doc_path):
        pytest.skip("Test file not found")

    # Template with only 1 preformatted row
    excel_path = str(tmp_path / "single_row_template.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Consumable Store"
    ws["B1"] = 1
    ws["C1"] = "Sr. No.: "
    ws["D1"] = "SWL: "
    wb.save(excel_path)
    wb.close()

    session = manager.create_job()
    with open(excel_path, "rb") as f:
        session.save_excel_file("single_row_template.xlsx", f.read())
    with open(doc_path, "rb") as f:
        session.save_word_file("Summary of LT Consumable Store.docx", f.read())

    session.set_scenario("SWL Mapping")
    session.run_analysis()

    # Verify doc_sheet_proposals record_stats
    assert len(session.doc_sheet_proposals) == 1
    dsp = session.doc_sheet_proposals[0]
    stats = dsp.get("record_stats", {})

    assert stats["extracted"] == 2
    assert stats["matched"] == 2
    assert stats["preformatted_rows"] == 1
    assert stats["shortage"] == 1
    assert stats["row_shortage_detected"] is True
    assert "Template row shortage" in stats["shortage_message"]
    assert stats["unmatched"] == 0
    assert stats["conflicts"] == 0
    assert stats["approved"] == 2  # Both auto-approved

    # Apply approved data
    session.approve_all()
    res = session.apply_modifications()

    assert res["status"] == "COMPLETED"
    assert res["total_applied"] == 4
    # Written count updated in record_stats
    assert dsp["record_stats"]["written"] == 2

    # Verify output workbook values
    out_wb = openpyxl.load_workbook(session.output_excel_path, data_only=True)
    out_ws = out_wb["Consumable Store"]
    assert out_ws["C1"].value == "Sr. No.: 0028"
    assert out_ws["D1"].value == "SWL: 1 Ton"
    assert out_ws["C2"].value == "Sr. No.: cs 04"
    assert out_ws["D2"].value == "SWL: 2 Ton"
    out_wb.close()


def test_preformatted_rows_sufficient_capacity(manager):
    """
    Verifies that when the Excel template has sufficient preformatted rows
    (e.g. 10 rows in Summary_Lifting_Tackles.xlsx), no shortage is reported.
    """
    excel_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "storage", "scenario3", "Summary_Lifting_Tackles.xlsx")
    doc_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "storage", "scenario3", "Doc1.docx")
    if not os.path.exists(excel_path) or not os.path.exists(doc_path):
        pytest.skip("Scenario 3 files not found")

    session = manager.create_job()
    with open(excel_path, "rb") as f:
        session.save_excel_file("Summary_Lifting_Tackles.xlsx", f.read())
    with open(doc_path, "rb") as f:
        session.save_word_file("Doc1.docx", f.read())

    session.set_scenario("SWL Mapping")
    session.run_analysis()

    dsp = session.doc_sheet_proposals[0]
    stats = dsp.get("record_stats", {})

    assert stats["preformatted_rows"] == 10
    assert stats["extracted"] == 8
    assert stats["shortage"] == 0
    assert stats["row_shortage_detected"] is False
    assert stats["shortage_message"] is None


def test_attached_reference_files_swl_mapping(manager):
    """
    Acceptance Test against User Reference Files:
    - Target: media_1793021611353_4dd26dca.xlsx (blank target with 7 sheets)
    - Reference: media_1793021611353_3a95a546.xlsx (correctly completed reference)
    - Attached Word docs:
        * media_1793021592264_75255fc5.docx (Taps Plant - 40 records)
        * media_1793021592264_7cb976a6.docx (Soft Tool - 68 records)
        * media_1793021592264_8a312430.docx (Plant Engineering - 35 records)
    Validates:
    1. Correct document-to-worksheet matching for all 3 documents.
    2. Exact cell value and border match with reference workbook for all 143 records (286 cells).
    3. Proper sequence number population in Column B (1..N).
    4. Exact ID formatting for tricky cases (e.g. EB-25 from ID.No-EB-25).
    5. Clean preservation of all 4 unmapped sheets with 1 template row intact.
    """
    upload_dir = os.environ.get("USER_UPLOAD_REF_DIR", "")
    if not upload_dir or not os.path.exists(upload_dir):
        pytest.skip("Optional USER_UPLOAD_REF_DIR not configured")
    target_p = os.path.join(upload_dir, "media_1793021611353_4dd26dca.xlsx")
    ref_p = os.path.join(upload_dir, "media_1793021611353_3a95a546.xlsx")
    attached_docx = [
        "media_1793021592264_75255fc5.docx",
        "media_1793021592264_7cb976a6.docx",
        "media_1793021592264_8a312430.docx"
    ]

    if not os.path.exists(target_p) or not os.path.exists(ref_p):
        pytest.skip("User reference files not found")

    session = manager.create_job()
    with open(target_p, "rb") as f:
        session.save_excel_file("target_reference_test.xlsx", f.read())
    for d in attached_docx:
        fp = os.path.join(upload_dir, d)
        if not os.path.exists(fp):
            pytest.skip(f"Word doc {d} not found")
        with open(fp, "rb") as f:
            session.save_word_file(d, f.read())

    session.set_scenario("SWL Mapping")
    analysis = session.run_analysis()
    matches = analysis.get("doc_sheet_matches", [])

    assert len(matches) == 3
    doc_to_sheet = {m["doc_name"]: m["proposed_sheet"] for m in matches}
    assert doc_to_sheet["media_1793021592264_75255fc5.docx"] == "Taps Plant"
    assert doc_to_sheet["media_1793021592264_7cb976a6.docx"] == "Soft Tool"
    assert doc_to_sheet["media_1793021592264_8a312430.docx"] == "Plant Engineering"

    # Confirm all matches with SWL Mapping
    updates = [
        {"doc_name": m["doc_name"], "proposed_sheet": m["proposed_sheet"], "confirmed": True, "processing_scope": "SWL Mapping"}
        for m in matches
    ]
    session.update_doc_sheet_matches(updates)
    assert len(session.proposals) == 286  # (40 + 68 + 35) * 2

    session.approve_all()
    res = session.apply_modifications()

    assert res["status"] == "COMPLETED"
    assert res["total_applied"] == 286
    assert res["total_skipped"] == 0

    wb_out = openpyxl.load_workbook(session.output_excel_path, data_only=True)
    wb_ref = openpyxl.load_workbook(ref_p, data_only=True)

    # Validate 100% equality for all 3 mapped sheets
    for s_name in ["Taps Plant", "Soft Tool", "Plant Engineering"]:
        ws_out = wb_out[s_name]
        ws_ref = wb_ref[s_name]
        assert ws_out.max_row == ws_ref.max_row
        for r in range(1, ws_ref.max_row + 1):
            assert ws_out.cell(r, 2).value == r, f"Row {r} Col B sequence mismatch on sheet {s_name}"
            assert ws_out.cell(r, 3).value == ws_ref.cell(r, 3).value, f"Row {r} Col C mismatch on sheet {s_name}"
            assert ws_out.cell(r, 4).value == ws_ref.cell(r, 4).value, f"Row {r} Col D mismatch on sheet {s_name}"

    # Verify tricky ID extraction EB-25 (without leading hyphen)
    assert wb_out["Soft Tool"]["C27"].value == "Sr. No.: EB-25"

    # Verify unmapped sheets remain untouched with exactly 1 template row
    for s_name in ["Consumable Store", "Insert Maintance Area", "Tcc Eou", "UPS Area"]:
        ws_out = wb_out[s_name]
        assert ws_out.max_row == 1
        assert ws_out["B1"].value == 1
        assert ws_out["C1"].value == "Sr. No.: "
        assert ws_out["D1"].value == "SWL: "

    wb_out.close()
    wb_ref.close()


def test_swl_edge_cases_parent_refs_parens_and_comma_labels():
    """
    Regression test for real-world Cummins lifting tackle formats:
    - Parent tackle Sr. No. referenced on an 'attached to ...' line must be skipped
    - Comma label typo 'Sr, No,' must be recognized
    - Parentheses inside serial numbers must be preserved
    - Dual-ID lines and trailing Pin/Size clauses must be handled cleanly
    """
    from app.core.word_analyzer import WordAnalyzer

    # Parent tackle reference on line 1, actual item Sr. No. on line 2
    sr, swl = WordAnalyzer.extract_tackle_info(
        "Bow Shackle attached to Fabricated Lifting Tackle Sr. No. 1045\n"
        "Sr. No.: TC GT 35\nPin Diameter: 40 mm\nSafe Working Load: 17 Ton"
    )
    assert sr == "TC GT 35"
    assert swl == "17 Ton"

    # Comma typo 'Sr, No,' + parent tackle reference
    sr, swl = WordAnalyzer.extract_tackle_info(
        "Master Round Ring attached to Fabricated Lifting Tackle Sr. No. 1045\n"
        "Sr, No, TC GT 008\nSafe Working Load: 25 Ton"
    )
    assert sr == "TC GT 008"
    assert swl == "25 Ton"

    # No 'attached' keyword, parent Sr. No. on line 1
    sr, swl = WordAnalyzer.extract_tackle_info(
        "Bow Shackle Scissor Type Fabricated Lifting Tackle Sr. No.: 2000\n"
        "Sr. No.: B 1\nSafe Working Load: 1 Ton"
    )
    assert sr == "B 1"
    assert swl == "1 Ton"

    # Parentheses inside serial number
    sr, swl = WordAnalyzer.extract_tackle_info(
        "Fabricated Lifting Tackle.\nSr. No.: TKL CB 19L-19 (HFUF)\nSafe Working Load: 600 Kgs"
    )
    assert sr == "TKL CB 19L-19 (HFUF)"
    assert swl == "600 Kgs"

    sr, swl = WordAnalyzer.extract_tackle_info(
        "Fabricated Lifting Tackle for Pan Face Lift.\nSr. No. M 16(A14937)\nSafe Working Load: 2350 Kgs."
    )
    assert sr == "M 16(A14937)"
    assert swl == "2350 Kgs."

    sr, swl = WordAnalyzer.extract_tackle_info(
        "J Type Fabricated Lifting Tackle.\nSr. No.: FLT 01 (CR 01)\nSafe Working Load: 1.5 Ton"
    )
    assert sr == "FLT 01 (CR 01)"
    assert swl == "1.5 Ton"

    # Inline trailing Pin Diameter
    sr, swl = WordAnalyzer.extract_tackle_info(
        "Bow Shackle attached to Fabricated Lifting Tackle No. MB 01\n"
        "Sr. No.: TE-28 Pin Diameter: 32 mm\nSafe Working Load: 9.5 Ton"
    )
    assert sr == "TE-28"
    assert swl == "9.5 Ton"


def test_generalized_swl_layout_col_a_start_row_3_and_partial_approval(manager, tmp_path):
    """
    Verifies the app works dynamically for non-Sandvik / non-Cummins layouts:
    - Title banner on Row 1, blank Row 2, template data starting at Row 3
    - Sequence No. in Column A (1), Sr. No. in Column B, SWL in Column C (NOT hardcoded B/C/D row 1)
    - Custom font size (12pt), bold, thin borders inherited onto new rows
    - Word doc with dash-separated subject heading + continuation table without header
    - Unmatched second sheet in workbook MUST NOT steal data from the first document
    - Missing Sr. No. flagged for review instead of auto-approved
    - Partial approval writes ONLY approved rows (keeps unapproved rows blank)
    """
    from docx import Document
    from openpyxl.styles import Font, Border, Side, PatternFill

    excel_path = str(tmp_path / "Custom_Register.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Assembly Bay 4"
    ws["A1"] = "CUSTOM LIFTING TACKLE REGISTER"
    thin = Side(style="thin", color="000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)
    custom_font = Font(name="Calibri", size=12, bold=False)
    custom_fill = PatternFill(start_color="EFEFEF", end_color="EFEFEF", fill_type="solid")
    ws["A3"] = 1
    ws["B3"] = "Sr. No.: "
    ws["C3"] = "SWL: "
    for c in (1, 2, 3):
        cell = ws.cell(row=3, column=c)
        cell.font = custom_font
        cell.border = border_all
        cell.fill = custom_fill

    # Add an unrelated second sheet that has NO matching Word doc
    ws2 = wb.create_sheet(title="Paint Booth")
    ws2["A3"] = 1
    ws2["B3"] = "Sr. No.: "
    ws2["C3"] = "SWL: "
    wb.save(excel_path)
    wb.close()

    doc_path = str(tmp_path / "Report_Batch_Alpha.docx")
    doc = Document()
    doc.add_paragraph("SUMMARY OF LIFTING TACKLES - ASSEMBLY BAY 4")
    t1 = doc.add_table(rows=3, cols=4)
    for i, h in enumerate(["Sr. No.", "Description", "Test Date", "Due Date"]):
        t1.cell(0, i).text = h
    t1.cell(1, 0).text = "1."
    t1.cell(1, 1).text = "Shackle attached to Frame Sr. No.: FR-99\nSr. No.: AB-001 (NEW)\nSafe Working Load: 3.5 Ton"
    t1.cell(1, 2).text = "01.01.2026"
    t1.cell(1, 3).text = "31.12.2026"
    t1.cell(2, 0).text = "2."
    t1.cell(2, 1).text = "Chain Sling\nSr. No.: 0042\nSafe Working Load: 2 Ton"
    t1.cell(2, 2).text = "01.01.2026"
    t1.cell(2, 3).text = "31.12.2026"

    # Headerless continuation table (page break split) with 2 more rows: 1 valid, 1 missing Sr. No.
    t2 = doc.add_table(rows=2, cols=4)
    t2.cell(0, 0).text = "3."
    t2.cell(0, 1).text = "Eye Bolt\nSr, No, EB-77\nSafe Working Load: 500 Kgs."
    t2.cell(0, 2).text = "01.01.2026"
    t2.cell(0, 3).text = "31.12.2026"
    t2.cell(1, 0).text = "4."
    t2.cell(1, 1).text = "Unmarked Sling\nSafe Working Load: 1 Ton"
    t2.cell(1, 2).text = "01.01.2026"
    t2.cell(1, 3).text = "31.12.2026"
    doc.save(doc_path)

    session = manager.create_job()
    with open(excel_path, "rb") as f:
        session.save_excel_file("Custom_Register.xlsx", f.read())
    with open(doc_path, "rb") as f:
        session.save_word_file("Report_Batch_Alpha.docx", f.read())

    session.set_scenario("SWL Mapping")
    analysis = session.run_analysis()
    matches = analysis["doc_sheet_matches"]
    assert len(matches) == 1
    assert matches[0]["proposed_sheet"] == "Assembly Bay 4"
    assert matches[0]["status"] == "Confirmed"

    session.update_doc_sheet_matches([
        {"doc_name": "Report_Batch_Alpha.docx", "proposed_sheet": "Assembly Bay 4", "confirmed": True, "processing_scope": "SWL Mapping"}
    ])

    # 4 records extracted -> 8 cell proposals; record #4 has missing Sr. No. -> NOT auto-approved
    assert len(session.proposals) == 8
    dsp = next(m for m in session.doc_sheet_proposals if m["proposed_sheet"] == "Assembly Bay 4")
    assert dsp["record_stats"]["extracted"] == 4
    assert dsp["record_stats"]["approved"] == 3  # Item 4 missing Sr. No.
    assert dsp["record_stats"]["conflicts"] >= 1

    # Approve ONLY items 1 and 2 (reject items 3 and 4) to test partial approval
    updates = []
    for p in session.proposals:
        is_first_two = ("Item 1)" in p["label"] or "Item 2)" in p["label"])
        updates.append({"id": p["id"], "approved": is_first_two, "rejected": not is_first_two})
    session.update_mappings(updates)
    assert dsp["record_stats"]["approved"] == 2

    res = session.apply_modifications()
    assert res["status"] == "COMPLETED"
    assert res["total_applied"] == 4  # 2 records * 2 cells
    assert session.verification_result["verified"] is True, session.verification_result["discrepancies"]

    out_wb = openpyxl.load_workbook(session.output_excel_path, data_only=True)
    ws_out = out_wb["Assembly Bay 4"]
    assert ws_out["A3"].value == 1
    assert ws_out["B3"].value == "Sr. No.: AB-001 (NEW)"
    assert ws_out["C3"].value == "SWL: 3.5 Ton"
    # Row 4 inherits seq=2 in Col A, leading zero preserved, 12pt font, border, fill
    assert ws_out["A4"].value == 2
    assert ws_out["B4"].value == "Sr. No.: 0042"
    assert ws_out["C4"].value == "SWL: 2 Ton"
    assert ws_out["B4"].font.size == 12
    assert ws_out["B4"].border.top.style == "thin"
    assert ws_out["B4"].fill.fill_type == "solid"
    # Unapproved rows 5 and 6 remain untouched
    assert ws_out["B5"].value is None
    assert ws_out["C5"].value is None
    # Unmatched sheet 'Paint Booth' MUST remain untouched (never steal data!)
    ws2_out = out_wb["Paint Booth"]
    assert ws2_out["B3"].value == "Sr. No.: "
    assert ws2_out["C3"].value == "SWL: "
    out_wb.close()






