"""
Test Job Isolation Suite
Tests and asserts the 8 critical isolation scenarios required:
1. Upload and process a job, then start a new job: previous files do not appear in the upload workspace.
2. Previous document-to-worksheet mappings are not applied to the new job.
3. Previous extracted values are not proposed for the new job's workbook.
4. Backend processes only files listed in current job's manifest (untracked rogue files ignored).
5. Run two jobs concurrently with different files: complete separation of inputs, mappings, and outputs.
6. Output files generated from previous jobs are not automatically treated as input files for subsequent jobs.
7. New session / initial load starts with an empty workspace rather than restoring previous files.
8. A new job processes its own files from upload to download without relying on data from previous jobs.
"""

import os
import shutil
import tempfile
import concurrent.futures
import pytest
import openpyxl
from docx import Document

from app.job_manager import JobManager, JobSession


@pytest.fixture
def temp_job_manager():
    temp_dir = tempfile.mkdtemp(prefix="test_isolation_")
    manager = JobManager(temp_dir)
    yield manager
    shutil.rmtree(temp_dir, ignore_errors=True)


def create_sample_workbook(path: str, sheets_and_fields: dict):
    """Creates a structured form Excel workbook with label cells in Col A and target data cells in Col B."""
    wb = openpyxl.Workbook()
    first = True
    for sheet_name, field_list in sheets_and_fields.items():
        if first:
            ws = wb.active
            ws.title = sheet_name
            first = False
        else:
            ws = wb.create_sheet(title=sheet_name)
        for row_idx, (label, default_val) in enumerate(field_list, start=2):
            ws[f"A{row_idx}"] = f"{label}:"
            ws[f"B{row_idx}"] = default_val
    wb.save(path)


def create_sample_docx(path: str, title: str, key_values: dict):
    """Creates a Word document with table key-value pairs."""
    doc = Document()
    doc.add_heading(title, level=1)
    table = doc.add_table(rows=len(key_values), cols=2)
    for idx, (k, v) in enumerate(key_values.items()):
        table.cell(idx, 0).text = k
        table.cell(idx, 1).text = str(v)
    doc.save(path)


def test_scenario_1_upload_and_start_new_job(temp_job_manager):
    """
    Scenario 1: Upload and process a job, then start 'New Job'.
    Verify that previous files do not appear in the new upload workspace.
    """
    job1 = temp_job_manager.create_job()
    job1.load_samples("racks")
    job1.run_analysis()
    
    assert job1.excel_filename is not None
    assert len(job1.word_filenames) > 0
    assert len(job1.proposals) > 0

    # Start a brand new job
    job2 = temp_job_manager.create_job()
    
    # Verify Job 2 starts completely empty
    assert job2.excel_path is None
    assert job2.excel_filename is None
    assert job2.word_paths == []
    assert job2.word_filenames == []
    assert job2.proposals == []
    assert job2.doc_sheet_proposals == []
    assert job2.confirmed_doc_sheet_map == {}
    assert job2.manifest["excel_file"] is None
    assert job2.manifest["word_files"] == []
    assert len(os.listdir(job2.uploads_dir)) == 0


def test_scenario_2_previous_mappings_not_applied(temp_job_manager):
    """
    Scenario 2: Confirm that previous document-to-worksheet mappings are not applied to the new job.
    """
    job1 = temp_job_manager.create_job()
    job1.load_samples("scenario3")  # Summary_Lifting_Tackles.xlsx with Doc1 & Doc2
    res1 = job1.run_analysis()
    
    active_map1 = job1.confirmed_doc_sheet_map
    assert len(active_map1) > 0

    # Create job 2 with completely different domain files
    job2 = temp_job_manager.create_job()
    job2_excel = os.path.join(job2.uploads_dir, "Custom_Store_Inventory.xlsx")
    job2_word = os.path.join(job2.uploads_dir, "Inspection_Report_Site_A.docx")
    
    create_sample_workbook(job2_excel, {"Site_A": [("Equipment Name", ""), ("Serial Number", "")]})
    create_sample_docx(job2_word, "Site A Equipment Inspection", {"Equipment Name": "Crane 500", "Serial Number": "CR-500"})
    
    with open(job2_excel, "rb") as f:
        job2.save_excel_file("Custom_Store_Inventory.xlsx", f.read())
    with open(job2_word, "rb") as f:
        job2.save_word_file("Inspection_Report_Site_A.docx", f.read())

    # Pre-analysis: job2 has empty confirmed_doc_sheet_map
    assert job2.confirmed_doc_sheet_map == {}

    res2 = job2.run_analysis()
    # Confirm none of job1's doc mappings exist in job2
    for doc_name in active_map1.keys():
        assert doc_name not in job2.confirmed_doc_sheet_map
    assert "Inspection_Report_Site_A.docx" in job2.confirmed_doc_sheet_map
    assert job2.confirmed_doc_sheet_map["Inspection_Report_Site_A.docx"] == "Site_A"


def test_scenario_3_previous_extracted_values_not_proposed(temp_job_manager):
    """
    Scenario 3: Confirm that previous extracted values are not proposed for the new job's workbook.
    """
    job1 = temp_job_manager.create_job()
    j1_excel = os.path.join(job1.uploads_dir, "Job1_Template.xlsx")
    j1_word = os.path.join(job1.uploads_dir, "Job1_Doc.docx")
    create_sample_workbook(j1_excel, {"Summary": [("Serial No", ""), ("Rated Capacity", "")]})
    create_sample_docx(j1_word, "Job1 Header", {"Serial No": "SN-ALICE-01", "Rated Capacity": "2500 kg"})
    
    with open(j1_excel, "rb") as f:
        job1.save_excel_file("Job1_Template.xlsx", f.read())
    with open(j1_word, "rb") as f:
        job1.save_word_file("Job1_Doc.docx", f.read())
    job1.run_analysis()
    
    j1_values = {p["proposed_value"] for p in job1.proposals}
    assert "SN-ALICE-01" in j1_values
    assert "2500 kg" in j1_values

    # Job 2 with different serial number and load
    job2 = temp_job_manager.create_job()
    j2_excel = os.path.join(job2.uploads_dir, "Job2_Template.xlsx")
    j2_word = os.path.join(job2.uploads_dir, "Job2_Doc.docx")
    create_sample_workbook(j2_excel, {"Summary": [("Serial No", ""), ("Rated Capacity", "")]})
    create_sample_docx(j2_word, "Job2 Header", {"Serial No": "SN-BOB-02", "Rated Capacity": "8000 kg"})

    with open(j2_excel, "rb") as f:
        job2.save_excel_file("Job2_Template.xlsx", f.read())
    with open(j2_word, "rb") as f:
        job2.save_word_file("Job2_Doc.docx", f.read())
    job2.run_analysis()

    j2_values = {p["proposed_value"] for p in job2.proposals}
    assert "SN-BOB-02" in j2_values
    assert "8000 kg" in j2_values
    # Zero bleed-over of job1 values
    assert "SN-ALICE-01" not in j2_values
    assert "2500 kg" not in j2_values


def test_scenario_4_processes_only_manifest_files(temp_job_manager):
    """
    Scenario 4: Verify that the backend processes only files listed in current job's manifest,
    ignoring untracked/rogue files present in the uploads directory.
    """
    job = temp_job_manager.create_job()
    excel_path = os.path.join(job.uploads_dir, "Template.xlsx")
    legit_word = os.path.join(job.uploads_dir, "Legit_Report.docx")
    rogue_word = os.path.join(job.uploads_dir, "Rogue_Secret_Report.docx")

    create_sample_workbook(excel_path, {"Sheet1": [("Sr. No.", ""), ("Safe Working Load", "")]})
    create_sample_docx(legit_word, "Legit Doc", {"Sr. No.": "LEGIT-01", "Safe Working Load": "5 Ton"})
    create_sample_docx(rogue_word, "Rogue Doc", {"Sr. No.": "ROGUE-99", "Safe Working Load": "99 Ton"})

    # Save only Template.xlsx and Legit_Report.docx via manifest API
    with open(excel_path, "rb") as f:
        job.save_excel_file("Template.xlsx", f.read())
    with open(legit_word, "rb") as f:
        job.save_word_file("Legit_Report.docx", f.read())

    # Rogue file sits on disk in uploads_dir but is NOT in manifest
    assert os.path.exists(rogue_word)
    assert not any(w["stored_filename"] == "Rogue_Secret_Report.docx" for w in job.manifest["word_files"])

    res = job.run_analysis()

    # Verify rogue file was NOT analyzed or proposed
    analyzed_doc_names = [wa["file_name"] for wa in job.word_analyses]
    assert "Legit_Report.docx" in analyzed_doc_names
    assert "Rogue_Secret_Report.docx" not in analyzed_doc_names

    proposed_values = [p["proposed_value"] for p in job.proposals]
    assert "LEGIT-01" in proposed_values
    assert "ROGUE-99" not in proposed_values


def test_scenario_5_concurrent_jobs_isolation(temp_job_manager):
    """
    Scenario 5: Run two jobs concurrently with different files.
    Confirm complete separation of inputs, mappings, and outputs.
    """
    job_a = temp_job_manager.create_job()
    job_b = temp_job_manager.create_job()

    # Setup Job A
    ja_excel = os.path.join(job_a.uploads_dir, "JobA_Workbook.xlsx")
    ja_word = os.path.join(job_a.uploads_dir, "JobA_Inspection.docx")
    create_sample_workbook(ja_excel, {"Alpha": [("Sr. No.", ""), ("Safe Working Load", "")]})
    create_sample_docx(ja_word, "Alpha Facility", {"Sr. No.": "ALPHA-1", "Safe Working Load": "15 Ton"})
    with open(ja_excel, "rb") as f:
        job_a.save_excel_file("JobA_Workbook.xlsx", f.read())
    with open(ja_word, "rb") as f:
        job_a.save_word_file("JobA_Inspection.docx", f.read())

    # Setup Job B
    jb_excel = os.path.join(job_b.uploads_dir, "JobB_Workbook.xlsx")
    jb_word = os.path.join(job_b.uploads_dir, "JobB_Inspection.docx")
    create_sample_workbook(jb_excel, {"Beta": [("Sr. No.", ""), ("Safe Working Load", "")]})
    create_sample_docx(jb_word, "Beta Facility", {"Sr. No.": "BETA-2", "Safe Working Load": "35 Ton"})
    with open(jb_excel, "rb") as f:
        job_b.save_excel_file("JobB_Workbook.xlsx", f.read())
    with open(jb_word, "rb") as f:
        job_b.save_word_file("JobB_Inspection.docx", f.read())

    def run_full_pipeline(job):
        job.run_analysis()
        for p in job.proposals:
            p["approved"] = True
        return job.apply_modifications()

    with concurrent.futures.ThreadPoolExecutor(max_workers=2) as executor:
        future_a = executor.submit(run_full_pipeline, job_a)
        future_b = executor.submit(run_full_pipeline, job_b)
        res_a = future_a.result()
        res_b = future_b.result()

    assert res_a["status"] == "COMPLETED"
    assert res_b["status"] == "COMPLETED"

    # Verify Job A output contains only Job A data
    wb_a = openpyxl.load_workbook(job_a.output_excel_path)
    assert "Alpha" in wb_a.sheetnames
    assert "Beta" not in wb_a.sheetnames
    assert wb_a["Alpha"]["B2"].value == "ALPHA-1"
    assert wb_a["Alpha"]["B3"].value == "15 Ton"

    # Verify Job B output contains only Job B data
    wb_b = openpyxl.load_workbook(job_b.output_excel_path)
    assert "Beta" in wb_b.sheetnames
    assert "Alpha" not in wb_b.sheetnames
    assert wb_b["Beta"]["B2"].value == "BETA-2"
    assert wb_b["Beta"]["B3"].value == "35 Ton"


def test_scenario_6_output_file_not_treated_as_input(temp_job_manager):
    """
    Scenario 6: Verify that an output file generated from a previous job
    is not automatically treated as an input file for a subsequent job.
    """
    job1 = temp_job_manager.create_job()
    job1.load_samples("racks")
    job1.run_analysis()
    for p in job1.proposals:
        p["approved"] = True
    job1.apply_modifications()

    assert job1.output_excel_path is not None
    assert os.path.exists(job1.output_excel_path)

    # Job 2 is initialized
    job2 = temp_job_manager.create_job()

    # Job 2 should not have job1's output file in its manifest or uploads
    assert job2.manifest["excel_file"] is None
    assert not os.path.exists(os.path.join(job2.uploads_dir, job1.output_excel_filename))

    # Even if someone attempts to manually set excel_path pointing to job1's output directory,
    # run_analysis must reject it with PermissionError because it is outside uploads_dir
    job2.manifest["excel_file"] = {
        "original_filename": job1.output_excel_filename,
        "stored_filename": job1.output_excel_filename,
        "stored_path": job1.output_excel_path,
        "sha256": "fake",
        "file_size": 100
    }
    with pytest.raises(PermissionError) as exc_info:
        job2.run_analysis()
    assert "Access denied" in str(exc_info.value)


def test_scenario_7_new_session_initializes_empty_workspace(temp_job_manager):
    """
    Scenario 7: Open a new session or reload the browser.
    Confirm that the application starts with an empty workspace rather than restoring previous files.
    """
    # Simulate first job
    job1 = temp_job_manager.create_job()
    job1.load_samples("smc")
    job1.run_analysis()

    # Simulate fresh new session
    fresh_job = temp_job_manager.create_job()
    summary = fresh_job.to_summary_dict()

    assert summary["status"] == "CREATED"
    assert summary["excel_filename"] is None
    assert summary["word_count"] == 0
    assert summary["word_filenames"] == []
    assert summary["total_proposals"] == 0
    assert summary["approved_count"] == 0
    assert summary["verified"] is False

    # Resetting fresh job keeps it strictly empty
    fresh_job.reset()
    assert fresh_job.status == "CREATED"
    assert fresh_job.excel_path is None
    assert fresh_job.word_paths == []


def test_scenario_8_independent_processing_without_prior_jobs(temp_job_manager):
    """
    Scenario 8: Verify that a new job can successfully process its own files
    from upload to download without relying on data from any previous job,
    even if the previous job is completely purged from disk.
    """
    # 1. Job 1 created and completed
    job1 = temp_job_manager.create_job()
    job1.load_samples("scenario3")
    job1.run_analysis()
    for p in job1.proposals:
        p["approved"] = True
    job1.apply_modifications()

    # 2. Job 2 created with its own files
    job2 = temp_job_manager.create_job()
    j2_excel = os.path.join(job2.uploads_dir, "Autonomous_Job2_Template.xlsx")
    j2_word = os.path.join(job2.uploads_dir, "Autonomous_Job2_Doc.docx")
    create_sample_workbook(j2_excel, {"Inspection": [("Serial No", ""), ("Maximum Load", "")]})
    create_sample_docx(j2_word, "Inspection Summary", {"Serial No": "FLT-009", "Maximum Load": "3.5 Ton"})

    with open(j2_excel, "rb") as f:
        job2.save_excel_file("Autonomous_Job2_Template.xlsx", f.read())
    with open(j2_word, "rb") as f:
        job2.save_word_file("Autonomous_Job2_Doc.docx", f.read())

    # 3. Purge Job 1 completely from disk and memory
    temp_job_manager.delete_job(job1.job_id, purge_disk=True)
    assert not os.path.exists(job1.job_dir)
    assert temp_job_manager.get_job(job1.job_id) is None

    # 4. Run Job 2 to completion
    res = job2.run_analysis()
    assert len(job2.proposals) > 0
    for p in job2.proposals:
        p["approved"] = True
    apply_res = job2.apply_modifications()

    assert apply_res["status"] == "COMPLETED"
    assert os.path.exists(job2.output_excel_path)
    assert os.path.exists(job2.audit_csv_path)
    assert os.path.exists(job2.audit_excel_path)

    # Validate output
    wb = openpyxl.load_workbook(job2.output_excel_path)
    assert "Inspection" in wb.sheetnames
    assert wb["Inspection"]["B2"].value == "FLT-009"
    assert wb["Inspection"]["B3"].value == "3.5 Ton"
