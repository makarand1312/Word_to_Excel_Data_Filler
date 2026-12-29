import os
import shutil
import tempfile
import pytest
import openpyxl

from app.job_manager import JobManager
from app.core.matcher import DocumentMatcher


@pytest.fixture
def temp_job_manager():
    temp_dir = tempfile.mkdtemp(prefix="test_swl_only_")
    jm = JobManager(temp_dir)
    yield jm
    shutil.rmtree(temp_dir, ignore_errors=True)


def test_only_swl_mapping_mode_is_supported(temp_job_manager):
    """Verify Description Mapping and Multi-Sheet Mapping are fully removed."""
    session = temp_job_manager.create_job()
    assert session.scenario_name == "SWL Mapping"

    session.set_scenario("SWL Mapping")
    assert session.scenario_name == "SWL Mapping"

    with pytest.raises(ValueError, match="Only 'SWL Mapping' is supported"):
        session.set_scenario("Description Mapping")

    with pytest.raises(ValueError, match="Only 'SWL Mapping' is supported"):
        session.set_scenario("Multi-Sheet Mapping")


def test_swl_mapping_populates_only_sr_no_and_swl(temp_job_manager):
    """SWL Mapping strictly populates only Sr. No. and SWL fields across matched worksheets."""
    session = temp_job_manager.create_job()
    data = session.load_samples("swl_mapping")
    assert data["scenario_name"] == "SWL Mapping"

    analysis_res = session.run_analysis()
    proposals = analysis_res["proposals"]
    assert len(proposals) > 0

    for p in proposals:
        assert DocumentMatcher.is_swl_or_sr_field(p["label"]), (
            f"Non-SWL field '{p['label']}' found in SWL Mapping!"
        )
        assert p.get("processing_scope") == "SWL Mapping"

    for m in analysis_res["doc_sheet_matches"]:
        assert m.get("processing_scope") == "SWL Mapping"
        assert m.get("available_scopes") == ["SWL Mapping"]

    session.approve_all()
    apply_res = session.apply_modifications()
    assert apply_res["status"] == "COMPLETED"
    assert apply_res["verification"]["verified"] is True

    wb_out = openpyxl.load_workbook(session.output_excel_path)
    assert len(wb_out.sheetnames) >= 2
    wb_out.close()


def test_override_scope_ignored_and_stays_swl_mapping(temp_job_manager):
    """Attempting to pass Description Mapping in doc-sheet updates keeps SWL Mapping."""
    session = temp_job_manager.create_job()
    session.load_samples("swl_mapping")
    analysis_res = session.run_analysis()
    matches = analysis_res["doc_sheet_matches"]
    assert len(matches) >= 2

    updates = [
        {"doc_name": m["doc_name"], "proposed_sheet": m["proposed_sheet"], "processing_scope": "Description Mapping"}
        for m in matches
    ]
    res = session.update_doc_sheet_matches(updates)
    for m in res["doc_sheet_matches"]:
        assert m["processing_scope"] == "SWL Mapping"
    for p in res["proposals"]:
        assert p["processing_scope"] == "SWL Mapping"
        assert DocumentMatcher.is_swl_or_sr_field(p["label"])
