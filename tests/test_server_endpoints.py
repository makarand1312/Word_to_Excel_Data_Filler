"""
API Handler Unit Tests
Tests Tornado server handlers and dispatch logic directly without external socket binding.
"""

import json
import pytest
from app.job_manager import JobManager
from app.server import make_app


def test_job_manager_endpoints_workflow(tmp_path):
    """Tests the exact same operations performed by the server handlers."""
    storage_dir = str(tmp_path / "server_test")
    manager = JobManager(storage_dir)

    # 1. Create Job
    session = manager.create_job()
    assert session.job_id is not None
    assert session.status == "CREATED"

    # 2. Load Samples
    load_res = session.load_samples()
    assert "excel_filename" in load_res
    assert len(load_res["word_filenames"]) >= 1
    assert session.status == "UPLOADED"

    # 3. Analyze
    analysis = session.run_analysis()
    assert session.status == "ANALYZED"
    assert len(analysis["proposals"]) > 0
    assert len(analysis["word_analyses"]) >= 1
    assert len(analysis["excel_analysis"]["sheets"]) >= 1

    # 4. Updates / Approvals
    proposals = session.proposals
    updates = [{"id": p["id"], "approved": True} for p in proposals if p["confidence_tier"] == "high"]
    updated_proposals = session.update_mappings(updates)
    approved_count = sum(1 for p in updated_proposals if p.get("approved"))
    assert approved_count == len(updates)

    # 5. Apply Modifications
    apply_res = session.apply_modifications()
    assert apply_res["status"] == "COMPLETED"
    assert session.status == "APPLIED"
    assert session.verification_result["verified"] is True
    assert apply_res["total_applied"] > 0

    # 6. Verify Output Files Exist
    assert session.output_excel_path is not None
    assert session.audit_csv_path is not None
    assert session.audit_excel_path is not None

    # 7. Check Manifest
    manifest = session.get_manifest()
    assert manifest["status"] == "APPLIED"
    assert manifest["excel_file"] is not None
    assert len(manifest["word_files"]) >= 1
    assert len(manifest["output_files"]) == 3

    # 8. Reset Workspace
    session.reset()
    assert session.status == "CREATED"
    assert session.excel_path is None
    assert session.word_paths == []
    reset_manifest = session.get_manifest()
    assert reset_manifest["status"] == "CREATED"
    assert reset_manifest["excel_file"] is None
    assert reset_manifest["word_files"] == []


def test_tornado_app_routes():
    """Verifies that the Tornado application initializes with all required endpoints."""
    app = make_app()
    route_paths = [spec.matcher._path for spec in app.wildcard_router.rules]
    
    assert "/" in route_paths
    assert "/api/status" in route_paths
    assert "/api/jobs" in route_paths
    assert any("reset" in p for p in route_paths)
    assert any("manifest" in p for p in route_paths)
    assert any("word-files" in p for p in route_paths)
    assert any("upload-excel" in p for p in route_paths)
    assert any("upload-word" in p for p in route_paths)
    assert any("load-sample" in p for p in route_paths)
    assert any("analyze" in p for p in route_paths)
    assert any("doc-sheet-matches" in p for p in route_paths)
    assert any("mappings" in p for p in route_paths)
    assert any("apply" in p for p in route_paths)
    assert any("download-excel" in p for p in route_paths)
    assert any("download-audit" in p for p in route_paths)
    assert any("audit-data" in p for p in route_paths)


def test_apply_handler_sync_and_validation():
    """Tests the ApplyHandler workflow with approval synchronization payload and validation."""
    from app.server import job_manager
    session = job_manager.create_job()
    session.load_samples("multi_sheet_mapping")
    session.run_analysis()

    # 1. Unapproved - should raise error if applied
    for p in session.proposals:
        p["approved"] = False

    with pytest.raises(ValueError) as exc:
        session.apply_modifications()
    assert "No mappings have been approved" in str(exc.value)

    # 2. Approved via payload to apply_modifications
    target = session.proposals[:6]
    payload = {
        "frontend_approved_count": 6,
        "approved_ids": [p["id"] for p in target],
        "mappings": [
            {
                "id": p["id"],
                "sheet": p["sheet"],
                "cell": p["cell"],
                "label": p["label"],
                "proposed_value": p["proposed_value"],
                "approved": True,
                "status": "Approved"
            }
            for p in target
        ]
    }
    res = session.apply_modifications(apply_payload=payload)
    assert res["status"] == "COMPLETED"
    assert res["total_applied"] == 6
    assert session.verification_result["verified"] is True
