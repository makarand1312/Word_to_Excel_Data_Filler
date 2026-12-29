"""
Tornado Web Server for Intelligent Excel-Word Data Extraction & Auto-Fill Platform
Provides REST API endpoints for uploading, analyzing, reviewing mappings,
applying modifications, downloading results, and serving the responsive Web UI.
"""

import os
import sys
import json
import logging

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

import tornado.ioloop
import tornado.web
from app.job_manager import JobManager

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
STORAGE_DIR = os.path.join(BASE_DIR, "storage")
STATIC_DIR = os.path.join(BASE_DIR, "web", "static")
WEB_DIR = os.path.join(BASE_DIR, "web")

job_manager = JobManager(STORAGE_DIR)


class BaseHandler(tornado.web.RequestHandler):
    """Base request handler with CORS support and JSON response helpers."""

    def set_default_headers(self):
        self.set_header("Access-Control-Allow-Origin", "*")
        self.set_header("Access-Control-Allow-Methods", "GET, POST, PUT, DELETE, OPTIONS")
        self.set_header("Access-Control-Allow-Headers", "Content-Type, Authorization, X-Requested-With")

    def options(self, *args, **kwargs):
        self.set_status(204)
        self.finish()

    def write_json(self, data: dict, status: int = 200):
        self.set_status(status)
        self.set_header("Content-Type", "application/json")
        self.finish(json.dumps(data, default=str))

    def write_error_json(self, message: str, status: int = 400):
        self.set_status(status)
        self.set_header("Content-Type", "application/json")
        self.finish(json.dumps({"error": message, "success": False}))


class StatusHandler(BaseHandler):
    def get(self):
        self.write_json({
            "service": "Intelligent Excel-Word Auto-Fill Platform",
            "status": "online",
            "active_jobs_count": len(job_manager.jobs)
        })


class JobListHandler(BaseHandler):
    def get(self):
        jobs = job_manager.list_jobs()
        self.write_json({"jobs": jobs})

    def post(self):
        session = job_manager.create_job()
        self.write_json({"job_id": session.job_id, "status": session.status})


class ResetJobHandler(BaseHandler):
    """Resets all uploaded files, intermediate mappings, and proposals for a job session."""
    def post(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)
        session.reset()
        self.write_json({
            "success": True,
            "job_id": job_id,
            "message": "Job workspace reset successfully",
            "manifest": session.get_manifest()
        })


class ManifestHandler(BaseHandler):
    """Returns the strict file manifest and isolation metadata for a job session."""
    def get(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)
        self.write_json({
            "success": True,
            "job_id": job_id,
            "manifest": session.get_manifest()
        })


class DeleteWordFileHandler(BaseHandler):
    """Deletes an uploaded Word file from the job's manifest and upload workspace."""
    def delete(self, job_id: str, filename: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)
        session.remove_word_file(filename)
        self.write_json({
            "success": True,
            "job_id": job_id,
            "removed_filename": filename,
            "remaining_word_files": session.word_filenames
        })


class UploadExcelHandler(BaseHandler):
    def post(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)

        files = self.request.files.get("excel_file")
        if not files or len(files) == 0:
            return self.write_error_json("No Excel file uploaded in form field 'excel_file'")

        upload = files[0]
        filename = upload["filename"]
        if not (filename.lower().endswith(".xlsx") or filename.lower().endswith(".xlsm")):
            return self.write_error_json("Only .xlsx and .xlsm files are supported")

        dest = session.save_excel_file(filename, upload["body"])
        self.write_json({
            "success": True,
            "filename": filename,
            "job_id": job_id,
            "status": session.status
        })


class UploadWordHandler(BaseHandler):
    def post(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)

        files = self.request.files.get("word_files")
        if not files or len(files) == 0:
            return self.write_error_json("No Word files uploaded in form field 'word_files'")

        saved_names = []
        for upload in files:
            filename = upload["filename"]
            if filename.lower().endswith(".docx"):
                session.save_word_file(filename, upload["body"])
                saved_names.append(filename)

        self.write_json({
            "success": True,
            "saved_count": len(saved_names),
            "filenames": saved_names,
            "total_word_files": len(session.word_filenames),
            "job_id": job_id
        })


class LoadSampleHandler(BaseHandler):
    def post(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            session = job_manager.create_job()
            job_id = session.job_id

        dataset = self.get_argument("dataset", "swl_mapping")
        res = session.load_samples(dataset=dataset)
        self.write_json({
            "success": True,
            "job_id": job_id,
            "dataset": dataset,
            "excel_filename": res["excel_filename"],
            "word_filenames": res["word_filenames"]
        })


class AnalyzeHandler(BaseHandler):
    def post(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)

        try:
            analysis_result = session.run_analysis()
            self.write_json({
                "success": True,
                "job_id": job_id,
                "analysis": analysis_result
            })
        except Exception as e:
            logging.exception("Analysis error")
            self.write_error_json(str(e), 500)


class ScenarioHandler(BaseHandler):
    """Handles getting and updating the processing scenario (SWL Mapping only)."""
    def get(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)
        self.write_json({
            "success": True,
            "job_id": job_id,
            "scenario_name": session.scenario_name,
            "sheet_processing_scopes": session.sheet_processing_scopes
        })

    def put(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)
        try:
            body = json.loads(self.request.body.decode("utf-8"))
            scenario = body.get("scenario_name") or body.get("scenario")
            if scenario != "SWL Mapping":
                return self.write_error_json(
                    f"Invalid scenario '{scenario}'. Only 'SWL Mapping' is supported.",
                    400
                )
            session.set_scenario(scenario)
            self.write_json({
                "success": True,
                "job_id": job_id,
                "scenario_name": session.scenario_name,
                "sheet_processing_scopes": session.sheet_processing_scopes,
                "total_proposals": len(session.proposals)
            })
        except Exception as e:
            self.write_error_json(str(e), 400)


class DocSheetMatchesHandler(BaseHandler):
    """Stage A: Handles document-to-worksheet review, approval, and reassignment."""

    def get(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)

        self.write_json({
            "job_id": job_id,
            "scenario_name": session.scenario_name,
            "doc_sheet_confirmed": session.doc_sheet_confirmed,
            "doc_sheet_matches": session.doc_sheet_proposals,
            "active_doc_sheet_map": session.confirmed_doc_sheet_map,
            "sheet_processing_scopes": session.sheet_processing_scopes
        })

    def put(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)

        try:
            body = json.loads(self.request.body.decode("utf-8"))
            updates = body.get("updates", [])
            confirmed = body.get("confirmed", None)
            analysis = session.update_doc_sheet_matches(updates, confirmed=confirmed)
            self.write_json({
                "success": True,
                "job_id": job_id,
                "scenario_name": session.scenario_name,
                "doc_sheet_confirmed": session.doc_sheet_confirmed,
                "doc_sheet_matches": session.doc_sheet_proposals,
                "active_doc_sheet_map": session.confirmed_doc_sheet_map,
                "sheet_processing_scopes": session.sheet_processing_scopes,
                "unmatched_documents": analysis.get("unmatched_documents", []),
                "unmatched_worksheets": analysis.get("unmatched_worksheets", []),
                "uncertain_matches": analysis.get("uncertain_matches", []),
                "proposals": session.proposals,
                "summary": analysis.get("summary", {})
            })
        except Exception as e:
            self.write_error_json(str(e), 400)


class MappingsHandler(BaseHandler):
    def get(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)

        self.write_json({
            "job_id": job_id,
            "proposals": session.proposals,
            "conflicts": session.conflicts,
            "unmatched_fields": session.unmatched_fields
        })

    def put(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)

        try:
            body = json.loads(self.request.body.decode("utf-8"))
            updates = body.get("updates", [])
            updated_proposals = session.update_mappings(updates)
            self.write_json({
                "success": True,
                "job_id": job_id,
                "proposals": updated_proposals,
                "approved_count": sum(1 for p in updated_proposals if p.get("approved"))
            })
        except Exception as e:
            self.write_error_json(str(e), 400)


class ApplyHandler(BaseHandler):
    def post(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            logging.warning(f"[ApplyHandler] Job ID not found: {job_id}")
            return self.write_error_json("Job not found", 404)

        payload = None
        if self.request.body:
            try:
                payload = json.loads(self.request.body.decode("utf-8"))
                logging.info(
                    f"[ApplyHandler] Job ID: {job_id} - Received apply request with payload. "
                    f"frontend_approved_count: {payload.get('frontend_approved_count')}, "
                    f"approved_ids: {len(payload.get('approved_ids', []))}, "
                    f"mappings: {len(payload.get('mappings', []))}"
                )
            except Exception as e:
                logging.warning(f"[ApplyHandler] Job ID: {job_id} - Could not parse JSON body: {e}")

        try:
            result = session.apply_modifications(apply_payload=payload)
            logging.info(
                f"[ApplyHandler] Job ID: {job_id} - Modifications successfully applied: "
                f"total_applied={result.get('total_applied')}, total_skipped={result.get('total_skipped', 0)}"
            )
            self.write_json({
                "success": True,
                "job_id": job_id,
                "result": result
            })
        except ValueError as ve:
            logging.warning(f"[ApplyHandler] Job ID: {job_id} - Validation error: {ve}")
            self.write_error_json(str(ve), 400)
        except Exception as e:
            logging.exception(f"[ApplyHandler] Job ID: {job_id} - Unexpected error applying modifications")
            self.write_error_json(str(e), 500)


class DownloadExcelHandler(BaseHandler):
    def get(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session or not session.output_excel_path or not os.path.exists(session.output_excel_path):
            return self.write_error_json("Output Excel workbook not found", 404)

        self.set_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.set_header("Content-Disposition", f'attachment; filename="{session.output_excel_filename}"')

        with open(session.output_excel_path, "rb") as f:
            self.write(f.read())
        self.finish()


class DownloadAuditHandler(BaseHandler):
    def get(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)

        fmt = self.get_argument("format", "excel").lower()
        if fmt == "csv":
            path = session.audit_csv_path
            mime = "text/csv"
        else:
            path = session.audit_excel_path
            mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

        if not path or not os.path.exists(path):
            return self.write_error_json("Audit report not found", 404)

        filename = os.path.basename(path)
        self.set_header("Content-Type", mime)
        self.set_header("Content-Disposition", f'attachment; filename="{filename}"')

        with open(path, "rb") as f:
            self.write(f.read())
        self.finish()


class AuditDataHandler(BaseHandler):
    def get(self, job_id: str):
        session = job_manager.get_job(job_id)
        if not session:
            return self.write_error_json("Job not found", 404)

        self.write_json({
            "job_id": job_id,
            "scenario_name": session.scenario_name,
            "sheet_processing_scopes": session.sheet_processing_scopes,
            "verification": session.verification_result,
            "mappings": session.proposals,
            "conflicts": session.conflicts,
            "unmatched_fields": session.unmatched_fields,
            "excel_filename": session.excel_filename,
            "output_excel_filename": session.output_excel_filename,
            "word_filenames": session.word_filenames
        })


class MainUIHandler(tornado.web.RequestHandler):
    def get(self):
        index_path = os.path.join(WEB_DIR, "index.html")
        if os.path.exists(index_path):
            with open(index_path, "r", encoding="utf-8") as f:
                self.write(f.read())
        else:
            self.write("UI template loading...")


def make_app():
    return tornado.web.Application([
        (r"/", MainUIHandler),
        (r"/api/status", StatusHandler),
        (r"/api/jobs", JobListHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/reset", ResetJobHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/manifest", ManifestHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/scenario", ScenarioHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/word-files/(?P<filename>[^/]+)", DeleteWordFileHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/upload-excel", UploadExcelHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/upload-word", UploadWordHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/load-sample", LoadSampleHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/analyze", AnalyzeHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/doc-sheet-matches", DocSheetMatchesHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/mappings", MappingsHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/apply", ApplyHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/download-excel", DownloadExcelHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/download-audit", DownloadAuditHandler),
        (r"/api/jobs/(?P<job_id>[^/]+)/audit-data", AuditDataHandler),
        (r"/static/(.*)", tornado.web.StaticFileHandler, {"path": STATIC_DIR}),
    ], debug=False)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8080))
    host = os.environ.get("HOST", "0.0.0.0" if "PORT" in os.environ else "127.0.0.1")
    app = make_app()
    app.listen(port, address=host)
    logging.info(f"Server started on http://{host}:{port}")
    tornado.ioloop.IOLoop.current().start()
