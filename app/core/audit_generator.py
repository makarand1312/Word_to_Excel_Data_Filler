"""
Audit Generator Module
Generates comprehensive change tracking reports and audit trails in CSV and Excel formats.
Documents original vs new values, source provenance, match confidence,
unmatched fields, conflicts, and integrity check results.
"""

import os
import csv
from datetime import datetime
from typing import Dict, List, Any
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter


class AuditGenerator:
    """Generates detailed change reports and audit workbooks."""

    def __init__(self, job_metadata: Dict[str, Any], mappings: List[Dict[str, Any]],
                 conflicts: List[Dict[str, Any]], unmatched: List[Dict[str, Any]],
                 verification_result: Dict[str, Any]):
        self.job_metadata = job_metadata
        self.mappings = mappings
        self.conflicts = conflicts
        self.unmatched = unmatched
        self.verification = verification_result

    def generate_csv(self, output_csv_path: str) -> str:
        """Writes audit report to CSV file."""
        os.makedirs(os.path.dirname(os.path.abspath(output_csv_path)), exist_ok=True)

        with open(output_csv_path, mode="w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)

            # Metadata header
            writer.writerow(["=== EXCEL-WORD DATA EXTRACTION & FILL AUDIT REPORT ==="])
            writer.writerow(["Generated Timestamp", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
            writer.writerow(["Processing Scenario", self.job_metadata.get("scenario", "SWL Mapping")])
            writer.writerow(["Original Excel Workbook", self.job_metadata.get("original_excel")])
            writer.writerow(["Output Excel Workbook", self.job_metadata.get("output_excel")])
            writer.writerow(["Word Documents Processed", ", ".join(self.job_metadata.get("word_docs", []))])
            writer.writerow(["Integrity Verification", self.verification.get("status", "NOT_RUN")])
            writer.writerow([])

            # Mappings table
            writer.writerow([
                "Worksheet", "Target Cell", "Field Label", "Previous Value",
                "New Filled Value", "Source Word Document", "Source Location",
                "Matching Method", "Confidence Score", "Status", "Formula Cell?"
            ])

            for m in self.mappings:
                writer.writerow([
                    m.get("sheet"),
                    m.get("cell"),
                    m.get("label"),
                    m.get("current_value"),
                    m.get("proposed_value"),
                    m.get("source_doc"),
                    m.get("source_location"),
                    m.get("method"),
                    f"{m.get('confidence')}%",
                    m.get("status"),
                    "YES" if m.get("is_formula") else "NO"
                ])

            # Unmatched fields section
            if self.unmatched:
                writer.writerow([])
                writer.writerow(["=== UNMATCHED EXCEL FIELDS ==="])
                writer.writerow(["Worksheet", "Cell", "Field Label", "Current Value"])
                for u in self.unmatched:
                    writer.writerow([
                        u.get("sheet"),
                        u.get("cell"),
                        u.get("label"),
                        u.get("current_value")
                    ])

            # Conflicts section
            if self.conflicts:
                writer.writerow([])
                writer.writerow(["=== CONFLICTING WORD VALUES DETECTED ==="])
                writer.writerow(["Worksheet", "Cell", "Field Label", "Conflicting Sources & Values"])
                for c in self.conflicts:
                    conf_text = "; ".join(f"{x['doc_name']} => {x['value']}" for x in c.get("conflicting_values", []))
                    writer.writerow([
                        c.get("sheet"),
                        c.get("cell"),
                        c.get("label"),
                        conf_text
                    ])

        return output_csv_path

    def generate_excel(self, output_excel_path: str) -> str:
        """Generates a polished, professional multi-tab audit workbook."""
        os.makedirs(os.path.dirname(os.path.abspath(output_excel_path)), exist_ok=True)

        wb = openpyxl.Workbook()
        
        # Styles
        header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        title_font = Font(name="Calibri", size=14, bold=True, color="0F172A")
        sub_font = Font(name="Calibri", size=10, italic=True, color="475569")
        thin_border = Border(
            left=Side(style="thin", color="CBD5E1"),
            right=Side(style="thin", color="CBD5E1"),
            top=Side(style="thin", color="CBD5E1"),
            bottom=Side(style="thin", color="CBD5E1")
        )
        approved_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
        review_fill = PatternFill(start_color="FEF9C3", end_color="FEF9C3", fill_type="solid")
        rejected_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")

        # Tab 1: Audit Trail
        ws_audit = wb.active
        ws_audit.title = "Change Audit Trail"
        ws_audit.views.sheetView[0].showGridLines = True

        ws_audit["A1"] = "Excel-Word Automated Fill - Change Audit Trail"
        ws_audit["A1"].font = title_font
        ws_audit["A2"] = f"Scenario: {self.job_metadata.get('scenario', 'SWL Mapping')} | Generated on {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | Target: {self.job_metadata.get('output_excel')}"
        ws_audit["A2"].font = sub_font

        headers = [
            "Worksheet", "Target Cell", "Field Label", "Previous Value",
            "New Filled Value", "Source Document", "Source Location",
            "Matching Method", "Confidence", "Status", "Formula Cell?"
        ]

        row_idx = 4
        for col_idx, h in enumerate(headers, 1):
            c = ws_audit.cell(row=row_idx, column=col_idx, value=h)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        row_idx = 5
        for m in self.mappings:
            ws_audit.cell(row=row_idx, column=1, value=m.get("sheet"))
            ws_audit.cell(row=row_idx, column=2, value=m.get("cell")).alignment = Alignment(horizontal="center")
            ws_audit.cell(row=row_idx, column=3, value=m.get("label"))
            ws_audit.cell(row=row_idx, column=4, value=m.get("current_value"))
            ws_audit.cell(row=row_idx, column=5, value=m.get("proposed_value"))
            ws_audit.cell(row=row_idx, column=6, value=m.get("source_doc"))
            ws_audit.cell(row=row_idx, column=7, value=m.get("source_location"))
            ws_audit.cell(row=row_idx, column=8, value=m.get("method"))
            
            conf_cell = ws_audit.cell(row=row_idx, column=9, value=f"{m.get('confidence')}%")
            conf_cell.alignment = Alignment(horizontal="center")

            status_cell = ws_audit.cell(row=row_idx, column=10, value=m.get("status"))
            status_cell.alignment = Alignment(horizontal="center")
            st = str(m.get("status")).lower()
            if "approved" in st or "matched" in st:
                status_cell.fill = approved_fill
            elif "review" in st:
                status_cell.fill = review_fill
            elif "rejected" in st:
                status_cell.fill = rejected_fill

            form_cell = ws_audit.cell(row=row_idx, column=11, value="YES" if m.get("is_formula") else "NO")
            form_cell.alignment = Alignment(horizontal="center")

            for col_idx in range(1, 12):
                ws_audit.cell(row=row_idx, column=col_idx).border = thin_border

            row_idx += 1

        # Adjust column widths
        for col in ws_audit.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            col_letter = get_column_letter(col[0].column)
            ws_audit.column_dimensions[col_letter].width = max(max_len + 3, 12)

        # Tab 2: Integrity Verification
        ws_verif = wb.create_sheet(title="Integrity Verification")
        ws_verif.views.sheetView[0].showGridLines = True

        ws_verif["A1"] = "Excel Formatting & Structure Integrity Verification"
        ws_verif["A1"].font = title_font
        ws_verif["A2"] = f"Overall Status: {self.verification.get('status')}"
        ws_verif["A2"].font = Font(name="Calibri", size=11, bold=True, color="16A34A" if self.verification.get("verified") else "DC2626")

        verif_headers = ["Integrity Check Item", "Result", "Details"]
        for c_i, vh in enumerate(verif_headers, 1):
            c = ws_verif.cell(row=4, column=c_i, value=vh)
            c.fill = header_fill
            c.font = header_font

        checks = self.verification.get("checks", {})
        verif_rows = [
            ("Worksheet Names, Count & Order", "PASSED" if checks.get("sheets_preserved", {}).get("passed") else "FAILED", "Worksheet tabs and ordering preserved exactly"),
            ("Merged Cell Ranges", "PASSED" if checks.get("merged_ranges_preserved", {}).get("passed") else "FAILED", "All merged headers and multi-column bands kept intact"),
            ("Unrelated Cell Protection", "PASSED" if checks.get("unapproved_modifications", {}).get("passed") else "FAILED", f"{checks.get('unapproved_modifications', {}).get('count', 0)} unapproved cells modified"),
            ("Excel Formula Preservation", "PASSED" if checks.get("formulas_preserved", {}).get("passed") else "FAILED", "Existing formulas remain functional and un-overwritten"),
            ("Target Cell Verification", "PASSED" if checks.get("target_cells_updated", {}).get("passed") else "FAILED", f"{checks.get('target_cells_updated', {}).get('verified_count', 0)} approved target cells verified with correct values")
        ]

        v_row = 5
        for item, res, details in verif_rows:
            ws_verif.cell(row=v_row, column=1, value=item).border = thin_border
            r_c = ws_verif.cell(row=v_row, column=2, value=res)
            r_c.alignment = Alignment(horizontal="center")
            r_c.border = thin_border
            r_c.fill = approved_fill if res == "PASSED" else rejected_fill
            ws_verif.cell(row=v_row, column=3, value=details).border = thin_border
            v_row += 1

        for col in ws_verif.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            col_letter = get_column_letter(col[0].column)
            ws_verif.column_dimensions[col_letter].width = max(max_len + 4, 15)

        wb.save(output_excel_path)
        wb.close()
        return output_excel_path
