"""
Sample Data Generator Module
Generates realistic business templates and Word documents:
1. Multi-sheet Excel workbook with formatting, colors, borders, formulas, and merged cells.
2. Three corresponding Word documents with tables, key-value pairs, headers, and semantic variations.
"""

import os
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT


class SampleGenerator:
    """Generates standard test files for immediate testing."""

    @staticmethod
    def generate_all(samples_dir: str) -> dict:
        """Generates the multi-sheet Excel workbook and three Word documents."""
        os.makedirs(samples_dir, exist_ok=True)

        excel_path = os.path.join(samples_dir, "Equipment_Inspection_Workbook.xlsx")
        word1_path = os.path.join(samples_dir, "Inspection_Certificate.docx")
        word2_path = os.path.join(samples_dir, "Equipment_Report.docx")
        word3_path = os.path.join(samples_dir, "Test_Results.docx")

        SampleGenerator._create_excel_template(excel_path)
        SampleGenerator._create_word_certificate(word1_path)
        SampleGenerator._create_word_equipment_report(word2_path)
        SampleGenerator._create_word_test_results(word3_path)

        return {
            "excel_path": excel_path,
            "word_paths": [word1_path, word2_path, word3_path]
        }

    @staticmethod
    def _create_excel_template(path: str):
        """Creates a professional 4-sheet formatted Excel template."""
        wb = openpyxl.Workbook()

        # Styles
        navy_header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        slate_header_fill = PatternFill(start_color="334155", end_color="334155", fill_type="solid")
        label_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
        highlight_fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
        
        white_title_font = Font(name="Segoe UI", size=14, bold=True, color="FFFFFF")
        white_col_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
        label_font = Font(name="Segoe UI", size=10, bold=True, color="1E293B")
        regular_font = Font(name="Segoe UI", size=10, color="0F172A")
        formula_font = Font(name="Segoe UI", size=10, bold=True, color="047857")

        thin_border = Border(
            left=Side(style="thin", color="CBD5E1"),
            right=Side(style="thin", color="CBD5E1"),
            top=Side(style="thin", color="CBD5E1"),
            bottom=Side(style="thin", color="CBD5E1")
        )
        double_bottom_border = Border(
            left=Side(style="thin", color="CBD5E1"),
            right=Side(style="thin", color="CBD5E1"),
            top=Side(style="thin", color="CBD5E1"),
            bottom=Side(style="double", color="1E293B")
        )

        # -------------------------------------------------------------
        # Sheet 1: Summary
        # -------------------------------------------------------------
        ws1 = wb.active
        ws1.title = "Summary"
        ws1.views.sheetView[0].showGridLines = True

        # Title Banner (Merged A1:E2)
        ws1.merge_cells("A1:E2")
        ws1["A1"] = "EQUIPMENT COMPLIANCE & INSPECTION SUMMARY"
        ws1["A1"].font = white_title_font
        ws1["A1"].fill = navy_header_fill
        ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")

        summary_fields = [
            ("Company Name:", "B4", "A4"),
            ("Certificate Number:", "B5", "A5"),
            ("Inspection Date:", "B6", "A6"),
            ("Equipment Description:", "B7", "A7"),
            ("Maximum Load:", "B8", "A8"),
            ("Test Result:", "B9", "A9"),
            ("Remarks:", "B10", "A10"),
        ]

        for label_text, target_coord, label_coord in summary_fields:
            c_lbl = ws1[label_coord]
            c_lbl.value = label_text
            c_lbl.font = label_font
            c_lbl.fill = label_fill
            c_lbl.border = thin_border
            c_lbl.alignment = Alignment(horizontal="right", vertical="center")

            # Target cell
            c_tgt = ws1[target_coord]
            c_tgt.value = None  # Blank for data entry
            c_tgt.font = regular_font
            c_tgt.border = thin_border

        # Defect totals with formula
        ws1["A12"] = "DEFECT & ANOMALY TRACKING"
        ws1["A12"].font = label_font
        ws1["A13"] = "Minor Anomalies:"
        ws1["A13"].font = label_font
        ws1["A13"].border = thin_border
        ws1["B13"] = 2
        ws1["B13"].font = regular_font
        ws1["B13"].border = thin_border

        ws1["A14"] = "Major Anomalies:"
        ws1["A14"].font = label_font
        ws1["A14"].border = thin_border
        ws1["B14"] = 0
        ws1["B14"].font = regular_font
        ws1["B14"].border = thin_border

        ws1["A15"] = "Total Defect Count:"
        ws1["A15"].font = label_font
        ws1["A15"].border = double_bottom_border
        ws1["B15"] = "=SUM(B13:B14)"  # Formula to preserve!
        ws1["B15"].font = formula_font
        ws1["B15"].border = double_bottom_border

        # -------------------------------------------------------------
        # Sheet 2: Equipment Details
        # -------------------------------------------------------------
        ws2 = wb.create_sheet(title="Equipment Details")
        ws2.views.sheetView[0].showGridLines = True

        ws2.merge_cells("A1:D2")
        ws2["A1"] = "TECHNICAL ASSET & SPECIFICATION RECORD"
        ws2["A1"].font = white_title_font
        ws2["A1"].fill = slate_header_fill
        ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")

        eq_fields = [
            ("Manufacturer:", "B4", "A4"),
            ("Model Number:", "B5", "A5"),
            ("Serial Number:", "B6", "A6"),
            ("Rated Capacity:", "B7", "A7"),
            ("Operating Pressure:", "B8", "A8"),
            ("Power Rating:", "B9", "A9"),
            ("Installation Location:", "B10", "A10"),
        ]

        for label_text, target_coord, label_coord in eq_fields:
            c_lbl = ws2[label_coord]
            c_lbl.value = label_text
            c_lbl.font = label_font
            c_lbl.fill = label_fill
            c_lbl.border = thin_border
            c_lbl.alignment = Alignment(horizontal="right", vertical="center")

            c_tgt = ws2[target_coord]
            c_tgt.value = None
            c_tgt.font = regular_font
            c_tgt.border = thin_border

        # -------------------------------------------------------------
        # Sheet 3: Inspection Results
        # -------------------------------------------------------------
        ws3 = wb.create_sheet(title="Inspection Results")
        ws3.views.sheetView[0].showGridLines = True

        ws3.merge_cells("A1:E2")
        ws3["A1"] = "DETAILED SUBSYSTEM TEST MATRIX"
        ws3["A1"].font = white_title_font
        ws3["A1"].fill = navy_header_fill
        ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")

        tbl_headers = ["Subsystem / Item", "Test Description", "Acceptance Criteria", "Inspection Result", "Status"]
        for c_idx, h_text in enumerate(tbl_headers, 1):
            c = ws3.cell(row=4, column=c_idx, value=h_text)
            c.font = white_col_font
            c.fill = slate_header_fill
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = thin_border

        # Predefined rows with blank "Inspection Result" cells
        test_items = [
            ("Hydraulic Cylinder", "Pressure Hold Test", "Min 100 bar sustained", "D5"),
            ("Hoist Winch", "Proof Load 125%", "6,250 kg sustained", "D6"),
            ("Emergency Stop Switch", "Functional Trip", "< 0.50 sec response", "D7"),
            ("Structural Frame", "NDT Weld Inspection", "Zero cracks detected", "D8"),
        ]

        for idx, (subsys, t_desc, crit, tgt_cell) in enumerate(test_items, 5):
            ws3.cell(row=idx, column=1, value=subsys).border = thin_border
            ws3.cell(row=idx, column=2, value=t_desc).border = thin_border
            ws3.cell(row=idx, column=3, value=crit).border = thin_border
            
            # The target cell
            ws3[tgt_cell].value = None
            ws3[tgt_cell].border = thin_border
            
            # Status
            st_cell = ws3.cell(row=idx, column=5, value="VERIFIED")
            st_cell.border = thin_border
            st_cell.alignment = Alignment(horizontal="center")

        # -------------------------------------------------------------
        # Sheet 4: Certification Details
        # -------------------------------------------------------------
        ws4 = wb.create_sheet(title="Certification Details")
        ws4.views.sheetView[0].showGridLines = True

        ws4.merge_cells("A1:D2")
        ws4["A1"] = "AUTHORIZATION & SIGN-OFF CERTIFICATION"
        ws4["A1"].font = white_title_font
        ws4["A1"].fill = slate_header_fill
        ws4["A1"].alignment = Alignment(horizontal="center", vertical="center")

        cert_fields = [
            ("Inspector Name:", "B4", "A4"),
            ("Accreditation Number:", "B5", "A5"),
            ("Issue Date:", "B6", "A6"),
            ("Valid Until:", "B7", "A7"),
            ("Authorized Signatory:", "B8", "A8"),
        ]

        for label_text, target_coord, label_coord in cert_fields:
            c_lbl = ws4[label_coord]
            c_lbl.value = label_text
            c_lbl.font = label_font
            c_lbl.fill = label_fill
            c_lbl.border = thin_border
            c_lbl.alignment = Alignment(horizontal="right", vertical="center")

            c_tgt = ws4[target_coord]
            c_tgt.value = None
            c_tgt.font = regular_font
            c_tgt.border = thin_border

        # Adjust widths for all sheets
        for sheet in wb.worksheets:
            sheet.column_dimensions["A"].width = 28
            sheet.column_dimensions["B"].width = 45
            sheet.column_dimensions["C"].width = 28
            sheet.column_dimensions["D"].width = 32
            sheet.column_dimensions["E"].width = 18

        wb.save(path)
        wb.close()

    @staticmethod
    def _create_word_certificate(path: str):
        """Creates 'Inspection Certificate.docx' with certificate metadata."""
        doc = docx.Document()

        # Header
        header = doc.sections[0].header
        hp = header.paragraphs[0]
        hp.text = "OFFICIAL REGULATORY COMPLIANCE BOARD | AUDIT NO: AUD-2026-90"
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        # Title
        p_title = doc.add_paragraph()
        r_title = p_title.add_run("CERTIFICATE OF THOROUGH EXAMINATION")
        r_title.bold = True
        r_title.font.size = Pt(18)
        r_title.font.color.rgb = RGBColor(30, 58, 138)
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        doc.add_paragraph("This is to certify that the specified plant and machinery has undergone thorough regulatory examination in accordance with Statutory Safety Regulations.")

        # Key-Value Paragraphs (semantic test: Name of Organization, Certificate Reference No, Date of Inspection)
        p1 = doc.add_paragraph()
        r1 = p1.add_run("Name of Organization: ")
        r1.bold = True
        p1.add_run("Apex Heavy Engineering Ltd")

        p2 = doc.add_paragraph()
        r2 = p2.add_run("Certificate Reference No.: ")
        r2.bold = True
        p2.add_run("CERT-2026-9941-X")

        p3 = doc.add_paragraph()
        r3 = p3.add_run("Date of Inspection: ")
        r3.bold = True
        p3.add_run("18 October 2026")

        p4 = doc.add_paragraph()
        r4 = p4.add_run("Rated Capacity: ")
        r4.bold = True
        p4.add_run("5,000 kg")

        doc.add_heading("Certification Authority Details", level=2)
        table = doc.add_table(rows=5, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        
        cert_data = [
            ("Inspector Name", "Dr. Arthur Vance, CEng"),
            ("Accreditation Number", "UKAS-ISO-17020-883"),
            ("Issue Date", "20 October 2026"),
            ("Valid Until", "19 October 2027"),
            ("Authorized Signatory", "Arthur Vance")
        ]
        for idx, (k, v) in enumerate(cert_data):
            table.cell(idx, 0).text = k
            table.cell(idx, 1).text = v

        doc.save(path)

    @staticmethod
    def _create_word_equipment_report(path: str):
        """Creates 'Equipment Report.docx' with technical specifications table."""
        doc = docx.Document()

        p_title = doc.add_paragraph()
        r_title = p_title.add_run("TECHNICAL ASSET AUDIT REPORT")
        r_title.bold = True
        r_title.font.size = Pt(18)
        r_title.font.color.rgb = RGBColor(51, 65, 85)

        doc.add_paragraph("Engineering specification and parameters for lifting apparatus audited on site.")

        doc.add_heading("Asset Specifications", level=2)
        table = doc.add_table(rows=7, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        # Semantic tests: Description of Equipment, Rated Capacity
        eq_data = [
            ("Description of Equipment", "High-Tonnage Electro-Hydraulic Crane"),
            ("Manufacturer", "Demag Terex Cranes GmbH"),
            ("Model Number", "DH-5000-HD"),
            ("Serial Number", "SN-2024-C99812"),
            ("Rated Capacity", "5,000 kg"),
            ("Operating Pressure", "120 bar"),
            ("Power Rating", "45 kW / 400V 50Hz"),
        ]

        for idx, (k, v) in enumerate(eq_data):
            table.cell(idx, 0).text = k
            table.cell(idx, 1).text = v

        doc.add_paragraph()
        p_loc = doc.add_paragraph()
        r_loc = p_loc.add_run("Installation Location: ")
        r_loc.bold = True
        p_loc.add_run("Heavy Fabrication Bay 4, Manchester Facility")

        doc.save(path)

    @staticmethod
    def _create_word_test_results(path: str):
        """Creates 'Test Results.docx' with load testing findings and remarks."""
        doc = docx.Document()

        p_title = doc.add_paragraph()
        r_title = p_title.add_run("LOAD & SAFETY INTEGRITY TEST REPORT")
        r_title.bold = True
        r_title.font.size = Pt(18)
        r_title.font.color.rgb = RGBColor(30, 58, 138)

        doc.add_heading("Inspection Findings and Test Verification", level=2)

        # Key values
        p_res = doc.add_paragraph()
        r_res = p_res.add_run("Test Result: ")
        r_res.bold = True
        p_res.add_run("Satisfactory - Proof Load Sustained Without Deflection")

        p_rem = doc.add_paragraph()
        r_rem = p_rem.add_run("Remarks: ")
        r_rem.bold = True
        p_rem.add_run("Equipment is in prime operating condition with zero structural degradation. Safe for continuous service.")

        doc.add_heading("Subsystem Test Findings", level=2)
        table = doc.add_table(rows=4, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER

        subsys_data = [
            ("Hydraulic Cylinder", "120 bar sustained for 15 minutes"),
            ("Hoist Winch", "Passed 6,250 kg proof load without slip"),
            ("Emergency Stop Switch", "0.18 sec rapid shutdown verified"),
            ("Structural Frame", "Magnetic particle test passed - No defects"),
        ]

        for idx, (k, v) in enumerate(subsys_data):
            table.cell(idx, 0).text = k
            table.cell(idx, 1).text = v

        doc.save(path)
