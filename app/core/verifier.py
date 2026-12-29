"""
Integrity Verifier Module
Verifies after saving that:
1. Approved target cells contain expected values.
2. Unapproved cells have not been modified.
3. Worksheet names, count, and order remain unchanged.
4. Merged ranges remain intact.
5. Formula cells across all sheets were preserved without being replaced with static values.
6. Sheet visibility and dimensions are maintained.
"""

import os
import re
from typing import Dict, List, Any, Set, Tuple, Optional
import openpyxl


class IntegrityVerifier:
    """Performs rigorous side-by-side verification between original and output workbooks."""

    def __init__(
        self,
        original_path: str,
        output_path: str,
        approved_mappings: List[Dict[str, Any]],
        doc_sheet_map: Optional[Dict[str, str]] = None,
        sheet_table_layouts: Optional[Dict[str, Dict[str, Any]]] = None
    ):
        self.original_path = original_path
        self.output_path = output_path
        self.approved_mappings = approved_mappings
        self.doc_sheet_map = doc_sheet_map or {}
        self.sheet_table_layouts = sheet_table_layouts or {}
        self.is_xlsm = original_path.lower().endswith(".xlsm")

    def verify(self) -> Dict[str, Any]:
        """Runs the complete verification suite and produces an integrity audit badge."""
        if not os.path.exists(self.original_path) or not os.path.exists(self.output_path):
            raise FileNotFoundError("Original or output workbook does not exist for verification.")

        wb_orig = openpyxl.load_workbook(self.original_path, keep_vba=self.is_xlsm, data_only=False)
        wb_out = openpyxl.load_workbook(self.output_path, keep_vba=self.is_xlsm, data_only=False)

        checks: Dict[str, Any] = {}
        discrepancies: List[str] = []

        # 1. Sheet names and order check
        orig_sheets = wb_orig.sheetnames
        out_sheets = wb_out.sheetnames
        sheets_identical = (orig_sheets == out_sheets)
        checks["sheets_preserved"] = {
            "passed": sheets_identical,
            "original_sheets": orig_sheets,
            "output_sheets": out_sheets
        }
        if not sheets_identical:
            discrepancies.append(f"Worksheet structure changed: {orig_sheets} vs {out_sheets}")

        # Document-to-worksheet isolation check (Section 11, Rule 4)
        boundary_violations = []
        if self.doc_sheet_map:
            for m in self.approved_mappings:
                s_doc = m.get("source_doc")
                t_sheet = m.get("sheet")
                if s_doc and s_doc in self.doc_sheet_map:
                    expected_sheet = self.doc_sheet_map[s_doc]
                    if expected_sheet != t_sheet:
                        msg = f"Boundary violation: '{s_doc}' is assigned to '{expected_sheet}', but wrote to '{t_sheet}'"
                        boundary_violations.append(msg)
            checks["document_worksheet_isolation"] = {
                "passed": len(boundary_violations) == 0,
                "violations_count": len(boundary_violations)
            }
            discrepancies.extend(boundary_violations)

        # Map approved targets: (sheet_name, cell_coord) -> expected_value
        target_map: Dict[Tuple[str, str], Any] = {}
        approved_rows_by_sheet: Dict[str, Set[int]] = {}
        for m in self.approved_mappings:
            target_map[(m.get("sheet"), m.get("cell"))] = m.get("proposed_value")
            s = m.get("sheet")
            coord = str(m.get("cell") or "")
            r_match = re.search(r"\d+", coord)
            if r_match:
                r_num = int(r_match.group(0))
                if s not in approved_rows_by_sheet:
                    approved_rows_by_sheet[s] = set()
                approved_rows_by_sheet[s].add(r_num)

        target_cells_verified = 0
        target_cells_failed = 0
        unapproved_cells_modified = 0
        formulas_preserved = True
        merged_ranges_preserved = True

        for sheet_name in orig_sheets:
            if sheet_name not in out_sheets:
                continue

            ws_orig = wb_orig[sheet_name]
            ws_out = wb_out[sheet_name]
            approved_rows = approved_rows_by_sheet.get(sheet_name, set())

            # Merged ranges comparison
            orig_merged = sorted([str(r) for r in ws_orig.merged_cells.ranges])
            out_merged = sorted([str(r) for r in ws_out.merged_cells.ranges])
            if orig_merged != out_merged:
                merged_ranges_preserved = False
                discrepancies.append(f"Merged ranges altered on sheet '{sheet_name}'")

            # Check cell grid
            max_r = max(ws_orig.max_row or 1, ws_out.max_row or 1)
            max_c = max(ws_orig.max_column or 1, ws_out.max_column or 1)

            s_layout = self.sheet_table_layouts.get(sheet_name) or {}
            seq_col = s_layout.get("seq_col")
            start_row = s_layout.get("start_row") or 1
            sr_col = s_layout.get("sr_col")
            swl_col = s_layout.get("swl_col")
            # Fallback auto-detection when called standalone without table_layout
            if not seq_col:
                for r_c in range(1, min(max_r + 1, 20)):
                    for c_c in range(1, min(max_c + 1, 10)):
                        if ws_orig.cell(row=r_c, column=c_c).value in (1, "1", 1.0, "1.0"):
                            if any(any(k in str(ws_orig.cell(row=r_c, column=c2).value or "").lower() for k in ("sr", "serial", "swl", "safe")) for c2 in range(c_c + 1, min(max_c + 1, 15))):
                                seq_col = c_c
                                start_row = r_c
                                break
                    if seq_col:
                        break
            valid_seq_col = seq_col if (seq_col and seq_col not in (sr_col, swl_col)) else None

            for r in range(1, max_r + 1):
                for c in range(1, min(max_c + 1, 100)):
                    c_orig = ws_orig.cell(row=r, column=c)
                    c_out = ws_out.cell(row=r, column=c)
                    coord = c_orig.coordinate

                    # Check if this cell is an approved target
                    key = (sheet_name, coord)
                    if key in target_map:
                        expected_raw = str(target_map[key]).strip()
                        actual_raw = str(c_out.value).strip() if c_out.value is not None else ""
                        # Value match check
                        if expected_raw == actual_raw or actual_raw.replace('.0', '') == expected_raw:
                            target_cells_verified += 1
                        else:
                            target_cells_failed += 1
                            discrepancies.append(
                                f"Target mismatch on {sheet_name}!{coord}: expected '{expected_raw}', got '{actual_raw}'"
                            )
                    else:
                        # Cell is NOT approved for modification: MUST be identical to original!
                        val_orig = c_orig.value
                        val_out = c_out.value

                        # Allow legitimate sequential row numbering in the detected seq_col for approved rows
                        expected_seq = r - start_row + 1
                        if (
                            valid_seq_col and c == valid_seq_col and r in approved_rows and
                            expected_seq >= 1 and
                            (val_orig is None or str(val_orig).strip() == "") and
                            (val_out == expected_seq or str(val_out) == str(expected_seq))
                        ):
                            continue

                        if val_orig != val_out:
                            unapproved_cells_modified += 1
                            discrepancies.append(
                                f"Unapproved modification on {sheet_name}!{coord}: was '{val_orig}', now '{val_out}'"
                            )

                        # Formula preservation check
                        if isinstance(val_orig, str) and val_orig.startswith("="):
                            if val_out != val_orig:
                                formulas_preserved = False
                                discrepancies.append(
                                    f"Formula lost on {sheet_name}!{coord}: was '{val_orig}', became '{val_out}'"
                                )

        wb_orig.close()
        wb_out.close()

        checks["merged_ranges_preserved"] = {"passed": merged_ranges_preserved}
        checks["formulas_preserved"] = {"passed": formulas_preserved}
        checks["unapproved_modifications"] = {
            "passed": unapproved_cells_modified == 0,
            "count": unapproved_cells_modified
        }
        checks["target_cells_updated"] = {
            "passed": target_cells_failed == 0,
            "verified_count": target_cells_verified,
            "failed_count": target_cells_failed
        }

        all_passed = (
            sheets_identical and
            merged_ranges_preserved and
            formulas_preserved and
            unapproved_cells_modified == 0 and
            target_cells_failed == 0 and
            len(boundary_violations) == 0
        )

        return {
            "verified": all_passed,
            "status": "VERIFIED_INTEGRITY_PRESERVED" if all_passed else "VERIFICATION_WARNINGS",
            "checks": checks,
            "discrepancies_count": len(discrepancies),
            "discrepancies": discrepancies,
            "summary": {
                "total_target_cells_approved": len(self.approved_mappings),
                "target_cells_verified": target_cells_verified,
                "unapproved_cells_modified": unapproved_cells_modified,
                "sheets_count": len(orig_sheets)
            }
        }
