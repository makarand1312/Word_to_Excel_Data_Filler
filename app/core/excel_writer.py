"""
Excel Writer Module - Strict Excel Formatting Preservation
Modifies the uploaded workbook in-place without rebuilding or recreating sheets,
preserving all existing styles, formulas, merged cells, dimensions, and settings.
"""

import os
import shutil
import re
from copy import copy
from typing import Dict, List, Any, Optional
import openpyxl
from openpyxl.utils import coordinate_to_tuple


class ExcelWriter:
    """Strictly modifies only approved target cells in the original Excel workbook."""

    def __init__(self, source_file_path: str):
        self.source_file_path = source_file_path
        self.is_xlsm = source_file_path.lower().endswith(".xlsm")

    def _convert_value(self, val_str: str) -> Any:
        """
        Converts string value into appropriate Python/Excel type
        (integer, float, or stripped string) while avoiding mangling.
        """
        if val_str is None:
            return ""
        
        s = str(val_str).strip()
        if not s:
            return ""

        # Preserve leading zeros (e.g. "0028", "01") as strings
        if re.match(r"^0\d+$", s):
            return s

        # Check for pure integer (e.g. "120" or "-50")
        if re.match(r"^-?\d+$", s):
            try:
                return int(s)
            except ValueError:
                pass

        # Check for pure decimal number (e.g. "120.50")
        if re.match(r"^-?\d+\.\d+$", s):
            try:
                return float(s)
            except ValueError:
                pass

        # If it has units or characters (e.g. "5,000 kg", "15 September 2026", "HL-2026"), keep as string
        return s

    def apply_modifications(
        self,
        approved_mappings: List[Dict[str, Any]],
        output_file_path: str,
        sheet_table_layouts: Optional[Dict[str, Dict[str, Any]]] = None
    ) -> Dict[str, Any]:
        """
        Loads the original workbook, updates ONLY approved cells, and saves to output_file_path.
        Maintains an untouched backup copy and never rebuilds sheets from scratch.
        Uses optional per-sheet table_layout metadata to inherit row styling and sequential numbering dynamically.
        """
        if not os.path.exists(self.source_file_path):
            raise FileNotFoundError(f"Source workbook not found: {self.source_file_path}")

        sheet_table_layouts = sheet_table_layouts or {}

        # Ensure output directory exists
        os.makedirs(os.path.dirname(os.path.abspath(output_file_path)), exist_ok=True)

        # Make an exact binary copy first to safeguard workbook properties
        shutil.copy2(self.source_file_path, output_file_path)

        # Open the copied file directly
        wb = openpyxl.load_workbook(output_file_path, keep_vba=self.is_xlsm, data_only=False)

        updated_records: List[Dict[str, Any]] = []
        skipped_records: List[Dict[str, Any]] = []

        # Cache per-sheet layout so standalone callers (without sheet_table_layouts) also work dynamically
        resolved_layouts: Dict[str, Dict[str, Any]] = {}

        def _get_sheet_layout(s_name: str, ws_obj) -> Optional[Dict[str, Any]]:
            if s_name in resolved_layouts:
                return resolved_layouts[s_name]
            lay = sheet_table_layouts.get(s_name)
            if lay:
                resolved_layouts[s_name] = lay
                return lay
            # Lightweight dynamic fallback: detect first row with seq=1 + Sr./SWL label
            for r_c in range(1, min((ws_obj.max_row or 1) + 1, 20)):
                for c_c in range(1, min((ws_obj.max_column or 1) + 1, 10)):
                    v = ws_obj.cell(row=r_c, column=c_c).value
                    if v in (1, "1", 1.0, "1.0"):
                        sr_c = None
                        swl_c = None
                        for c2 in range(c_c + 1, min((ws_obj.max_column or 1) + 1, 15)):
                            v2 = str(ws_obj.cell(row=r_c, column=c2).value or "").lower()
                            if sr_c is None and any(k in v2 for k in ("sr", "serial", "id")):
                                sr_c = c2
                            elif swl_c is None and any(k in v2 for k in ("swl", "safe")):
                                swl_c = c2
                        if sr_c or swl_c:
                            found = {
                                "start_row": r_c,
                                "seq_col": c_c,
                                "sr_col": sr_c,
                                "swl_col": swl_c
                            }
                            resolved_layouts[s_name] = found
                            return found
            resolved_layouts[s_name] = {}
            return None

        def _has_any_border(c_obj) -> bool:
            b = c_obj.border
            return bool(b and (
                (b.top and b.top.style) or (b.bottom and b.bottom.style) or
                (b.left and b.left.style) or (b.right and b.right.style)
            ))

        def _copy_template_style(src_c, dst_c) -> None:
            if not src_c.has_style:
                return
            if _has_any_border(src_c) and not _has_any_border(dst_c):
                dst_c.border = copy(src_c.border)
            if src_c.font and dst_c.font:
                same_font = (
                    dst_c.font.name == src_c.font.name and
                    dst_c.font.size == src_c.font.size and
                    dst_c.font.bold == src_c.font.bold and
                    dst_c.font.italic == src_c.font.italic
                )
                if not same_font:
                    dst_c.font = copy(src_c.font)
            if src_c.alignment and (not dst_c.alignment or (not dst_c.alignment.horizontal and not dst_c.alignment.vertical)):
                dst_c.alignment = copy(src_c.alignment)
            if src_c.fill and src_c.fill.fill_type and (not dst_c.fill or not dst_c.fill.fill_type):
                dst_c.fill = copy(src_c.fill)
            if src_c.number_format and src_c.number_format != "General" and (not dst_c.number_format or dst_c.number_format == "General"):
                dst_c.number_format = src_c.number_format

        coord_regex = re.compile(r"^[A-Za-z]{1,3}[1-9]\d{0,6}$")

        for mapping in approved_mappings:
            sheet_name = mapping.get("sheet")
            cell_coord = str(mapping.get("cell") or "").strip().upper()
            new_val_raw = mapping.get("proposed_value")
            label = mapping.get("label", "Unknown Field")

            if not sheet_name or sheet_name not in wb.sheetnames:
                skipped_records.append({
                    "mapping_id": mapping.get("id"),
                    "sheet": sheet_name,
                    "cell": cell_coord,
                    "label": label,
                    "reason": f"Sheet '{sheet_name}' not found in workbook"
                })
                continue

            if not cell_coord or not coord_regex.match(cell_coord):
                skipped_records.append({
                    "mapping_id": mapping.get("id"),
                    "sheet": sheet_name,
                    "cell": cell_coord,
                    "label": label,
                    "reason": f"Invalid cell coordinate syntax '{cell_coord}'"
                })
                continue

            try:
                row, col = coordinate_to_tuple(cell_coord)
                if row < 1 or row > 1048576 or col < 1 or col > 16384:
                    skipped_records.append({
                        "mapping_id": mapping.get("id"),
                        "sheet": sheet_name,
                        "cell": cell_coord,
                        "label": label,
                        "reason": f"Cell coordinate '{cell_coord}' out of bounds (row={row}, col={col})"
                    })
                    continue
            except Exception as e:
                skipped_records.append({
                    "mapping_id": mapping.get("id"),
                    "sheet": sheet_name,
                    "cell": cell_coord,
                    "label": label,
                    "reason": f"Invalid cell coordinate '{cell_coord}': {str(e)}"
                })
                continue

            ws = wb[sheet_name]
            try:
                cell = ws[cell_coord]
            except Exception as e:
                skipped_records.append({
                    "mapping_id": mapping.get("id"),
                    "sheet": sheet_name,
                    "cell": cell_coord,
                    "label": label,
                    "reason": f"Failed to access cell coordinate '{cell_coord}': {str(e)}"
                })
                continue

            prev_val = cell.value

            # Convert to appropriate native type
            typed_val = self._convert_value(new_val_raw)

            # Preserve formatting: update ONLY .value
            cell.value = typed_val

            # Inherit template styling & sequential row index dynamically from table_layout
            s_layout = _get_sheet_layout(sheet_name, ws)
            if s_layout:
                start_row = s_layout.get("start_row") or 1
                seq_col = s_layout.get("seq_col")
                sr_col = s_layout.get("sr_col")
                swl_col = s_layout.get("swl_col")
                is_register_col = (col in (sr_col, swl_col)) if (sr_col or swl_col) else True

                if row > start_row and is_register_col:
                    tpl_cell = ws.cell(row=start_row, column=col)
                    _copy_template_style(tpl_cell, cell)

                    # Populate sequential item number if template row holds 1 in seq_col
                    if seq_col and seq_col not in (sr_col, swl_col):
                        tpl_seq = ws.cell(row=start_row, column=seq_col)
                        if tpl_seq.value in (1, "1", 1.0, "1.0"):
                            seq_cell = ws.cell(row=row, column=seq_col)
                            if seq_cell.value is None or str(seq_cell.value).strip() == "":
                                seq_cell.value = row - start_row + 1
                            _copy_template_style(tpl_seq, seq_cell)

            updated_records.append({
                "mapping_id": mapping.get("id"),
                "sheet": sheet_name,
                "cell": cell_coord,
                "previous_value": prev_val,
                "new_value": typed_val,
                "label": mapping.get("label"),
                "source_doc": mapping.get("source_doc"),
                "source_location": mapping.get("source_location")
            })

        # Save workbook
        wb.save(output_file_path)
        wb.close()

        return {
            "success": True,
            "output_file_path": output_file_path,
            "total_applied": len(updated_records),
            "total_skipped": len(skipped_records),
            "updated_records": updated_records,
            "skipped_records": skipped_records
        }
