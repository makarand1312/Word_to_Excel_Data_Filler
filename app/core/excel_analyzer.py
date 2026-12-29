"""
Excel Analyzer Module
Inspects an Excel workbook (.xlsx, .xlsm) preserving its original structure,
identifying sheets, labels, data entry cells, merged ranges, existing formulas,
and tabular registers / multi-row inspection tables.
"""

import os
import re
from typing import Dict, List, Any, Optional, Set, Tuple
import openpyxl
from openpyxl.utils import get_column_letter


class ExcelAnalyzer:
    """Analyzes Excel workbooks for template labels, data entry cells, formulas, and tabular registers."""

    def __init__(self, file_path: str):
        self.file_path = file_path
        self.is_xlsm = file_path.lower().endswith(".xlsm")

    @staticmethod
    def is_template_placeholder(val_str: str) -> bool:
        """Checks if a cell text is merely a blank template structure."""
        if not val_str:
            return True
        lines = [l.strip() for l in val_str.split("\n") if l.strip()]
        if not lines:
            return True
        blank_colons = sum(1 for l in lines if l.endswith(":") or l.endswith(":-"))
        if blank_colons >= 3:
            return True
        return False

    @staticmethod
    def extract_id_from_text(val_str: str) -> Optional[str]:
        """Extracts rack/serial identification from description blocks."""
        if not val_str:
            return None
        m = re.search(r"Sr\.\s*No\.?:?\s*([A-Za-z0-9\-_\s]+)", val_str, re.IGNORECASE)
        if m:
            cand = m.group(1).strip()
            first_line = cand.split("\n")[0].strip()
            if first_line and len(first_line) < 30:
                return first_line
        return None

    def analyze(self) -> Dict[str, Any]:
        """Parses workbook and extracts sheets, merged ranges, formulas, and data entry fields."""
        if not os.path.exists(self.file_path):
            raise FileNotFoundError(f"Workbook not found: {self.file_path}")

        wb = openpyxl.load_workbook(self.file_path, data_only=False, keep_vba=self.is_xlsm)
        
        result = {
            "file_name": os.path.basename(self.file_path),
            "file_path": self.file_path,
            "is_xlsm": self.is_xlsm,
            "sheet_names": wb.sheetnames,
            "sheets": [],
            "total_detected_fields": 0
        }

        all_fields = []

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            sheet_info = self._analyze_sheet(ws)
            result["sheets"].append(sheet_info)
            all_fields.extend(sheet_info["fields"])

        result["total_detected_fields"] = len(all_fields)
        result["fields"] = all_fields

        wb.close()
        return result

    def _analyze_sheet(self, ws) -> Dict[str, Any]:
        """Analyzes an individual worksheet."""
        sheet_name = ws.title
        max_row = ws.max_row or 1
        max_col = ws.max_column or 1

        merged_ranges = [str(r) for r in ws.merged_cells.ranges]
        merged_cells_map: Dict[str, str] = {}
        merged_top_lefts: Set[str] = set()

        for rng in ws.merged_cells.ranges:
            top_left = f"{get_column_letter(rng.min_col)}{rng.min_row}"
            merged_top_lefts.add(top_left)
            for row in range(rng.min_row, rng.max_row + 1):
                for col in range(rng.min_col, rng.max_col + 1):
                    coord = f"{get_column_letter(col)}{row}"
                    merged_cells_map[coord] = str(rng)

        detected_fields: List[Dict[str, Any]] = []

        # First pass: collect cell values
        cell_data: Dict[Tuple[int, int], Dict[str, Any]] = {}
        row_limit = min(max_row + 1, 5000)
        col_limit = min(max_col + 1, 50)
        for row in range(1, row_limit):
            for col in range(1, col_limit):
                cell = ws.cell(row=row, column=col)
                coord = cell.coordinate
                val = cell.value

                is_formula = isinstance(val, str) and val.startswith("=")
                has_value = val is not None and str(val).strip() != ""

                cell_data[(row, col)] = {
                    "coord": coord,
                    "val": val,
                    "is_formula": is_formula,
                    "has_value": has_value,
                    "is_bold": bool(cell.font.bold) if cell.font else False,
                    "number_format": cell.number_format or "General",
                    "is_merged": coord in merged_cells_map,
                    "merged_range": merged_cells_map.get(coord),
                    "is_top_left": coord in merged_top_lefts
                }

        processed_coords: Set[str] = set()

        # -------------------------------------------------------------
        # PASS A: Detect Multi-Row Tabular Register Structures
        # Pattern 1: Explicit Header row: Sr. No. | Description | Test Date | Due Date
        # Pattern 2: Headerless Sequential table: Col 1 or 2 has 1, 2, 3... with Sr. No. & SWL columns
        # -------------------------------------------------------------
        table_header_row = None
        table_columns: Dict[int, str] = {}
        sample_row_values: Dict[str, Any] = {}

        # Check Pattern 1: Explicit Header Row
        for r in range(1, min(max_row + 1, 20)):
            row_texts = [str(cell_data.get((r, c), {}).get("val") or "").strip().lower() for c in range(1, min(max_col + 1, 15))]
            if any(h in row_texts for h in ["sr. no.", "sr.no.", "sr no", "sr no.", "s.no", "item no", "sl no"]):
                table_header_row = r
                for c in range(1, min(max_col + 1, 15)):
                    c_val = str(cell_data.get((r, c), {}).get("val") or "").strip()
                    if c_val:
                        table_columns[c] = c_val
                break

        if table_header_row:
            sample_r = table_header_row + 1
            sample_desc = cell_data.get((sample_r, 2), {}).get("val")
            if sample_desc and len(str(sample_desc)) > 15:
                sample_row_values["description_template"] = str(sample_desc)

            for r in range(table_header_row + 1, row_limit):
                sr_cell = cell_data.get((r, 1))
                sr_val = sr_cell.get("val") if sr_cell else None
                if sr_val is None or str(sr_val).strip() == "":
                    continue

                sr_num_str = str(sr_val).strip()
                row_desc_val = cell_data.get((r, 2), {}).get("val")
                row_existing_id = self.extract_id_from_text(str(row_desc_val or ""))

                for col_idx, col_name in table_columns.items():
                    if col_idx == 1:
                        continue

                    c_info = cell_data.get((r, col_idx))
                    if not c_info:
                        continue

                    coord = c_info["coord"]
                    val = c_info["val"]
                    val_str = str(val).strip() if val is not None else ""

                    is_placeholder = (col_idx == 2) and self.is_template_placeholder(val_str)
                    is_effectively_blank = (val_str == "") or is_placeholder

                    field_entry = {
                        "sheet": sheet_name,
                        "cell": coord,
                        "label": f"{col_name} (Sr. No. {sr_num_str})",
                        "base_label": col_name,
                        "row_number": sr_num_str,
                        "existing_id": row_existing_id,
                        "is_tabular_row": True,
                        "sample_template": sample_row_values.get("description_template"),
                        "label_cell": sr_cell["coord"],
                        "current_value": val_str,
                        "is_blank": is_effectively_blank,
                        "is_placeholder": is_placeholder,
                        "is_formula": c_info["is_formula"],
                        "formula_text": str(val) if c_info["is_formula"] else None,
                        "is_merged": c_info["is_merged"],
                        "merged_range": c_info["merged_range"],
                        "number_format": c_info["number_format"],
                        "orientation": "tabular"
                    }
                    detected_fields.append(field_entry)
                    processed_coords.add(coord)
        else:
            # Check Pattern 2: Headerless Sequential Table (e.g. any col contains 1, 2, 3... with Sr. No. / SWL nearby)
            seq_col = None
            seq_start_row = 1
            for r_cand in range(1, min(max_row + 1, 20)):
                for c in range(1, min(max_col + 1, 10)):
                    c_val = cell_data.get((r_cand, c), {}).get("val")
                    if str(c_val).strip() not in ["1", "1.0"]:
                        continue
                    next_vals = [cell_data.get((r_cand + off, c), {}).get("val") for off in range(3)]
                    has_sr_or_swl_nearby = any(
                        any(k in str(cell_data.get((r_cand, c2), {}).get("val") or "").lower() for k in ["sr", "serial", "swl", "safe"])
                        for c2 in range(c + 1, min(max_col + 1, 15))
                    )
                    if next_vals[:3] == [1, 2, 3] or next_vals[:2] == [1, 2] or has_sr_or_swl_nearby:
                        seq_col = c
                        seq_start_row = r_cand
                        break
                if seq_col:
                    break

            if seq_col:
                table_columns = {}
                for c in range(seq_col + 1, min(max_col + 1, 15)):
                    top_vals = [str(cell_data.get((r, c), {}).get("val") or "") for r in range(seq_start_row, min(max_row + 1, seq_start_row + 2))]
                    if any("sr. no" in v.lower() or "serial" in v.lower() or "sr no" in v.lower() for v in top_vals):
                        table_columns[c] = "Sr. No."
                    elif any("swl" in v.lower() or "safe" in v.lower() for v in top_vals):
                        table_columns[c] = "SWL"
                    else:
                        table_columns[c] = f"Col {c}"

                for r in range(seq_start_row, row_limit):
                    sr_cell = cell_data.get((r, seq_col))
                    sr_val = sr_cell.get("val") if sr_cell else None
                    if sr_val is None or str(sr_val).strip() == "":
                        continue

                    sr_num_str = str(sr_val).strip()
                    for col_idx, col_name in table_columns.items():
                        c_info = cell_data.get((r, col_idx))
                        if not c_info:
                            continue

                        coord = c_info["coord"]
                        val = c_info["val"]
                        val_str = str(val).strip() if val is not None else ""

                        field_entry = {
                            "sheet": sheet_name,
                            "cell": coord,
                            "label": f"{col_name} (Item {sr_num_str})",
                            "base_label": col_name,
                            "row_number": sr_num_str,
                            "existing_id": None,
                            "is_tabular_row": True,
                            "sample_template": None,
                            "label_cell": sr_cell["coord"],
                            "current_value": val_str,
                            "is_blank": val_str == "",
                            "is_placeholder": False,
                            "is_formula": c_info["is_formula"],
                            "formula_text": str(val) if c_info["is_formula"] else None,
                            "is_merged": c_info["is_merged"],
                            "merged_range": c_info["merged_range"],
                            "number_format": c_info["number_format"],
                            "orientation": "tabular"
                        }
                        detected_fields.append(field_entry)
                        processed_coords.add(coord)

        # -------------------------------------------------------------
        # PASS B: Detect Form-Style Label-Value Relationships
        # -------------------------------------------------------------
        for (row, col), info in cell_data.items():
            if not info["has_value"] or info["is_formula"]:
                continue

            if table_header_row and row == table_header_row:
                continue

            if info["coord"] in processed_coords:
                continue

            text_val = str(info["val"]).strip()
            if len(text_val) > 80 or (text_val.replace('.', '', 1).isdigit() and len(text_val) < 10):
                continue

            is_likely_label = False
            if text_val.endswith(":") or text_val.endswith(":-"):
                is_likely_label = True
            elif info["is_bold"]:
                is_likely_label = True
            elif any(keyword in text_val.lower() for keyword in [
                "name", "date", "number", "no", "description", "id", "status", "result",
                "capacity", "pressure", "load", "inspector", "type", "model", "serial",
                "client", "vendor", "company", "location", "remarks", "code", "reference",
                "specification", "standard", "rating", "voltage", "address"
            ]):
                is_likely_label = True

            clean_label = text_val.rstrip(":- ").strip()

            if is_likely_label and clean_label:
                # Horizontal
                target_col = col + 1
                if info["is_merged"]:
                    rng_str = info["merged_range"]
                    for rng in ws.merged_cells.ranges:
                        if str(rng) == rng_str:
                            target_col = rng.max_col + 1
                            break

                target_coord = f"{get_column_letter(target_col)}{row}"
                target_cell_info = cell_data.get((row, target_col))

                if target_cell_info and target_coord not in processed_coords:
                    target_val = target_cell_info["val"]
                    field_entry = {
                        "sheet": sheet_name,
                        "cell": target_coord,
                        "label": clean_label,
                        "base_label": clean_label,
                        "row_number": None,
                        "existing_id": None,
                        "is_tabular_row": False,
                        "label_cell": info["coord"],
                        "current_value": "" if target_val is None else str(target_val),
                        "is_blank": target_val is None or str(target_val).strip() == "",
                        "is_formula": target_cell_info["is_formula"],
                        "formula_text": str(target_val) if target_cell_info["is_formula"] else None,
                        "is_merged": target_cell_info["is_merged"],
                        "merged_range": target_cell_info["merged_range"],
                        "number_format": target_cell_info["number_format"],
                        "orientation": "horizontal"
                    }
                    detected_fields.append(field_entry)
                    processed_coords.add(target_coord)
                    continue

                # Vertical
                target_row = row + 1
                if info["is_merged"]:
                    rng_str = info["merged_range"]
                    for rng in ws.merged_cells.ranges:
                        if str(rng) == rng_str:
                            target_row = rng.max_row + 1
                            break

                target_coord_v = f"{get_column_letter(col)}{target_row}"
                target_cell_v_info = cell_data.get((target_row, col))

                if target_cell_v_info and target_coord_v not in processed_coords:
                    target_val = target_cell_v_info["val"]
                    val_str = str(target_val).strip() if target_val is not None else ""
                    field_entry = {
                        "sheet": sheet_name,
                        "cell": target_coord_v,
                        "label": clean_label,
                        "base_label": clean_label,
                        "row_number": None,
                        "existing_id": None,
                        "is_tabular_row": False,
                        "label_cell": info["coord"],
                        "current_value": val_str,
                        "is_blank": val_str == "",
                        "is_formula": target_cell_v_info["is_formula"],
                        "formula_text": str(target_val) if target_cell_v_info["is_formula"] else None,
                        "is_merged": target_cell_v_info["is_merged"],
                        "merged_range": target_cell_v_info["merged_range"],
                        "number_format": target_cell_info["number_format"] if target_cell_info else "General",
                        "orientation": "vertical"
                    }
                    detected_fields.append(field_entry)
                    processed_coords.add(target_coord_v)

        # Build table_layout metadata for register matching
        table_layout = None
        if table_header_row:
            sr_c = next((c for c, name in table_columns.items() if any(k in name.lower() for k in ["sr", "serial"])), 1)
            swl_c = next((c for c, name in table_columns.items() if any(k in name.lower() for k in ["swl", "safe"])), None)
            table_layout = {
                "type": "header_row",
                "header_row": table_header_row,
                "start_row": table_header_row + 1,
                "seq_col": 1,
                "sr_col": sr_c,
                "swl_col": swl_c,
                "columns": table_columns
            }
        elif seq_col:
            sr_c = next((c for c, name in table_columns.items() if name == "Sr. No."), seq_col + 1)
            swl_c = next((c for c, name in table_columns.items() if name == "SWL"), seq_col + 2)
            table_layout = {
                "type": "sequential",
                "header_row": None,
                "start_row": seq_start_row,
                "seq_col": seq_col,
                "sr_col": sr_c,
                "swl_col": swl_c,
                "columns": table_columns
            }
        else:
            found_sr_c = None
            found_swl_c = None
            for c in range(1, min(max_col + 1, 15)):
                top_v = str(cell_data.get((1, c), {}).get("val") or "").lower()
                if "sr" in top_v or "serial" in top_v:
                    found_sr_c = c
                elif "swl" in top_v or "safe" in top_v:
                    found_swl_c = c
            if found_sr_c and found_swl_c:
                table_layout = {
                    "type": "sequential",
                    "header_row": None,
                    "start_row": 1,
                    "seq_col": max(1, found_sr_c - 1),
                    "sr_col": found_sr_c,
                    "swl_col": found_swl_c,
                    "columns": {found_sr_c: "Sr. No.", found_swl_c: "SWL"}
                }

        if table_layout:
            st_r = table_layout.get("start_row", 1)
            sq_c = table_layout.get("seq_col", 1)
            sr_c = table_layout.get("sr_col", 2)
            swl_c = table_layout.get("swl_col", 3)

            preformatted_count = 0
            for r in range(st_r, max_row + 1):
                c_seq = cell_data.get((r, sq_c), {})
                c_sr = cell_data.get((r, sr_c), {})
                c_swl = cell_data.get((r, swl_c), {}) if swl_c else {}

                has_val = bool(c_seq.get("has_value") or c_sr.get("has_value") or c_swl.get("has_value"))
                raw_cell = ws.cell(row=r, column=sr_c)
                has_border = bool(raw_cell.border and (
                    raw_cell.border.top.style or raw_cell.border.bottom.style or
                    raw_cell.border.left.style or raw_cell.border.right.style
                ))

                if has_val or has_border:
                    preformatted_count += 1
                else:
                    break

            table_layout["preformatted_rows"] = max(1, preformatted_count) if max_row >= st_r else 0

        cell_data_map = {info["coord"]: str(info["val"] or "").strip() for info in cell_data.values()}

        return {
            "name": sheet_name,
            "max_row": max_row,
            "max_column": max_col,
            "merged_ranges": merged_ranges,
            "fields": detected_fields,
            "table_layout": table_layout,
            "cell_data_map": cell_data_map
        }
