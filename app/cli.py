"""
Command-Line Interface (CLI) for Intelligent Excel-Word Platform
Allows batch automation and scripting from terminal without the web interface.

Usage:
    python -m app.cli --excel <path> --word <doc1> <doc2> ... --output <filled_path> [--audit-excel <path>] [--audit-csv <path>] [--min-confidence 85]
"""

import os
import sys
import argparse
from typing import List

# Ensure safe UTF-8 output on Windows consoles
if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

# Ensure base dir in path
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from app.core.excel_analyzer import ExcelAnalyzer
from app.core.word_analyzer import WordAnalyzer
from app.core.matcher import DocumentMatcher
from app.core.excel_writer import ExcelWriter
from app.core.verifier import IntegrityVerifier
from app.core.audit_generator import AuditGenerator


def run_cli():
    parser = argparse.ArgumentParser(
        description="Extract information from Word documents and strictly fill Excel templates."
    )
    parser.add_argument("--excel", "-e", required=True, help="Path to existing Excel workbook (.xlsx, .xlsm)")
    parser.add_argument("--word", "-w", nargs="+", required=True, help="Path to one or more Word documents (.docx)")
    parser.add_argument("--output", "-o", required=True, help="Path to save the filled Excel workbook")
    parser.add_argument("--audit-excel", help="Optional path to output Excel audit report")
    parser.add_argument("--audit-csv", help="Optional path to output CSV audit report")
    parser.add_argument("--min-confidence", type=float, default=85.0, help="Minimum confidence percentage for auto-approval (default: 85.0)")
    parser.add_argument("--dry-run", action="store_true", help="Analyze and display proposed mappings without writing")

    args = parser.parse_args()

    excel_file = args.excel
    word_files = args.word
    output_file = args.output
    min_conf = args.min_confidence

    if not os.path.exists(excel_file):
        print(f"[ERROR] Excel file not found: {excel_file}")
        sys.exit(1)

    for wf in word_files:
        if not os.path.exists(wf):
            print(f"[ERROR] Word document not found: {wf}")
            sys.exit(1)

    print("\n" + "="*70)
    print("[PIPELINE] Intelligent Excel-Word Extraction & Fill Pipeline")
    print("="*70)
    print(f"Target Excel: {excel_file}")
    print(f"Word Documents ({len(word_files)}): {', '.join(os.path.basename(f) for f in word_files)}")

    # 1. Analyze Excel
    print("\n[1/5] Analyzing Excel workbook structure...")
    excel_analyzer = ExcelAnalyzer(excel_file)
    excel_data = excel_analyzer.analyze()
    print(f"      Detected {len(excel_data['sheet_names'])} worksheets: {excel_data['sheet_names']}")
    print(f"      Detected {len(excel_data['fields'])} potential data-entry field slots.")

    # 2. Analyze Word Documents
    print("\n[2/5] Parsing Word document contents & tables...")
    word_analyses = []
    total_entries = 0
    for wf in word_files:
        wa = WordAnalyzer(wf)
        w_data = wa.analyze()
        word_analyses.append(w_data)
        total_entries += len(w_data["entries"])
        print(f"      Parsed '{os.path.basename(wf)}': {len(w_data['entries'])} extracted elements.")

    # 3. Intelligent Match
    print("\n[3/5] Executing two-stage matching pipeline...")
    matcher = DocumentMatcher(excel_data, word_analyses)
    match_result = matcher.match()
    doc_matches = match_result.get("doc_sheet_proposals", [])
    proposals = match_result["proposals"]
    conflicts = match_result["conflicts"]
    unmatched = match_result["unmatched_fields"]

    print("\n--- Stage A: Document-to-Worksheet Assignments ---")
    for dm in doc_matches:
        stat = f"[{dm['status'].upper()}]"
        print(f"  {stat:12} | Word: {dm['doc_name']} ==> Worksheet: '{dm['proposed_sheet']}'")
        print(f"                 [Method: {dm['method']} | Conf: {dm['confidence']}% | Evidence: {dm['evidence']}]")

    print(f"\n--- Stage B: Proposed Cell Mappings ({len(proposals)} total) ---")
    print(f"      High confidence (>= 85%): {match_result['high_confidence_count']}")
    print(f"      Needs review: {match_result['needs_review_count']}")
    print(f"      Conflicts flagged: {match_result['conflicts_count']}")
    print(f"      Unmatched fields: {match_result['unmatched_count']}")
    approved_mappings = []
    for p in proposals:
        # Respect requirement: Never overwrite existing non-empty cells automatically
        is_blank_target = (not p.get("current_value", "").strip()) or p.get("is_blank", False)
        is_auto_approved = p.get("approved", False) or (
            (p["confidence"] >= min_conf) and (not p["is_formula"]) and (not p["has_conflict"]) and is_blank_target
        )
        if is_auto_approved:
            p["approved"] = True
            p["status"] = "Approved"
            approved_mappings.append(p)
            status_tag = "[APPROVED]"
        else:
            status_tag = "[REVIEW]  "

        print(f"  {status_tag:10} | {p['sheet']:<18} ! {p['cell']:<4} | {p['label']:<22} ==> '{p['proposed_value']}'")
        print(f"               [Source: {p['source_doc']} | Method: {p['method']} | Conf: {p['confidence']}%]")

    if args.dry_run:
        print("\n[DRY RUN] Completed. No files were modified.")
        return

    # 4. Strict Modification
    print(f"\n[4/5] Applying {len(approved_mappings)} approved values to target workbook...")
    writer = ExcelWriter(excel_file)
    writer.apply_modifications(approved_mappings, output_file)
    print(f"      Workbook saved to: {output_file}")

    # 5. Integrity Verification
    print("\n[5/5] Performing post-save strict integrity verification...")
    active_map = match_result.get("active_doc_sheet_map", {})
    verifier = IntegrityVerifier(excel_file, output_file, approved_mappings, doc_sheet_map=active_map)
    verif = verifier.verify()

    if verif["verified"]:
        print("      [PASSED] INTEGRITY VERIFIED: 100% strict formatting & layout preservation confirmed!")
        print("         - Worksheets count, names & order intact")
        print("         - Document-to-worksheet strict boundary isolation confirmed (0 cross-sheet data leaks)")
        print("         - Merged ranges intact")
        print("         - Existing formulas preserved")
        print("         - 0 unapproved cell modifications")
    else:
        print("      [WARNING] Checks during integrity verification:")
        for disc in verif["discrepancies"]:
            print(f"         - {disc}")

    # 6. Audit reports
    if args.audit_csv or args.audit_excel:
        audit_gen = AuditGenerator(
            job_metadata={
                "original_excel": os.path.basename(excel_file),
                "output_excel": os.path.basename(output_file),
                "word_docs": [os.path.basename(f) for f in word_files]
            },
            mappings=proposals,
            conflicts=conflicts,
            unmatched=unmatched,
            verification_result=verif
        )
        if args.audit_csv:
            audit_gen.generate_csv(args.audit_csv)
            print(f"\n[AUDIT] CSV Report written to: {args.audit_csv}")
        if args.audit_excel:
            audit_gen.generate_excel(args.audit_excel)
            print(f"[AUDIT] Excel Report written to: {args.audit_excel}")

    print("\n" + "="*70)
    print("[SUCCESS] Extraction and Fill Complete!")
    print("="*70 + "\n")


if __name__ == "__main__":
    run_cli()
