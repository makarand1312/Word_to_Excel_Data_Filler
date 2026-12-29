import os
from app.core.sample_generator import SampleGenerator
from app.core.excel_analyzer import ExcelAnalyzer
from app.core.word_analyzer import WordAnalyzer
from app.core.matcher import DocumentMatcher
from app.core.excel_writer import ExcelWriter
from app.core.verifier import IntegrityVerifier
from app.core.audit_generator import AuditGenerator

# 1. Generate samples
files = SampleGenerator.generate_all('storage/sample_test')
print("Sample files generated:", files)

# 2. Analyze Excel
ea = ExcelAnalyzer(files['excel_path'])
excel_data = ea.analyze()
print("Excel sheets:", excel_data['sheet_names'])
print("Detected Excel fields count:", len(excel_data['fields']))

# 3. Analyze Word docs
word_data = []
for wp in files['word_paths']:
    wa = WordAnalyzer(wp)
    w_res = wa.analyze()
    word_data.append(w_res)
    print("Parsed Word:", w_res['file_name'], "Entries:", len(w_res['entries']))

# 4. Match
matcher = DocumentMatcher(excel_data, word_data)
match_res = matcher.match()
print("Total proposals:", match_res['total_proposals'])
print("High confidence:", match_res['high_confidence_count'])
for p in match_res['proposals']:
    print(f"  -> {p['sheet']}!{p['cell']} | {p['label']} ==> {p['proposed_value']} ({p['confidence']}%, {p['method']})")

# 5. Apply
approved = match_res['proposals']
for m in approved:
    m['approved'] = True

out_excel = 'storage/sample_test/Filled_Workbook.xlsx'
writer = ExcelWriter(files['excel_path'])
write_res = writer.apply_modifications(approved, out_excel)
print("Applied count:", write_res['total_applied'])

# 6. Verify
verifier = IntegrityVerifier(files['excel_path'], out_excel, approved)
verif_res = verifier.verify()
print("Integrity status:", verif_res['status'], "Verified:", verif_res['verified'])
print("Checks:", verif_res['checks'])
if verif_res['discrepancies']:
    print("Discrepancies:", verif_res['discrepancies'])

# 7. Audit
audit = AuditGenerator(
    {'original_excel': 'Equipment_Inspection_Workbook.xlsx', 'output_excel': 'Filled_Workbook.xlsx', 'word_docs': [w['file_name'] for w in word_data]},
    approved,
    match_res['conflicts'],
    match_res['unmatched_fields'],
    verif_res
)
audit.generate_csv('storage/sample_test/audit.csv')
audit.generate_excel('storage/sample_test/audit.xlsx')
print("Audit reports generated successfully!")
