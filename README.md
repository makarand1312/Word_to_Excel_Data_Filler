# Intelligent Excel–Word Data Extraction and Auto-Fill Platform

An enterprise-grade, web-based platform that automates the extraction of structured data from Microsoft Word documents (`.docx`) and intelligently populates target fields in existing Microsoft Excel workbooks (`.xlsx`, `.xlsm`).

---

## 🌟 Key Highlights & Core Guarantees

### 1. 🛡️ Strict Excel Formatting & Layout Preservation
- **In-Place Modification**: Modifies uploaded workbooks directly without rebuilding sheets from scratch.
- **Full Style Retention**: Preserves merged cells, corporate branding fills, fonts, borders, column widths, row heights, and print areas.
- **Formula Protection**: Identifies and protects existing formulas (`=SUM(...)`, `=IF(...)`, etc.) from accidental overwrites.
- **Macro-Enabled Workbooks**: Full support for `.xlsm` workbooks with `keep_vba=True`.
- **Integrity Verification**: Automatic post-save verification comparing original vs. output files to guarantee 0 unapproved cell modifications.

### 2. 🧠 Intelligent Semantic, Fuzzy & Tabular Register Matching
Goes far beyond basic string matching:
- **Semantic Synonyms**:
  - `Company Name` ⟷ `Name of Organization`
  - `Inspection Date` ⟷ `Date of Inspection` ⟷ `Test Date`
  - `Due Date` ⟷ `Due Date of Inspection`
  - `Certificate Number` ⟷ `Certificate Reference No.`
  - `Equipment Description` ⟷ `Description of Equipment`
  - `Maximum Load` ⟷ `Rated Capacity`
  - `Test Result` ⟷ `Inspection Result`
- **Multi-Row Tabular Register & Log Card Generator**:
  - Automatically identifies log/register tables with headers like `Sr. No. | Description | Test Date | Due Date`.
  - **Dual ID & Sequential Resolution**: Extracts existing Rack IDs (`Sr. No.: I 03`, `Sr. No.: D 01`) from the `Description` cell to match the exact report, or follows sequential row ordering for blank rows.
  - **Template Placeholder Detection**: Distinguishes between filled data and empty template cards (`Make:\nRack Size:\nLocation:\nSafe Working Load:`), populating them with full composite data from the respective Word reports.

### 3. 📑 Multi-Sheet & Multi-Document Support
- Process workbooks with any number of worksheets.
- Single Word documents can populate multiple worksheets.
- Multiple Word documents can contribute to the same workbook.
- Cross-document conflict detection alerts users when two Word documents specify differing values for the same field.

### 4. 📋 Interactive Review & Audit Reporting
- Web UI provides side-by-side previews of target cells, current values, proposed values, source documents, and match confidence.
- Approve all high-confidence matches with one click, or edit values and cell coordinates inline.
- Downloadable change audit reports in both **Excel (.xlsx)** and **CSV** formats.

---

## 🎯 Processing Mode: `SWL Mapping`

The platform operates exclusively in **`SWL Mapping`** mode:

| Mode | Description | Scope & Behavior |
|---|---|---|
| **`SWL Mapping`** | Populate only Sr. No. and SWL fields. | Matches one or more Word documents to their corresponding worksheets in an Excel workbook, strictly extracts Serial Numbers (`Sr. No.`) and Safe Working Load (`SWL` / `WLL` / `Rated Capacity`), and populates approved rows while preserving all original formatting, borders, formulas, and sequence numbers. |

---

## 🏗️ System Architecture

```
Word_to_Excel_Data_Filler/
├── app/
│   ├── core/
│   │   ├── excel_analyzer.py      # Analyzes sheets, labels, data entry slots & formulas
│   │   ├── word_analyzer.py       # Extracts paragraphs, tables, headers, footers & metadata
│   │   ├── matcher.py             # Semantic, normalized, fuzzy & contextual matching engine
│   │   ├── excel_writer.py        # Strict Excel formatting preservation writer
│   │   ├── verifier.py            # Rigorous post-save integrity verification engine
│   │   ├── audit_generator.py     # Multi-tab Excel and CSV audit report generator
│   │   └── sample_generator.py    # Realistic business templates & test documents
│   ├── job_manager.py             # Session state & persistence manager
│   ├── server.py                  # Asynchronous Tornado REST API server
│   └── cli.py                     # Command-line interface for terminal & CI batch processing
├── web/
│   ├── index.html                 # Responsive Single Page Application
│   └── static/
│       ├── css/styles.css         # Modern enterprise styles
│       └── js/app.js              # Reactive state management
├── tests/
│   ├── test_all_features.py       # Pytest unit & integration test suite
│   └── test_server_endpoints.py   # API server endpoints test suite
├── run.py                         # Web server startup script
└── test_pipeline.py               # Standalone pipeline verification script
```

---

## 🚀 Quick Start Guide

### 1. Launch the Web Application

Run the server using Python:

```powershell
python run.py --port 8080
```

Open your browser at:
```
http://localhost:8080/
```

### 2. Try the Built-in `SWL Mapping` Sample (One-Click)

1. Click **`SWL Mapping`** in the top navigation bar or dashboard (or upload your own `.xlsx`/`.xlsm` workbook and `.docx` files).
2. Click **"Run Intelligent Analysis & Matching"** to match documents to worksheets and inspect extracted `Sr. No.` and `SWL` records.
3. Review proposed mappings, approve desired rows, and click **"Apply Approved Data to Excel"**.
4. View the green **Integrity Verification Certificate** and download the filled Excel workbook and audit reports!

---

## 💻 Command-Line Interface (CLI)

For batch processing or headless terminal workflows:

```powershell
python -m app.cli `
  --excel "storage/sample_test/Equipment_Inspection_Workbook.xlsx" `
  --word "storage/sample_test/Inspection_Certificate.docx" "storage/sample_test/Equipment_Report.docx" "storage/sample_test/Test_Results.docx" `
  --output "storage/sample_test/Filled_Workbook.xlsx" `
  --audit-excel "storage/sample_test/Audit.xlsx" `
  --audit-csv "storage/sample_test/Audit.csv" `
  --min-confidence 85.0
```

### Available CLI Options:
| Flag | Description | Default |
|---|---|---|
| `--excel`, `-e` | Path to target Excel workbook (`.xlsx`, `.xlsm`) | *Required* |
| `--word`, `-w` | One or more Word documents (`.docx`) | *Required* |
| `--output`, `-o` | Destination path for filled workbook | *Required* |
| `--audit-excel` | Optional path to save Excel audit report | `None` |
| `--audit-csv` | Optional path to save CSV audit report | `None` |
| `--min-confidence` | Minimum confidence % for auto-approval | `85.0` |
| `--dry-run` | Analyze & display mappings without writing | `False` |

---

## 🧪 Running Automated Tests

Run the complete test suite with `pytest`:

```powershell
python -m pytest tests/ -v
```

All 8 test suites cover:
- Excel structure, merged ranges, and formula detection.
- Word document tables, key-values, and headers/footers extraction.
- Semantic synonym matching and RapidFuzz scoring.
- Strict formatting preservation and 0 unapproved cell modifications.
- CSV and Excel audit report generation.
- Tornado API endpoints and Job Manager state lifecycle.

---

## 🔒 Verification Engine Specifications

After modifying the workbook, the system opens both the original and output files side-by-side to verify:
1. **Target Accuracy**: Every approved cell contains the intended typed value.
2. **Zero Inadvertent Edits**: Every non-approved cell matches the original exactly.
3. **Formulas Preserved**: Formulas (`=SUM`, `=AVERAGE`, `=IF`) remain functional formulas.
4. **Merged Cell Ranges**: Merged title banners and column spans are identical.
5. **Sheet Properties**: Sheet count, order, visibility, and tab names are preserved.
