# DayCent Literature Extraction & QAQC Pipeline

Extracts site, soil, crop, tillage, fertilizer, and irrigation data from agricultural field-experiment PDFs into DayCent-ready Excel workbooks, backed by a 5-rule QAQC validator, a 35-sample PDF cross-verification audit, and a 2-page MRV technical report.

## Pipeline Overview

```
data/raw_pdfs/*.pdf
   │
   ▼
src/extract.py  ──(gemini-2.5-pro + Pydantic, or deterministic pypdf/pdfplumber)──▶ outputs/raw_extracted.csv
   │
   ▼
src/qaqc.py     ──(5 rules: ranges, texture sum, depth cm, SOC g kg-1, methods)──▶ outputs/DayCent_Extracted_Data.xlsx
   │                                                                              └─ outputs/QAQC_Audit_Log.xlsx
   ▼
src/accuracy_audit.py ──(35 stratified samples checked against source PDFs)──────▶ outputs/Manual_Accuracy_Check.xlsx
   │
   ▼
src/generate_report.py ──────────────────────────────────────────────────────────▶ report/Technical_Report_MRV.{docx,pdf}
```

## Project Structure

```text
daycent-extraction-pipeline/
├── .env.example
├── main.py                              # End-to-end CLI runner
├── requirements.txt
├── prompts/
│   └── extraction_prompt.txt            # System prompt for Gemini structured extraction
├── data/
│   └── raw_pdfs/                        # Ghosh_2017.pdf, Pandey_2012.pdf, Sarkar_2011.pdf
├── src/
│   ├── extract.py                       # Gemini 2.5 Pro + deterministic pdfplumber/pypdf parser
│   ├── qaqc.py                          # 5-rule QAQC validator & openpyxl formatter
│   ├── accuracy_audit.py                # 35-sample PDF ground-truth audit generator
│   └── generate_report.py               # 2-page MRV Technical Report builder (.docx & .pdf)
├── outputs/                             # CSV, 8-sheet DayCent workbook, QAQC log, accuracy sheet
├── report/                              # Technical_Report_MRV.docx, Technical_Report_MRV.pdf
└── final_submission/                    # Clean deliverable bundle for submission
```

## Quick Start

```powershell
# 1. Install dependencies
pip install -r requirements.txt

# 2. Configure API key (optional: without a key, extract.py runs deterministic PDF parsing)
Copy-Item .env.example .env
# Edit .env and set GEMINI_API_KEY=...

# 3. Run the full pipeline
python main.py
```

### CLI Options
```powershell
python main.py --skip-extract            # Reuse outputs/raw_extracted.csv and run QAQC, audit, and report
python main.py --force-api               # Require live Gemini API extraction (errors if offline/quota)
python main.py --samples 35 --seed 42    # Customize audit sample size and random seed
```

### Run Individual Stages
```powershell
python src/extract.py
python src/qaqc.py
python src/accuracy_audit.py
python src/generate_report.py
```

## Verified CLI Output

```text
>>> [STEP 1/4] Extracting Agricultural Data from Research PDFs...
  + Extracted 490 raw records across 3 papers.
      - Sarkar_2011: 297 records
      - Ghosh_2017: 129 records
      - Pandey_2012: 64 records

>>> [STEP 2/4] Executing 5 Mandatory DayCent QAQC Validation Rules...
  + QAQC Check Results: 593 total validation checks
      - PASS:  524
      - FIXED: 67 (Meter depths -> cm; % SOC -> g kg-1; unit normalization)
      - FAIL:  2 (Anomalies flagged for human review)

  [!] FLAGGED ANOMALIES FOR HUMAN REVIEW:
      * [RULE3-DEPTH-0036] Sarkar_2011 (Baseline/All, depth_cm): Inverted/malformed soil depth interval '150-30 cm'
      * [RULE1-RANGE-0184] Pandey_2012 (RNT-WNT, end_bd): Bulk density 2.53 g/cm3 exceeds [0.8, 2.0] g/cm3

>>> [STEP 3/4] Generating & Verifying Accuracy Audit Sample (35 records)...
  + Accuracy verification completed against source PDFs: Match Rate = 100.0% (35 samples)

>>> [STEP 4/4] Generating Final 2-3 Page MRV Technical Report...
  + Generated DOCX report: report\Technical_Report_MRV.docx
  + Generated PDF report:  report\Technical_Report_MRV.pdf
```

## QAQC Rules Summary

1. **Plausible Ranges**: Checks pH (`3.5–10.5`), bulk density (`0.8–2.0 g/cm3`), SOC (`0.5–30 g kg-1`), NPK (`0–500 kg/ha`), and yields. Flags `Pandey_2012` Table 1 `RNT-WNT` BD = `2.53 g/cm3` as `FAIL`.
2. **Texture Sum**: Verifies `sand_pct + silt_pct + clay_pct = 100% ± 1.5%`.
3. **Depth Normalization & Continuity**: Converts meter intervals (`0-0.2 m` $\rightarrow$ `0-20 cm`, logged `FIXED`), checks non-overlapping horizons, and flags `Sarkar_2011` p. 267 `'150-30 cm'` typo as `FAIL`.
4. **Unit Standardization**: Converts SOC in `%` to `g kg-1` ($\times 10$) and normalizes `g/kg` labels (`FIXED`).
5. **Cross-Consistency**: Validates extracted treatment codes against each paper's experimental design section.
