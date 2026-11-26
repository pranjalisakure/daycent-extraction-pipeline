"""
DayCent AI-Assisted Extraction & QAQC Pipeline
Main Orchestrator: main.py

Coordinates end-to-end execution:
  1. src/extract.py        -> Parses PDFs via Gemini or deterministic pdfplumber/pypdf & outputs raw_extracted.csv
  2. src/qaqc.py           -> Runs 5 mandatory QAQC rules & outputs DayCent_Extracted_Data.xlsx and QAQC_Audit_Log.xlsx
  3. src/accuracy_audit.py -> Samples 35 records & auto-verifies against source PDFs into Manual_Accuracy_Check.xlsx
  4. src/generate_report.py-> Builds 2-3 page MRV Technical Report in report/ (.docx & .pdf)
"""

import time
import argparse
import logging
from pathlib import Path
import pandas as pd

from src.extract import run_extraction
from src.qaqc import run_qaqc_pipeline
from src.accuracy_audit import generate_manual_accuracy_check
from src.generate_report import generate_mrv_reports

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    datefmt="%H:%M:%S"
)
logger = logging.getLogger("pipeline")


def parse_arguments():
    parser = argparse.ArgumentParser(
        description="DayCent Agricultural Field Experiment Extraction & QAQC Pipeline"
    )
    parser.add_argument(
        "--skip-extract",
        action="store_true",
        help="Skip extraction if outputs/raw_extracted.csv already exists"
    )
    parser.add_argument(
        "--force-api",
        action="store_true",
        help="Force online Gemini API call (requires valid GEMINI_API_KEY in .env)"
    )
    parser.add_argument(
        "--samples",
        type=int,
        default=35,
        help="Number of records to sample for accuracy audit (default: 35)"
    )
    parser.add_argument(
        "--seed",
        type=int,
        default=42,
        help="Random seed for audit sampling reproducibility (default: 42)"
    )
    return parser.parse_args()


def main():
    args = parse_arguments()
    start_time = time.time()
    base_dir = Path(__file__).resolve().parent

    outputs_dir = base_dir / "outputs"
    outputs_dir.mkdir(parents=True, exist_ok=True)

    raw_csv = outputs_dir / "raw_extracted.csv"
    daycent_xlsx = outputs_dir / "DayCent_Extracted_Data.xlsx"
    audit_log_xlsx = outputs_dir / "QAQC_Audit_Log.xlsx"
    accuracy_xlsx = outputs_dir / "Manual_Accuracy_Check.xlsx"

    print("=" * 80)
    print("  DAYCENT AGRICULTURAL EXPERIMENT EXTRACTION & QAQC PIPELINE")
    print("=" * 80)
    print(f"Working Directory: {base_dir}")
    print(f"Outputs Directory: {outputs_dir}\n")

    # -------------------------------------------------------------------------
    # STEP 1: EXTRACTION
    # -------------------------------------------------------------------------
    print(">>> [STEP 1/4] Extracting Agricultural Data from Research PDFs...")
    if args.skip_extract and raw_csv.exists():
        logger.info(f"Skipping extraction step (--skip-extract set). Using existing {raw_csv}")
    else:
        run_extraction(base_dir=base_dir, output_csv_path=raw_csv, force_api=args.force_api)

    df_raw = pd.read_csv(raw_csv)
    print(f"  + Extracted {len(df_raw)} raw records across {df_raw['paper_name'].nunique()} papers.")
    for paper, count in df_raw["paper_name"].value_counts().items():
        print(f"      - {paper}: {count} records")

    # -------------------------------------------------------------------------
    # STEP 2: QAQC VALIDATION & WORKBOOK GENERATION
    # -------------------------------------------------------------------------
    print("\n>>> [STEP 2/4] Executing 5 Mandatory DayCent QAQC Validation Rules...")
    df_clean, df_audit = run_qaqc_pipeline(raw_csv, daycent_xlsx, audit_log_xlsx)

    status_counts = df_audit["Status"].value_counts().to_dict()
    pass_cnt = status_counts.get("PASS", 0)
    fixed_cnt = status_counts.get("FIXED", 0)
    fail_cnt = status_counts.get("FAIL", 0)

    print(f"  + QAQC Check Results: {len(df_audit)} total validation checks")
    print(f"      - PASS:  {pass_cnt}")
    print(f"      - FIXED: {fixed_cnt} (Meter depths -> cm; % SOC -> g kg-1; unit normalization)")
    print(f"      - FAIL:  {fail_cnt} (Anomalies flagged for human review)")

    if fail_cnt > 0:
        fails = df_audit[df_audit["Status"] == "FAIL"]
        print("\n  [!] FLAGGED ANOMALIES FOR HUMAN REVIEW:")
        for _, row in fails.iterrows():
            print(f"      * [{row['Check_ID']}] {row['Paper']} (Treatment: {row['Treatment']}, Variable: {row['Variable']}):")
            print(f"        Detail: {row['Detail']}")
            print(f"        Action: {row['Action']}")

    # -------------------------------------------------------------------------
    # STEP 3: ACCURACY AUDIT SAMPLING & AUTO-VERIFICATION
    # -------------------------------------------------------------------------
    print(f"\n>>> [STEP 3/4] Generating & Verifying Accuracy Audit Sample ({args.samples} records)...")
    acc_out, match_rate = generate_manual_accuracy_check(
        raw_csv, accuracy_xlsx, n_samples=args.samples, random_state=args.seed, auto_verify=True
    )
    print(f"  + Accuracy verification completed against source PDFs: Match Rate = {match_rate:.1f}% ({args.samples} samples)")

    # -------------------------------------------------------------------------
    # STEP 4: TECHNICAL MRV REPORT GENERATION (.docx & .pdf)
    # -------------------------------------------------------------------------
    print("\n>>> [STEP 4/4] Generating Final 2-3 Page MRV Technical Report...")
    report_paths = generate_mrv_reports(base_dir=base_dir)
    print(f"  + Generated DOCX report: {report_paths['docx']}")
    print(f"  + Generated PDF report:  {report_paths['pdf']}")

    elapsed = time.time() - start_time
    print("\n" + "=" * 80)
    print(f"  PIPELINE COMPLETED SUCCESSFULLY IN {elapsed:.2f} SECONDS")
    print("=" * 80)
    print("Generated Artifacts:")
    print(f"  1. Raw Extracted CSV:          {raw_csv}")
    print(f"  2. DayCent Extracted Workbook: {daycent_xlsx}")
    print(f"  3. QAQC Audit Log Workbook:    {audit_log_xlsx}")
    print(f"  4. Manual Accuracy Audit:      {acc_out} (Match Rate: {match_rate:.1f}%)")
    print(f"  5. MRV Technical Report DOCX:  {report_paths['docx']}")
    print(f"  6. MRV Technical Report PDF:   {report_paths['pdf']}")
    print("=" * 80 + "\n")


if __name__ == "__main__":
    main()
