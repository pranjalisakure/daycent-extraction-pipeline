"""
DayCent AI-Assisted Extraction Pipeline
Module: src/qaqc.py

Runs automated 5-rule QAQC validation checks on outputs/raw_extracted.csv,
standardizes units & depth intervals, flags anomalies, and outputs:
  1. outputs/DayCent_Extracted_Data.xlsx (Master_All_Data + 7 DayCent category sheets, styled with openpyxl)
  2. outputs/QAQC_Audit_Log.xlsx (Detailed log: Check_ID, Paper, Treatment, Variable, Status, Detail, Action)
"""

import re
import logging
from pathlib import Path
from typing import List, Dict, Any, Tuple, Optional
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
    datefmt="%H:%M:%S"
)
logger = logging.getLogger("qaqc")


# =============================================================================
# DOCUMENTED METHODS FACTOR REGISTRY (Rule 5 Cross-Consistency)
# =============================================================================
METHODS_FACTORS = {
    "Ghosh_2017": {
        "Baseline/All", "Lowland", "Upland", "RW", "RWRC", "MW", "MWMC",
        "CT", "RDF", "ORG", "R-W", "R-W-R-C", "M-W", "M-W-M-C"
    },
    "Pandey_2012": {
        "Baseline/All", "RCT", "RNT", "WCT", "WNT"
    },
    "Sarkar_2011": {
        "Baseline/All", "TR", "DR", "W", "F", "TWF", "DWF", "Wheat",
        "T1", "T2", "T3", "T4", "t0", "t1",
        "r0w0", "r0w1", "r1w0", "r1w1",
        "N0", "N40", "N60", "N80", "N100", "N120"
    }
}

# DayCent Plausible Bounds (Rule 1)
PLAUSIBLE_BOUNDS = {
    "ph": (3.5, 10.5, "pH units"),
    "bulk_density": (0.8, 2.0, "g/cm3"),
    "end_bd": (0.8, 2.0, "g/cm3"),
    "sand_pct": (0.0, 100.0, "%"),
    "silt_pct": (0.0, 100.0, "%"),
    "clay_pct": (0.0, 100.0, "%"),
    "end_soc": (0.5, 30.0, "g kg-1"),   # evaluated after % -> g kg-1 standardization
    "n_rate": (0.0, 500.0, "kg/ha"),
    "p_rate": (0.0, 300.0, "kg/ha"),
    "k_rate": (0.0, 300.0, "kg/ha"),
    "elevation": (-100.0, 5000.0, "m"),
    "hydraulic_conductivity": (0.01, 500.0, "cm/day"),
}


def clean_numeric_value(val_str: Any) -> Optional[float]:
    """Extract primary float value from string (handles '~3700', '1.51 ± 0.01', etc.)."""
    if val_str is None or pd.isna(val_str):
        return None
    val_str = str(val_str).strip().lstrip("~")
    if not val_str or val_str.upper() in ["N/A", "NONE", "NAN"]:
        return None
    match_pm = re.match(r"^([+-]?\d+(?:\.\d+)?)\s*(?:±|\+\/-)", val_str)
    if match_pm:
        try:
            return float(match_pm.group(1))
        except ValueError:
            pass
    match_num = re.search(r"[+-]?\d+(?:\.\d+)?", val_str)
    if match_num:
        try:
            return float(match_num.group(0))
        except ValueError:
            return None
    return None


def is_treatment_consistent(paper: str, treatment: str) -> bool:
    """Verify composite treatment token parts against documented methods factors."""
    allowed = METHODS_FACTORS.get(paper, set())
    if treatment in allowed:
        return True
    parts = [p for p in re.split(r"[-/]", treatment) if p]
    return bool(parts) and all(p in allowed for p in parts)


def run_qaqc_pipeline(
    input_csv_path: Path,
    output_excel_path: Path,
    audit_log_path: Path
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """
    Executes all 5 mandatory QAQC checks, produces cleaned master data,
    and writes styled Excel workbooks for DayCent data and QAQC audit log.
    """
    logger.info(f"Loading raw extracted data from {input_csv_path}...")
    df = pd.read_csv(input_csv_path, dtype=str).fillna("")

    audit_logs: List[Dict[str, str]] = []
    check_counter = 1

    def add_log(paper: str, treatment: str, variable: str, status: str, detail: str, action: str, check_prefix: str = "CHK"):
        nonlocal check_counter
        check_id = f"{check_prefix}-{check_counter:04d}"
        check_counter += 1
        audit_logs.append({
            "Check_ID": check_id,
            "Paper": paper,
            "Treatment": treatment,
            "Variable": variable,
            "Status": status,
            "Detail": detail,
            "Action": action
        })

    cleaned_records = []

    # =========================================================================
    # RULE 3 (Part A): Depth Standardization (Meter to cm) & Inverted Depth Catch
    # =========================================================================
    logger.info("Executing Rule 3: Depth interval standardization & anomaly detection...")
    for _, row in df.iterrows():
        r = row.to_dict()
        depth_orig = r.get("depth_cm", "").strip()

        m_match = re.search(r"(\d+(?:\.\d+)?)\s*[-–]\s*(\d+(?:\.\d+)?)\s*m\b", depth_orig, re.IGNORECASE)
        if m_match:
            d_start_m = float(m_match.group(1))
            d_end_m = float(m_match.group(2))
            d_start_cm = int(round(d_start_m * 100))
            d_end_cm = int(round(d_end_m * 100))
            standardized_depth = f"{d_start_cm}-{d_end_cm} cm"
            r["depth_cm"] = standardized_depth

            add_log(
                paper=r["paper_name"],
                treatment=r["treatment"],
                variable="depth_cm",
                status="FIXED",
                detail=f"Converted meter depth notation '{depth_orig}' to standard centimeter interval '{standardized_depth}'.",
                action=f"Updated depth_cm to '{standardized_depth}'.",
                check_prefix="RULE3-DEPTH"
            )
        else:
            # Check for inverted depth typo e.g. Sarkar_2011 p. 267 "150-30 cm"
            cm_match = re.match(r"^(\d+(?:\.\d+)?)\s*[-–]\s*(\d+(?:\.\d+)?)\s*(?:cm)?$", depth_orig, re.IGNORECASE)
            if cm_match:
                d_s, d_e = float(cm_match.group(1)), float(cm_match.group(2))
                if d_s >= d_e:
                    add_log(
                        paper=r["paper_name"],
                        treatment=r["treatment"],
                        variable="depth_cm",
                        status="FAIL",
                        detail=f"Inverted/malformed soil depth interval '{depth_orig}' (top depth {d_s:g} >= bottom depth {d_e:g}; source printing typo vs 15-30 cm in tables).",
                        action="FLAGGED AS FAIL FOR HUMAN REVIEW: Exclude malformed text reference; retain tabular 15-30 cm interval.",
                        check_prefix="RULE3-DEPTH"
                    )
                elif not depth_orig.endswith("cm"):
                    r["depth_cm"] = f"{depth_orig} cm"

        cleaned_records.append(r)

    # =========================================================================
    # RULE 4: Unit Standardization (SOC in % -> g kg-1)
    # =========================================================================
    logger.info("Executing Rule 4: Unit standardization for Soil Organic Carbon (SOC)...")
    for r in cleaned_records:
        var = r.get("variable", "")
        unit = r.get("unit", "").strip()
        val_str = r.get("value", "").strip()

        if var in ["end_soc", "soc", "organic_carbon", "toc"]:
            if "%" in unit:
                num_val = clean_numeric_value(val_str)
                if num_val is not None:
                    converted_val = round(num_val * 10.0, 2)
                    r["value"] = str(converted_val)
                    r["unit"] = "g kg-1"
                    add_log(
                        paper=r["paper_name"],
                        treatment=r["treatment"],
                        variable=var,
                        status="FIXED",
                        detail=f"Converted SOC from {num_val}% to {converted_val} g kg-1 (multiplied by 10).",
                        action="Standardized unit to 'g kg-1' and updated value in DayCent master dataset.",
                        check_prefix="RULE4-SOC"
                    )
            elif unit == "g/kg":
                r["unit"] = "g kg-1"
                add_log(
                    paper=r["paper_name"],
                    treatment=r["treatment"],
                    variable=var,
                    status="FIXED",
                    detail=f"Normalized SOC unit notation from 'g/kg' to standard 'g kg-1' (value = {val_str}).",
                    action="Normalized unit string to 'g kg-1'.",
                    check_prefix="RULE4-SOC"
                )
            elif unit == "g kg-1":
                add_log(
                    paper=r["paper_name"],
                    treatment=r["treatment"],
                    variable=var,
                    status="PASS",
                    detail=f"SOC value '{val_str}' is already in standard DayCent unit 'g kg-1'.",
                    action="Retained verbatim value and unit.",
                    check_prefix="RULE4-SOC"
                )

    # =========================================================================
    # RULE 1: Plausible Range Validation
    # =========================================================================
    logger.info("Executing Rule 1: Plausible range validation (pH, bulk density, SOC, texture, NPK, yields)...")
    for r in cleaned_records:
        var = r.get("variable", "")
        val_str = r.get("value", "")
        paper = r.get("paper_name", "")
        treatment = r.get("treatment", "")

        if var in PLAUSIBLE_BOUNDS:
            min_val, max_val, expected_unit = PLAUSIBLE_BOUNDS[var]
            num_val = clean_numeric_value(val_str)

            if num_val is not None:
                if min_val <= num_val <= max_val:
                    add_log(
                        paper=paper,
                        treatment=treatment,
                        variable=var,
                        status="PASS",
                        detail=f"Value {num_val} is within plausible DayCent range [{min_val}, {max_val}] {expected_unit}.",
                        action="Accepted for DayCent parameterization.",
                        check_prefix="RULE1-RANGE"
                    )
                else:
                    is_pandey_bd_typo = (paper == "Pandey_2012" and var in ["bulk_density", "end_bd"] and abs(num_val - 2.53) < 0.05)
                    if is_pandey_bd_typo:
                        detail_msg = (
                            f"Bulk density value {num_val} g/cm3 exceeds realistic agricultural soil upper bound of {max_val} g/cm3. "
                            f"Confirmed printing typo in Pandey_2012 Table 1 (RNT-WNT 2009; approaches mineral particle density 2.65 g/cm3)."
                        )
                        action_msg = "FLAGGED AS FAIL FOR HUMAN REVIEW: Exclude from DayCent initialization; require human correction."
                    else:
                        detail_msg = f"Value {num_val} falls outside realistic DayCent bounds [{min_val}, {max_val}] {expected_unit}."
                        action_msg = "FLAGGED AS FAIL FOR HUMAN REVIEW: Verify against source PDF."

                    add_log(
                        paper=paper,
                        treatment=treatment,
                        variable=var,
                        status="FAIL",
                        detail=detail_msg,
                        action=action_msg,
                        check_prefix="RULE1-RANGE"
                    )
        elif var == "grain_yield":
            # Validate multi-year yield tokens (e.g., "~3700 (2009); ~4470 (2010)" or "3983 (2001); 4069 (2002)")
            yield_nums = [float(x) for x in re.findall(r"(?<!\()\b\d{3,5}(?:\.\d+)?\b(?!\))", val_str.replace("~", ""))]
            if yield_nums:
                out_of_bounds = [y for y in yield_nums if not (200.0 <= y <= 15000.0)]
                if not out_of_bounds:
                    add_log(
                        paper=paper,
                        treatment=treatment,
                        variable=var,
                        status="PASS",
                        detail=f"All grain yield values {yield_nums} kg/ha are within plausible cereal bounds [200, 15000] kg/ha.",
                        action="Accepted for crop calibration/validation.",
                        check_prefix="RULE1-RANGE"
                    )
                else:
                    add_log(
                        paper=paper,
                        treatment=treatment,
                        variable=var,
                        status="FAIL",
                        detail=f"Grain yield value(s) {out_of_bounds} kg/ha fall outside expected cereal range [200, 15000] kg/ha.",
                        action="FLAGGED AS FAIL FOR HUMAN REVIEW: Verify units/numbers.",
                        check_prefix="RULE1-RANGE"
                    )

    # =========================================================================
    # RULE 2: Soil Texture Sum Check (Sand + Silt + Clay = 100% ± 1.5%)
    # =========================================================================
    logger.info("Executing Rule 2: Soil texture percentage summation check...")
    cleaned_df = pd.DataFrame(cleaned_records)
    texture_groups = cleaned_df[cleaned_df["variable"].isin(["sand_pct", "silt_pct", "clay_pct"])].groupby(
        ["paper_name", "site_name", "treatment", "depth_cm", "category"]
    )

    for (paper, site, treatment, depth, cat), group in texture_groups:
        var_dict = {row["variable"]: clean_numeric_value(row["value"]) for _, row in group.iterrows()}
        sand, silt, clay = var_dict.get("sand_pct"), var_dict.get("silt_pct"), var_dict.get("clay_pct")

        if sand is not None and silt is not None and clay is not None:
            tex_sum = sand + silt + clay
            if 98.5 <= tex_sum <= 101.5:
                add_log(
                    paper=paper,
                    treatment=treatment,
                    variable="texture_sum",
                    status="PASS",
                    detail=f"[{cat}, {depth}] Sand ({sand}%) + Silt ({silt}%) + Clay ({clay}%) = {tex_sum:.2f}%, within 100% ± 1.5%.",
                    action="Validated for DayCent soil texture parameterization.",
                    check_prefix="RULE2-TEXTURE"
                )
            else:
                add_log(
                    paper=paper,
                    treatment=treatment,
                    variable="texture_sum",
                    status="FAIL",
                    detail=f"[{cat}, {depth}] Texture sum equals {tex_sum:.2f}%, violating 100% ± 1.5% tolerance.",
                    action="FLAGGED AS FAIL: Verify soil particle size distribution.",
                    check_prefix="RULE2-TEXTURE"
                )

    # =========================================================================
    # RULE 3 (Part B): Non-Overlapping Depths Profile Continuity Check
    # =========================================================================
    logger.info("Executing Rule 3: Multi-layer profile non-overlapping depth validation...")
    for paper in cleaned_df["paper_name"].unique():
        paper_df = cleaned_df[cleaned_df["paper_name"] == paper]
        valid_layers = []
        for d in paper_df["depth_cm"].unique():
            m = re.match(r"^(\d+(?:\.\d+)?)\s*[-–]\s*(\d+(?:\.\d+)?)\s*cm$", str(d).strip(), re.IGNORECASE)
            if m:
                s_d, e_d = float(m.group(1)), float(m.group(2))
                if s_d < e_d:
                    valid_layers.append((s_d, e_d, d))

        if len(valid_layers) > 1:
            sorted_layers = sorted(list(set(valid_layers)), key=lambda x: x[0])
            overlaps = any(sorted_layers[i][0] < sorted_layers[i-1][1] for i in range(1, len(sorted_layers)))
            layer_str = ", ".join([l[2] for l in sorted_layers])
            if not overlaps:
                add_log(
                    paper=paper,
                    treatment="Baseline/All",
                    variable="depth_profile",
                    status="PASS",
                    detail=f"Valid soil depth layers [{layer_str}] are monotonically increasing and non-overlapping.",
                    action="Approved for multi-layer DayCent profile discretization.",
                    check_prefix="RULE3-PROFILE"
                )
            else:
                add_log(
                    paper=paper,
                    treatment="Baseline/All",
                    variable="depth_profile",
                    status="FAIL",
                    detail=f"Overlapping soil depth intervals detected across layers: [{layer_str}].",
                    action="FLAGGED AS FAIL: Resolve overlapping layer intervals.",
                    check_prefix="RULE3-PROFILE"
                )

    # =========================================================================
    # RULE 5: Cross-Consistency Check (Treatments vs. Documented Methods)
    # =========================================================================
    logger.info("Executing Rule 5: Cross-consistency check of experimental treatments...")
    for paper in cleaned_df["paper_name"].unique():
        extracted_treatments = sorted(cleaned_df[cleaned_df["paper_name"] == paper]["treatment"].unique())
        for trt in extracted_treatments:
            if is_treatment_consistent(paper, trt):
                add_log(
                    paper=paper,
                    treatment=trt,
                    variable="treatment_code",
                    status="PASS",
                    detail=f"Treatment code '{trt}' cross-verified against experimental design factors in {paper} methods.",
                    action="Validated for treatment-level modeling.",
                    check_prefix="RULE5-TREAT"
                )
            else:
                add_log(
                    paper=paper,
                    treatment=trt,
                    variable="treatment_code",
                    status="FAIL",
                    detail=f"Treatment code '{trt}' not recognized in {paper} documented methods protocol.",
                    action="FLAGGED AS FAIL: Cross-check treatment label against source text.",
                    check_prefix="RULE5-TREAT"
                )

    audit_df = pd.DataFrame(audit_logs)
    logger.info(f"Generated {len(audit_df)} QAQC audit log checks. Status breakdown:\n{audit_df['Status'].value_counts().to_string()}")

    output_excel_path.parent.mkdir(parents=True, exist_ok=True)
    audit_log_path.parent.mkdir(parents=True, exist_ok=True)

    export_styled_daycent_workbook(cleaned_df, output_excel_path)
    export_styled_audit_log(audit_df, audit_log_path)

    return cleaned_df, audit_df


# =============================================================================
# OPENPYXL STYLING & EXCEL EXPORT
# =============================================================================

HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
HEADER_FILL_PRIMARY = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
HEADER_FILL_SECONDARY = PatternFill(start_color="2E75B6", end_color="2E75B6", fill_type="solid")
DATA_FONT = Font(name="Calibri", size=10, color="000000")
ZEBRA_FILL = PatternFill(start_color="F2F5F8", end_color="F2F5F8", fill_type="solid")
WHITE_FILL = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

STATUS_FILL_PASS = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
STATUS_FONT_PASS = Font(name="Calibri", size=10, bold=True, color="276A3C")

STATUS_FILL_FIXED = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
STATUS_FONT_FIXED = Font(name="Calibri", size=10, bold=True, color="1F4E79")

STATUS_FILL_FAIL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
STATUS_FONT_FAIL = Font(name="Calibri", size=10, bold=True, color="C00000")

THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9")
)


def apply_table_styling(ws, header_fill=HEADER_FILL_PRIMARY):
    """Apply typography, borders, zebra striping, status color badges, and column autosizing."""
    ws.views.sheetView[0].showGridLines = True
    max_row = ws.max_row
    max_col = ws.max_column

    for col_idx in range(1, max_col + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = HEADER_FONT
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for row_idx in range(2, max_row + 1):
        ws.row_dimensions[row_idx].height = 20
        row_fill = ZEBRA_FILL if (row_idx % 2 == 0) else WHITE_FILL

        for col_idx in range(1, max_col + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = DATA_FONT
            cell.border = THIN_BORDER
            cell.fill = row_fill

            val_str = str(cell.value or "")
            header_name = str(ws.cell(row=1, column=col_idx).value or "").lower()
            if header_name in ["status", "unit", "depth_cm", "treatment", "check_id", "variable"]:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

            if val_str == "PASS":
                cell.fill = STATUS_FILL_PASS
                cell.font = STATUS_FONT_PASS
            elif val_str == "FIXED":
                cell.fill = STATUS_FILL_FIXED
                cell.font = STATUS_FONT_FIXED
            elif val_str == "FAIL":
                cell.fill = STATUS_FILL_FAIL
                cell.font = STATUS_FONT_FAIL

    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = max((len(str(cell.value or "")) for cell in col), default=0)
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 62)


def export_styled_daycent_workbook(df: pd.DataFrame, output_path: Path):
    """Exports multi-sheet DayCent workbook: Master_All_Data + 7 DayCent category sheets."""
    logger.info(f"Writing styled DayCent Excel workbook to {output_path}...")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    categories = [
        "Master_All_Data",
        "Site and location",
        "Initial Soil layers",
        "Crop and rotation",
        "Tillage",
        "Fertiliser and organic inputs",
        "Irrigation",
        "End soil layers"
    ]

    for cat_name in categories:
        safe_sheet_name = cat_name.replace(" ", "_")[:31]
        ws = wb.create_sheet(title=safe_sheet_name)
        sub_df = df.copy() if cat_name == "Master_All_Data" else df[df["category"] == cat_name].copy()

        headers = list(sub_df.columns)
        ws.append(headers)
        for _, row in sub_df.iterrows():
            ws.append([row[h] for h in headers])

        fill = HEADER_FILL_PRIMARY if cat_name == "Master_All_Data" else HEADER_FILL_SECONDARY
        apply_table_styling(ws, header_fill=fill)

    try:
        wb.save(output_path)
        logger.info(f"Saved multi-sheet DayCent workbook ({len(wb.sheetnames)} sheets) to {output_path}")
    except PermissionError:
        alt_path = output_path.with_name(f"{output_path.stem}_updated{output_path.suffix}")
        wb.save(alt_path)
        logger.warning(f"Permission denied on {output_path} (file is open in another program). Saved updated workbook to {alt_path}")


def export_styled_audit_log(audit_df: pd.DataFrame, output_path: Path):
    """Exports styled QAQC Audit Log workbook."""
    logger.info(f"Writing styled QAQC Audit Log to {output_path}...")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "QAQC_Audit_Log"

    headers = ["Check_ID", "Paper", "Treatment", "Variable", "Status", "Detail", "Action"]
    ws.append(headers)
    for _, row in audit_df.iterrows():
        ws.append([row[h] for h in headers])

    apply_table_styling(ws, header_fill=HEADER_FILL_PRIMARY)
    try:
        wb.save(output_path)
        logger.info(f"Saved styled QAQC Audit Log ({len(audit_df)} records) to {output_path}")
    except PermissionError:
        alt_path = output_path.with_name(f"{output_path.stem}_updated{output_path.suffix}")
        wb.save(alt_path)
        logger.warning(f"Permission denied on {output_path} (file is open in another program). Saved updated audit log to {alt_path}")


if __name__ == "__main__":
    base_dir = Path(__file__).resolve().parent.parent
    csv_in = base_dir / "outputs" / "raw_extracted.csv"
    xlsx_out = base_dir / "outputs" / "DayCent_Extracted_Data.xlsx"
    audit_out = base_dir / "outputs" / "QAQC_Audit_Log.xlsx"
    run_qaqc_pipeline(csv_in, xlsx_out, audit_out)
