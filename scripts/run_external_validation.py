from __future__ import annotations

import importlib.util
import sys
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill


PROJECT = Path(__file__).resolve().parents[1]
RAW_DATA = PROJECT / "data"
RUN_DIR = PROJECT / "results" / "semester_runs"
EXTERNAL_RUN_DIR = PROJECT / "results" / "external_validation_runs"
OUT = PROJECT / "results" / "external_validation_full.xlsx"

SEMESTERS = ["S1", "S2", "S3"]
GRADE_ORDER = ["Grade D", "Grade C", "Grade B", "Grade A"]
RESTRICTION_ORDER = ["VI", "I", "FI", "F", "A", "FA", "VA"]
RELIABILITY_ORDER = ["L", "M", "C", "AC", "VC"]


def load_pipeline_module():
    spec = importlib.util.spec_from_file_location("temporal_z_mabac_pipeline", PROJECT / "src" / "temporal_z_mabac_pipeline.py")
    if spec is None or spec.loader is None:
        raise RuntimeError("Cannot load design_survey_assessment.py")
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


def style_sheet(ws, fill: str = "1F4E79") -> None:
    header_fill = PatternFill("solid", fgColor=fill)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for col in ws.columns:
        width = max(len(str(cell.value)) if cell.value is not None else 0 for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 12), 42)


def read_first_sheet(path: Path) -> pd.DataFrame:
    return normalize_input_columns(pd.read_excel(path, sheet_name=pd.ExcelFile(path).sheet_names[0]))


DISPLAY_TO_INTERNAL_COLUMNS = {
    "Student ID": "Student_ID",
    "Group ID": "Group_ID",
    "Target ID": "Target_ID",
    "Target Type": "Target_Type",
    "Evaluator ID": "Evaluator_ID",
    "Evaluator Type": "Evaluator_Type",
    "Criterion ID": "Criterion_ID",
    "Restriction A": "Restriction_A",
    "Reliability B": "Reliability_B",
    "Raw Text Comments": "Raw_Text_Comments",
    "Official Rank": "Official_Rank",
    "Official Course Score 100": "Official_Course_Score_100",
    "Official Grade Band": "Official_Grade_Band",
    "Reference Rank": "Reference_Rank",
    "Reference Final Score": "Reference_Final_Score",
    "Reference Grade Band": "Reference_Grade_Band",
    "Record ID": "Record_ID",
    "Target type": "Target_type",
    "Evaluator type": "Evaluator_type",
    "Used In Current Model": "Used_in_current_model",
    "LLM A": "LLM_A",
    "LLM B": "LLM_B",
    "Human A": "Human_A",
    "Human B": "Human_B",
    "LLM Z Score": "LLM_Z_score",
    "Human Z Score": "Human_Z_score",
    "LLM Adjusted Score": "LLM_Adjusted_score",
    "Human Adjusted Score": "Human_Adjusted_score",
}


def normalize_input_columns(frame: pd.DataFrame) -> pd.DataFrame:
    return frame.rename(columns={column: DISPLAY_TO_INTERNAL_COLUMNS.get(str(column), column) for column in frame.columns})


def reference_criteria_frame() -> pd.DataFrame:
    for path in RUN_DIR.glob("*/*.xlsx"):
        try:
            xl = pd.ExcelFile(path)
        except Exception:
            continue
        if "Criteria_Weights" in xl.sheet_names:
            return normalize_input_columns(pd.read_excel(path, sheet_name="Criteria_Weights"))
    main_dataset = RAW_DATA / "anonymized_assessment_stream.xlsx"
    if main_dataset.exists() and "Criteria_Weights" in pd.ExcelFile(main_dataset).sheet_names:
        return normalize_input_columns(pd.read_excel(main_dataset, sheet_name="Criteria_Weights"))
    raise FileNotFoundError("No Criteria_Weights sheet found in existing semester outputs.")


def student_map_from_official(official: pd.DataFrame) -> pd.DataFrame:
    students = official[["Student_ID", "Group_ID"]].drop_duplicates().copy()
    students["Sort_Key"] = students["Student_ID"].astype(str).str.replace("S", "", regex=False).astype(int)
    students = students.sort_values("Sort_Key").drop(columns=["Sort_Key"])
    return pd.DataFrame(
        {
            "Student_ID": students["Student_ID"],
            "Name": students["Student_ID"],
            "Group_ID": students["Group_ID"],
            "Not_Used_1": "Not used by model",
            "Not_Used_2": "Not used by model",
            "Anonymized_Label": "Anonymized",
        }
    )


def build_external_model_run(module, semester: str, criteria: pd.DataFrame) -> dict[str, Path]:
    official = read_first_sheet(RAW_DATA / f"real_course_results_{semester}.xlsx")
    stream = read_first_sheet(RAW_DATA / f"real_assessment_stream_{semester}.xlsx")
    dataset_path = EXTERNAL_RUN_DIR / semester / "anonymized_assessment_stream_for_external_validation.xlsx"
    report_path = EXTERNAL_RUN_DIR / semester / "temporal_z_mabac_final_report.xlsx"
    analysis_path = EXTERNAL_RUN_DIR / semester / "temporal_z_mabac_validation_analysis.xlsx"
    dataset_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(dataset_path, engine="openpyxl") as writer:
        criteria.to_excel(writer, sheet_name="Criteria_Weights", index=False)
        stream.to_excel(writer, sheet_name="Assessment_Stream", index=False)
        student_map_from_official(official).to_excel(writer, sheet_name="Student_Group_Map", index=False)
        for ws in writer.sheets.values():
            style_sheet(ws, fill="5B7F95")
    dataset = module.read_dataset(dataset_path)
    result = module.run_analysis(dataset)
    module.write_report(report_path, result.final_report)
    module.write_analysis(analysis_path, result)
    return {"dataset": dataset_path, "report": report_path, "analysis": analysis_path}


def find_final_report_path(semester: str) -> Path:
    for path in (EXTERNAL_RUN_DIR / semester).glob("*.xlsx"):
        try:
            sheets = pd.ExcelFile(path).sheet_names
        except Exception:
            continue
        if sheets == ["Final_Report"]:
            return path
    raise FileNotFoundError(f"Final report workbook not found for {semester}")


def clean_number(value: object, digits: int = 4) -> float:
    if pd.isna(value):
        return float("nan")
    return round(float(value), digits)


def strength_label(value: float) -> str:
    if pd.isna(value):
        return "not interpretable"
    value = abs(float(value))
    if value >= 0.90:
        return "strong"
    if value >= 0.75:
        return "moderate to strong"
    if value >= 0.50:
        return "moderate"
    return "weak"


def top_overlap(left: pd.DataFrame, right: pd.DataFrame, k: int) -> int:
    return len(set(left.nsmallest(k, "Official_Rank")["Student_ID"]) & set(right.nsmallest(k, "Model_Rank")["Student_ID"]))


def grade_distance(row: pd.Series) -> int:
    index = {grade: idx for idx, grade in enumerate(GRADE_ORDER)}
    return abs(index.get(str(row["Official_Grade_Band"]), -1) - index.get(str(row["Model_Grade_Band"]), -1))


def course_records_for_semester(module, semester: str) -> pd.DataFrame:
    official_path = RAW_DATA / f"real_course_results_{semester}.xlsx"
    model_path = find_final_report_path(semester)
    official = read_first_sheet(official_path).rename(
        columns={
            "Reference_Rank": "Reference_Model_Rank",
            "Reference_Final_Score": "Reference_Model_Final_Score",
            "Reference_Grade_Band": "Reference_Model_Grade_Band",
        }
    )
    model = pd.read_excel(model_path, sheet_name="Final_Report").rename(
        columns={
            "Rank": "Model_Rank",
            "Final_Score": "Model_Final_Score",
            "Grade_Band": "Model_Grade_Band",
        }
    )
    merged = official.merge(
        model[["Student_ID", "Model_Rank", "Model_Final_Score", "Model_Grade_Band"]],
        on="Student_ID",
        how="inner",
    )
    merged.insert(0, "Semester", semester)
    merged["Rank_Difference_Official_minus_Model"] = merged["Official_Rank"].astype(float) - merged["Model_Rank"].astype(float)
    merged["Abs_Rank_Difference"] = merged["Rank_Difference_Official_minus_Model"].abs()
    merged["Grade_Band_Match"] = merged["Official_Grade_Band"].astype(str).eq(merged["Model_Grade_Band"].astype(str))
    merged["Grade_Band_Distance"] = merged.apply(grade_distance, axis=1)
    merged["Reference_Rank_Matches_Current_Model"] = merged["Reference_Model_Rank"].astype(float).eq(merged["Model_Rank"].astype(float))
    merged["Reference_Score_Matches_Current_Model"] = np.isclose(
        merged["Reference_Model_Final_Score"].astype(float),
        merged["Model_Final_Score"].astype(float),
        atol=1e-9,
    )
    merged["Reference_Band_Matches_Current_Model"] = merged["Reference_Model_Grade_Band"].astype(str).eq(merged["Model_Grade_Band"].astype(str))
    return merged[
        [
            "Semester",
            "Student_ID",
            "Group_ID",
            "Official_Rank",
            "Model_Rank",
            "Rank_Difference_Official_minus_Model",
            "Abs_Rank_Difference",
            "Official_Course_Score_100",
            "Model_Final_Score",
            "Official_Grade_Band",
            "Model_Grade_Band",
            "Grade_Band_Match",
            "Grade_Band_Distance",
            "Reference_Rank_Matches_Current_Model",
            "Reference_Score_Matches_Current_Model",
            "Reference_Band_Matches_Current_Model",
        ]
    ]


def course_summary_for_records(module, records: pd.DataFrame) -> pd.DataFrame:
    rows: list[dict[str, object]] = []
    for semester, frame in records.groupby("Semester", sort=False):
        model_order = frame.rename(columns={"Model_Rank": "Model_Rank_For_Top"})
        rank_rho = clean_number(module.spearman_correlation(frame["Official_Rank"], frame["Model_Rank"]))
        score_r = clean_number(module.pearson_correlation(frame["Official_Course_Score_100"], frame["Model_Final_Score"]))
        score_rho = clean_number(module.spearman_correlation(frame["Official_Course_Score_100"], frame["Model_Final_Score"]))
        band_match = clean_number(frame["Grade_Band_Match"].mean())
        band_kappa = clean_number(module.cohen_kappa(frame["Model_Grade_Band"], frame["Official_Grade_Band"], GRADE_ORDER, weighting="quadratic"))
        rows.extend(
            [
                {
                    "Semester": semester,
                    "N": len(frame),
                    "Metric": "Spearman correlation between official rank and temporal Z-MABAC rank",
                    "Value": rank_rho,
                    "Interpretation": f"{strength_label(rank_rho)} rank-level criterion-related alignment.",
                },
                {
                    "Semester": semester,
                    "N": len(frame),
                    "Metric": "Pearson correlation between official 100-point score and temporal Z-MABAC score",
                    "Value": score_r,
                    "Interpretation": f"{strength_label(score_r)} score-level convergent alignment.",
                },
                {
                    "Semester": semester,
                    "N": len(frame),
                    "Metric": "Spearman correlation between official 100-point score and temporal Z-MABAC score",
                    "Value": score_rho,
                    "Interpretation": f"{strength_label(score_rho)} rank-order association using score columns.",
                },
                {
                    "Semester": semester,
                    "N": len(frame),
                    "Metric": "Grade-band exact match rate",
                    "Value": band_match,
                    "Interpretation": f"{int(frame['Grade_Band_Match'].sum())}/{len(frame)} model grade bands match the official grade bands.",
                },
                {
                    "Semester": semester,
                    "N": len(frame),
                    "Metric": "Grade-band quadratic weighted kappa",
                    "Value": band_kappa,
                    "Interpretation": f"{strength_label(band_kappa)} chance-corrected ordinal agreement for grade bands.",
                },
                {
                    "Semester": semester,
                    "N": len(frame),
                    "Metric": "Top-three overlap",
                    "Value": top_overlap(frame, model_order.rename(columns={"Model_Rank_For_Top": "Model_Rank"}), 3),
                    "Interpretation": "Overlap between the three highest official and model-ranked students.",
                },
                {
                    "Semester": semester,
                    "N": len(frame),
                    "Metric": "Top-five overlap",
                    "Value": top_overlap(frame, model_order.rename(columns={"Model_Rank_For_Top": "Model_Rank"}), 5),
                    "Interpretation": "Overlap between the five highest official and model-ranked students.",
                },
                {
                    "Semester": semester,
                    "N": len(frame),
                    "Metric": "Mean absolute rank difference",
                    "Value": clean_number(frame["Abs_Rank_Difference"].mean()),
                    "Interpretation": "Lower is better; individual differences still require inspection.",
                },
                {
                    "Semester": semester,
                    "N": len(frame),
                    "Metric": "Maximum absolute rank difference",
                    "Value": clean_number(frame["Abs_Rank_Difference"].max()),
                    "Interpretation": "Largest individual discrepancy between official and model ranks.",
                },
            ]
        )
    pooled = records.copy()
    rows.extend(
        [
            {
                "Semester": "Pooled S1-S3",
                "N": len(pooled),
                "Metric": "Spearman correlation between official rank and temporal Z-MABAC rank",
                "Value": clean_number(module.spearman_correlation(pooled["Official_Rank"], pooled["Model_Rank"])),
                "Interpretation": "Descriptive pooled check; semester cohorts are not merged for grading decisions.",
            },
            {
                "Semester": "Pooled S1-S3",
                "N": len(pooled),
                "Metric": "Pearson correlation between official 100-point score and temporal Z-MABAC score",
                "Value": clean_number(module.pearson_correlation(pooled["Official_Course_Score_100"], pooled["Model_Final_Score"])),
                "Interpretation": "Descriptive pooled score alignment across all matched student records.",
            },
            {
                "Semester": "Pooled S1-S3",
                "N": len(pooled),
                "Metric": "Grade-band exact match rate",
                "Value": clean_number(pooled["Grade_Band_Match"].mean()),
                "Interpretation": f"{int(pooled['Grade_Band_Match'].sum())}/{len(pooled)} model grade bands match official grade bands.",
            },
            {
                "Semester": "Pooled S1-S3",
                "N": len(pooled),
                "Metric": "Mean absolute rank difference",
                "Value": clean_number(pooled["Abs_Rank_Difference"].mean()),
                "Interpretation": "Descriptive pooled individual rank displacement.",
            },
        ]
    )
    return pd.DataFrame(rows)


def label_records_for_semester(semester: str) -> pd.DataFrame:
    path = RAW_DATA / f"real_human_labels_{semester}.xlsx"
    frame = read_first_sheet(path)
    frame.insert(0, "Semester", semester)
    frame["Restriction_Label_Match"] = frame["LLM_A"].astype(str).eq(frame["Human_A"].astype(str))
    frame["Reliability_Label_Match"] = frame["LLM_B"].astype(str).eq(frame["Human_B"].astype(str))
    frame["Z_Score_Difference"] = frame["LLM_Z_score"].astype(float) - frame["Human_Z_score"].astype(float)
    frame["Adjusted_Score_Difference"] = frame["LLM_Adjusted_score"].astype(float) - frame["Human_Adjusted_score"].astype(float)
    return frame


def label_summary_for_records(module, records: pd.DataFrame) -> pd.DataFrame:
    rows: list[dict[str, object]] = []
    subsets: list[tuple[str, str, pd.DataFrame]] = []
    for semester, frame in records.groupby("Semester", sort=False):
        subsets.append((semester, "All records", frame))
        if "Used_in_current_model" in frame.columns:
            subsets.append((semester, "Active C02/C10/C07/C15 records", frame[frame["Used_in_current_model"].astype(bool)]))
    subsets.append(("Pooled S1-S3", "All records", records))
    subsets.append(("Pooled S1-S3", "Active C02/C10/C07/C15 records", records[records["Used_in_current_model"].astype(bool)]))
    for semester, scope, frame in subsets:
        rows.extend(
            [
                {
                    "Semester": semester,
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Restriction-label exact agreement",
                    "Value": clean_number(frame["Restriction_Label_Match"].mean()),
                    "Interpretation": "Share of LLM restriction labels exactly matching human labels.",
                },
                {
                    "Semester": semester,
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Restriction-label Cohen kappa",
                    "Value": clean_number(module.cohen_kappa(frame["LLM_A"], frame["Human_A"], RESTRICTION_ORDER)),
                    "Interpretation": "Chance-corrected nominal agreement for restriction labels.",
                },
                {
                    "Semester": semester,
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Restriction-label quadratic weighted kappa",
                    "Value": clean_number(module.cohen_kappa(frame["LLM_A"], frame["Human_A"], RESTRICTION_ORDER, weighting="quadratic")),
                    "Interpretation": "Ordinal agreement for restriction labels.",
                },
                {
                    "Semester": semester,
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Reliability-label exact agreement",
                    "Value": clean_number(frame["Reliability_Label_Match"].mean()),
                    "Interpretation": "Share of LLM reliability labels exactly matching human labels.",
                },
                {
                    "Semester": semester,
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Reliability-label Cohen kappa",
                    "Value": clean_number(module.cohen_kappa(frame["LLM_B"], frame["Human_B"], RELIABILITY_ORDER)),
                    "Interpretation": "Chance-corrected nominal agreement for reliability labels.",
                },
                {
                    "Semester": semester,
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Reliability-label quadratic weighted kappa",
                    "Value": clean_number(module.cohen_kappa(frame["LLM_B"], frame["Human_B"], RELIABILITY_ORDER, weighting="quadratic")),
                    "Interpretation": "Ordinal agreement for reliability labels.",
                },
                {
                    "Semester": semester,
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Z-score Pearson correlation",
                    "Value": clean_number(module.pearson_correlation(frame["LLM_Z_score"], frame["Human_Z_score"])),
                    "Interpretation": "Score-level agreement after Z-number transformation.",
                },
                {
                    "Semester": semester,
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Adjusted-score Pearson correlation",
                    "Value": clean_number(module.pearson_correlation(frame["LLM_Adjusted_score"], frame["Human_Adjusted_score"])),
                    "Interpretation": "Score-level agreement after target attribution.",
                },
            ]
        )
    return pd.DataFrame(rows)


def evidence_assessment(course_summary: pd.DataFrame, label_summary: pd.DataFrame) -> pd.DataFrame:
    pooled_course = course_summary[course_summary["Semester"].eq("Pooled S1-S3")]
    pooled_label = label_summary[
        label_summary["Semester"].eq("Pooled S1-S3")
        & label_summary["Scope"].eq("Active C02/C10/C07/C15 records")
    ]
    def metric_value(frame: pd.DataFrame, metric: str) -> float:
        subset = frame[frame["Metric"].eq(metric)]
        return float(subset.iloc[0]["Value"]) if not subset.empty else float("nan")

    rank_rho = metric_value(pooled_course, "Spearman correlation between official rank and temporal Z-MABAC rank")
    score_r = metric_value(pooled_course, "Pearson correlation between official 100-point score and temporal Z-MABAC score")
    band_match = metric_value(pooled_course, "Grade-band exact match rate")
    restriction_kappa = metric_value(pooled_label, "Restriction-label quadratic weighted kappa")
    reliability_kappa = metric_value(pooled_label, "Reliability-label quadratic weighted kappa")
    rows = [
        {
            "Question": "Does the current evidence address independent course-result validity?",
            "Result": "Yes for the focal S3 case, with S1/S2 as supporting cohort evidence; alignment still varies by semester.",
            "Key_value": f"pooled rank rho={rank_rho:.4f}; pooled score r={score_r:.4f}; pooled band match={band_match:.4f}",
            "Manuscript_claim_supported": "Supports S3-centred criterion-related/convergent evidence plus supporting multi-semester reproducibility, not complete educational validity or cross-course generalization.",
        },
        {
            "Question": "Does the current evidence address LLM-human label agreement?",
            "Result": "Yes, for the supplied dataset-level annotation protocol.",
            "Key_value": f"active restriction weighted kappa={restriction_kappa:.4f}; active reliability weighted kappa={reliability_kappa:.4f}",
            "Manuscript_claim_supported": "Supports dataset-level label-agreement evidence, not universal automated compiler validation.",
        },
        {
            "Question": "Is the validation result strong enough for the current manuscript framing?",
            "Result": "Yes for feasibility, reproducibility, auditability, and bounded validation; no for claims of uniformly strong grading validity.",
            "Key_value": "S3 is the main validation case; S2 supports similar alignment; S1 remains executable but shows weak global rank/grade alignment and therefore highlights semester-specific calibration risk.",
            "Manuscript_claim_supported": "Feasibility, reproducibility, robustness, S3/S2 criterion-related evidence, diagnostic S1 evidence, and bounded LLM-human agreement.",
        },
    ]
    return pd.DataFrame(rows)


def build() -> None:
    module = load_pipeline_module()
    criteria = reference_criteria_frame()
    external_paths = {semester: build_external_model_run(module, semester, criteria) for semester in SEMESTERS}
    course_records = pd.concat([course_records_for_semester(module, semester) for semester in SEMESTERS], ignore_index=True)
    course_summary = course_summary_for_records(module, course_records)
    label_records = pd.concat([label_records_for_semester(semester) for semester in SEMESTERS], ignore_index=True)
    label_summary = label_summary_for_records(module, label_records)
    assessment = evidence_assessment(course_summary, label_summary)

    sheets = {
        "Course_Validity_Summary": course_summary,
        "Course_Validity_Records": course_records,
        "LLM_Human_Agreement_Summary": label_summary,
        "LLM_Human_Agreement_Records": label_records,
        "Evidence_Assessment": assessment,
        "External_Run_Files": pd.DataFrame(
            [
                {"Semester": semester, "Artifact": artifact, "Path": str(path)}
                for semester, paths in external_paths.items()
                for artifact, path in paths.items()
            ]
        ),
    }
    with pd.ExcelWriter(OUT, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            frame.to_excel(writer, sheet_name=name[:31], index=False)
            style_sheet(writer.sheets[name[:31]])
    print(OUT)


if __name__ == "__main__":
    build()
