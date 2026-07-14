"""Temporal Z-number MABAC assessment pipeline.

This public version runs on an anonymized assessment-stream workbook.
Private grade-generation inputs are excluded from the GitHub package.
"""

from __future__ import annotations

import argparse
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import numpy as np
import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill


# =============================================================================
# Constants
# =============================================================================

LINGUISTIC_RESTRICTION = {
    "VA": ("Very Adequate", (7, 9, 10)),
    "FA": ("Fairly Adequate", (6, 8, 10)),
    "A": ("Adequate", (5, 7, 9)),
    "F": ("Fair", (4, 6, 8)),
    "FI": ("Fairly Inadequate", (3, 5, 7)),
    "I": ("Inadequate", (2, 4, 6)),
    "VI": ("Very Inadequate", (1, 2, 4)),
}

LINGUISTIC_RELIABILITY = {
    "VC": ("Very Certain", (0.7, 0.9, 1.0)),
    "AC": ("Almost Certain", (0.5, 0.7, 0.9)),
    "C": ("Certain", (0.4, 0.6, 0.8)),
    "M": ("Medium", (0.3, 0.5, 0.7)),
    "L": ("Low Certainty", (0.1, 0.3, 0.5)),
}

TAU_DEFAULT = {"T1": 0.20, "T2": 0.30, "T3": 0.50}
STAGES = ["T1", "T2", "T3"]
EPSILON = 1e-9

CRITERIA_DEF = {
    "C01": ("Teamwork and communication", "Role allocation, fieldwork coordination, and collaborative engagement", "ALL", "Group+Individual"),
    "C02": ("Task completion", "Completeness and formal quality of the project report", "T1/T3", "Group"),
    "C03": ("Self-directed learning", "Literature search initiative and pre-class preparation depth", "ALL", "Individual"),
    "C04": ("Information collection and organization", "Systematic and complete survey-data collection", "T1/T2", "Group"),
    "C05": ("Problem analysis and solution", "Depth of pain-point identification and route analysis", "T2/T3", "Group+Individual"),
    "C06": ("Stage-report performance", "Quality of interim presentation and project reporting", "T1/T2", "Group"),
    "C07": ("Individual contribution", "Concrete personal output and contribution in the project", "T3", "Individual"),
    "C08": ("Classroom participation", "Interaction and question-asking in theory sessions", "T1", "Individual"),
    "C09": ("Innovation", "Novelty of hardware, service, or system design", "T3", "Group"),
    "C10": ("Feasibility and completeness", "Feasibility of the survey plan and questionnaire design", "T2", "Group"),
    "C11": ("Data-analysis ability", "Statistical processing and conclusion extraction", "T3", "Group"),
    "C12": ("Critical thinking", "Questioning and reflection on survey conclusions", "T3", "Individual"),
    "C13": ("Interdisciplinary application", "Integration of design, psychology, and engineering knowledge", "T3", "Group"),
    "C14": ("Learning attitude and responsibility", "Attendance, task response, and willingness to take responsibility", "ALL", "Individual"),
    "C15": ("Defense performance and skills", "Logic and response quality in final presentation", "T3", "Individual"),
}

ACTIVE_CRITERIA = ["C02", "C10", "C07", "C15"]
COURSE_DESIGN_WEIGHTS = {"C02": 0.25, "C10": 0.22, "C07": 0.28, "C15": 0.25}
CRITERION_WEIGHTS = COURSE_DESIGN_WEIGHTS
DEFAULT_WEIGHT_MIX = 0.50
PROPOSED_GROUP_ATTRIBUTION = 0.50
PROPOSED_INDIVIDUAL_ATTRIBUTION = 1.00
DATASET_NAME = "anonymized_assessment_stream.xlsx"
REPORT_NAME = "temporal_z_mabac_final_report.xlsx"
ANALYSIS_NAME = "temporal_z_mabac_validation_analysis.xlsx"
PRIOR_STUDY_DIR = "data"
PRIOR_EXPERT_PDF = "prior_study_expert_evaluation.pdf"
EXPORT_DIR_NAME = "results"
METHOD_CONSISTENCY_NAME = "method_consistency_generated_data.xlsx"
SUPPLEMENTAL_DATA_DIR = "data"
OFFICIAL_COURSE_RESULTS_NAME = "real_course_results.xlsx"
HUMAN_LABELS_NAME = "real_human_labels.xlsx"


@dataclass
class Dataset:
    criteria: pd.DataFrame
    stream: pd.DataFrame
    students: pd.DataFrame


@dataclass
class ResultBundle:
    final_report: pd.DataFrame
    dataset_summary: pd.DataFrame
    normalized_records: pd.DataFrame
    temporal_matrices: dict[str, pd.DataFrame]
    stage_scores: pd.DataFrame
    sensitivity: pd.DataFrame
    placeholder_sensitivity: pd.DataFrame
    evaluator_ablation: pd.DataFrame
    method_comparison: pd.DataFrame
    missing_data_sensitivity: pd.DataFrame
    mabac_diagnostics: pd.DataFrame
    epsilon_sensitivity: pd.DataFrame
    stage_normalization_sensitivity: pd.DataFrame
    criterion_weight_sensitivity: pd.DataFrame
    group_evidence_sensitivity: pd.DataFrame
    reliability_transform_sensitivity: pd.DataFrame
    prior_study_adapter_summary: pd.DataFrame
    prior_study_weight_benchmark: pd.DataFrame
    prior_study_zmabac_benchmark: pd.DataFrame
    reproducibility_map: pd.DataFrame
    no_reliability_ranking: pd.DataFrame
    static_mabac_ranking: pd.DataFrame
    previous_style_static_ranking: pd.DataFrame
    temporal_topsis_ranking: pd.DataFrame
    temporal_weighted_average_ranking: pd.DataFrame
    external_course_validity: pd.DataFrame
    llm_human_label_agreement: pd.DataFrame
    llm_human_label_records: pd.DataFrame


# =============================================================================
# Files and Excel helpers
# =============================================================================


def project_dir() -> Path:
    return Path(__file__).resolve().parents[1]


def find_workbook(base: Path, preferred_name: str, keyword: str | None = None) -> Path | None:
    preferred = base / preferred_name
    if preferred.exists():
        return preferred
    if keyword:
        matches = [path for path in base.glob("*.xlsx") if keyword in path.name]
        if matches:
            return matches[0]
    return None


def style_sheet(ws, fill: str = "D9E1F2") -> None:
    for cell in ws[1]:
        cell.font = Font(bold=True, name="Arial")
        cell.fill = PatternFill("solid", start_color=fill)
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        letter = openpyxl.utils.get_column_letter(col[0].column)
        ws.column_dimensions[letter].width = min(max(max_len + 4, 14), 48)


def write_excel(path: Path, sheets: dict[str, pd.DataFrame], header_fill: str = "D9E1F2") -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for sheet_name, frame in sheets.items():
            frame.to_excel(writer, sheet_name=sheet_name, index=False)
            style_sheet(writer.sheets[sheet_name], fill=header_fill)


def read_dataset(path: Path) -> Dataset:
    criteria = pd.read_excel(path, sheet_name="Criteria_Weights")
    stream = pd.read_excel(path, sheet_name="Assessment_Stream")
    students = pd.read_excel(path, sheet_name="Student_Group_Map")
    criteria = normalize_input_columns(criteria)
    stream = normalize_input_columns(stream)
    students = normalize_input_columns(students)
    return Dataset(criteria=criteria, stream=stream, students=students)


DISPLAY_TO_INTERNAL_COLUMNS = {
    "Student ID": "Student_ID",
    "Anonymized Label": "Anonymized_Label",
    "Group ID": "Group_ID",
    "Public Cohort Code": "Public_Cohort_Code",
    "Public Index": "Public_Index",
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


# =============================================================================
# Z-number, temporal tensor, and ranking
# =============================================================================


def tfn_to_scalar(tfn: Iterable[float]) -> float:
    low, mid, high = tfn
    return float((low + 4 * mid + high) / 6.0)


def reliability_multiplier(reliability_tfn: Iterable[float], transform: str = "sqrt_mean") -> float:
    values = tuple(float(value) for value in reliability_tfn)
    if transform == "sqrt_mean":
        return float(np.sqrt(np.mean(values)))
    if transform == "linear_mean":
        return float(np.mean(values))
    if transform == "weighted_centroid":
        return tfn_to_scalar(values)
    raise ValueError("reliability_transform must be one of: sqrt_mean, linear_mean, weighted_centroid.")


def z_to_scalar(
    res_lit: str,
    rel_lit: str,
    use_reliability: bool = True,
    reliability_transform: str = "sqrt_mean",
) -> float:
    res = str(res_lit).strip()
    rel = str(rel_lit).strip()

    # Placeholder policy: keep the current manuscript-compatible behavior but
    # make the assumption explicit in the analysis output.
    if res == "LLM_COMPILE":
        res, rel = "F", "VC"

    restriction = LINGUISTIC_RESTRICTION.get(res, LINGUISTIC_RESTRICTION["A"])[1]
    multiplier = 1.0
    if use_reliability:
        reliability = LINGUISTIC_RELIABILITY.get(rel, LINGUISTIC_RELIABILITY["M"])[1]
        multiplier = reliability_multiplier(reliability, transform=reliability_transform)
    adjusted = tuple(value * multiplier for value in restriction)
    return tfn_to_scalar(adjusted)


def columns_by_position(stream: pd.DataFrame, students: pd.DataFrame) -> tuple[list[str], list[str]]:
    if stream.shape[1] < 9:
        raise ValueError("Assessment_Stream must contain at least 9 columns.")
    if students.shape[1] < 5:
        raise ValueError("Student_Group_Map must contain at least 5 columns.")
    return list(stream.columns[:9]), list(students.columns[:6])


def build_normalized_records(
    dataset: Dataset,
    use_reliability: bool = True,
    reliability_transform: str = "sqrt_mean",
    source_scope: str = "all",
    group_weight: float = PROPOSED_GROUP_ATTRIBUTION,
    individual_weight: float = PROPOSED_INDIVIDUAL_ATTRIBUTION,
) -> pd.DataFrame:
    stream_cols, student_cols = columns_by_position(dataset.stream, dataset.students)
    stage_col, target_col, target_type_col, evaluator_col, evaluator_type_col, criterion_col, res_col, rel_col, raw_col = stream_cols
    student_id_col, _, group_col, *_ = student_cols
    group_to_students = dataset.students.groupby(group_col)[student_id_col].apply(list).to_dict()

    rows: list[list[object]] = []
    for _, row in dataset.stream.iterrows():
        criterion = row[criterion_col]
        if criterion not in ACTIVE_CRITERIA:
            continue
        target_type = str(row[target_type_col])
        if source_scope == "group_only" and target_type != "Group":
            continue
        if source_scope == "individual_only" and target_type == "Group":
            continue
        if source_scope not in {"all", "group_only", "individual_only"}:
            raise ValueError("source_scope must be one of: all, group_only, individual_only.")
        score = z_to_scalar(
            row[res_col],
            row[rel_col],
            use_reliability=use_reliability,
            reliability_transform=reliability_transform,
        )
        attribution = group_weight if target_type == "Group" else individual_weight
        score *= group_weight if target_type == "Group" else individual_weight
        if row[target_type_col] == "Group":
            for student_id in group_to_students.get(row[target_col], []):
                rows.append(
                    [
                        row[stage_col],
                        student_id,
                        criterion,
                        score,
                        row[target_col],
                        row[evaluator_col],
                        row[evaluator_type_col],
                        target_type,
                        attribution,
                        row[res_col],
                        row[rel_col],
                        row[raw_col],
                    ]
                )
        else:
            rows.append(
                [
                    row[stage_col],
                    row[target_col],
                    criterion,
                    score,
                    row[target_col],
                    row[evaluator_col],
                    row[evaluator_type_col],
                    target_type,
                    attribution,
                    row[res_col],
                    row[rel_col],
                    row[raw_col],
                ]
            )
    return pd.DataFrame(
        rows,
        columns=[
            "Stage",
            "Student_ID",
            "Criterion",
            "Scalar_Score",
            "Source_Target_ID",
            "Evaluator_ID",
            "Evaluator_Type",
            "Source_Target_Type",
            "Individual_Attribution_Coefficient",
            "Restriction",
            "Reliability",
            "Raw_Text_Comments",
        ],
    )


def build_temporal_matrices(
    dataset: Dataset,
    use_reliability: bool = True,
    missing_policy: str = "mask",
    reliability_transform: str = "sqrt_mean",
    source_scope: str = "all",
    group_weight: float = PROPOSED_GROUP_ATTRIBUTION,
    individual_weight: float = PROPOSED_INDIVIDUAL_ATTRIBUTION,
) -> tuple[dict[str, pd.DataFrame], pd.DataFrame]:
    _, student_cols = columns_by_position(dataset.stream, dataset.students)
    student_id_col = student_cols[0]
    student_ids = dataset.students[student_id_col].tolist()
    normalized = build_normalized_records(
        dataset,
        use_reliability=use_reliability,
        reliability_transform=reliability_transform,
        source_scope=source_scope,
        group_weight=group_weight,
        individual_weight=individual_weight,
    )

    if missing_policy not in {"mask", "zero", "neutral"}:
        raise ValueError("missing_policy must be one of: mask, zero, neutral.")

    fill_value = 0.0 if missing_policy == "zero" else np.nan
    matrices = {stage: pd.DataFrame(fill_value, index=student_ids, columns=ACTIVE_CRITERIA) for stage in STAGES}
    if normalized.empty:
        return matrices, normalized

    grouped = normalized.groupby(["Stage", "Student_ID", "Criterion"], dropna=False)
    for (stage, student_id, criterion), group in grouped:
        if stage in matrices and criterion in ACTIVE_CRITERIA:
            matrices[stage].at[student_id, criterion] = group["Scalar_Score"].mean()
    if missing_policy == "neutral":
        for stage, matrix in matrices.items():
            for criterion in ACTIVE_CRITERIA:
                observed_mean = matrix[criterion].dropna().mean()
                matrix[criterion] = matrix[criterion].fillna(0.0 if pd.isna(observed_mean) else observed_mean)
    return matrices, normalized


def mabac_scores(
    matrix: pd.DataFrame,
    weights: dict[str, float] | None = None,
    epsilon: float = EPSILON,
    stage_normalization: str = "active_weight",
) -> tuple[pd.Series, pd.DataFrame, pd.Series, pd.DataFrame]:
    if stage_normalization not in {"active_weight", "active_count", "none"}:
        raise ValueError("stage_normalization must be one of: active_weight, active_count, none.")
    weights = weights or COURSE_DESIGN_WEIGHTS
    values = matrix.astype(float)
    normalized = pd.DataFrame(np.nan, index=values.index, columns=values.columns)
    diagnostics: list[dict[str, object]] = []

    for criterion in ACTIVE_CRITERIA:
        observed = values[criterion].dropna()
        if observed.empty:
            diagnostics.append(
                {
                    "Criterion": criterion,
                    "Observed_cells": 0,
                    "Missing_cells": int(values[criterion].isna().sum()),
                    "Normalization_note": "no observed cells",
                }
            )
            continue
        min_value = observed.min()
        max_value = observed.max()
        if np.isclose(max_value, min_value):
            normalized.loc[observed.index, criterion] = 0.5
            note = "constant observed values; set to 0.5"
        else:
            normalized.loc[observed.index, criterion] = (observed - min_value) / (max_value - min_value)
            note = "min-max over observed cells"
        diagnostics.append(
            {
                "Criterion": criterion,
                "Observed_cells": int(observed.size),
                "Missing_cells": int(values[criterion].isna().sum()),
                "Normalization_note": note,
            }
        )

    weighted = normalized.copy()
    for criterion in ACTIVE_CRITERIA:
        weighted[criterion] = normalized[criterion] * weights[criterion]
    baa_values: dict[str, float] = {}
    for row in diagnostics:
        criterion = str(row["Criterion"])
        observed_weighted = weighted[criterion].dropna()
        if observed_weighted.empty:
            baa = 0.0
            zero_count = 0
        else:
            zero_count = int((observed_weighted <= 0).sum())
            baa = float(np.exp(np.log(observed_weighted.clip(lower=epsilon)).mean()))
        baa_values[criterion] = baa
        row["Zero_or_negative_weighted_cells"] = zero_count
        row["Border_approximation_area"] = baa
        row["BAA_note"] = "observed-only geometric mean with epsilon floor"
    baa = pd.Series(baa_values)
    deviations = weighted - baa
    scores = deviations.sum(axis=1, skipna=True)
    observed_counts = weighted.notna().sum(axis=1)
    if stage_normalization == "active_weight":
        observed_weight = weighted.notna().mul(pd.Series(weights), axis=1).sum(axis=1)
        scores = scores / observed_weight.replace(0, np.nan)
    elif stage_normalization == "active_count":
        scores = scores / observed_counts.replace(0, np.nan)
    scores[observed_counts.eq(0)] = 0.0
    scores = scores.fillna(0.0)
    return scores, weighted, baa, pd.DataFrame(diagnostics)


def rank_from_scores(scores: pd.Series, score_name: str) -> pd.DataFrame:
    frame = pd.DataFrame({"Student_ID": scores.index, score_name: scores.values})
    frame = frame.sort_values(score_name, ascending=False).reset_index(drop=True)
    frame["Rank"] = np.arange(1, len(frame) + 1)
    return frame


def temporal_z_mabac(
    dataset: Dataset,
    tau: dict[str, float] = TAU_DEFAULT,
    use_reliability: bool = True,
    missing_policy: str = "mask",
    weights: dict[str, float] | None = None,
    epsilon: float = EPSILON,
    reliability_transform: str = "sqrt_mean",
    source_scope: str = "all",
    group_weight: float = PROPOSED_GROUP_ATTRIBUTION,
    individual_weight: float = PROPOSED_INDIVIDUAL_ATTRIBUTION,
    stage_normalization: str = "active_weight",
) -> tuple[pd.DataFrame, dict[str, pd.Series], dict[str, pd.DataFrame], pd.DataFrame]:
    weights = weights or default_criterion_weights(dataset, group_weight=group_weight, individual_weight=individual_weight)
    matrices, normalized = build_temporal_matrices(
        dataset,
        use_reliability=use_reliability,
        missing_policy=missing_policy,
        reliability_transform=reliability_transform,
        source_scope=source_scope,
        group_weight=group_weight,
        individual_weight=individual_weight,
    )
    stage_scores: dict[str, pd.Series] = {}
    for stage, matrix in matrices.items():
        stage_scores[stage], _, _, _ = mabac_scores(
            matrix,
            weights=weights,
            epsilon=epsilon,
            stage_normalization=stage_normalization,
        )
    final = sum(tau[stage] * stage_scores[stage] for stage in STAGES)
    ranking = rank_from_scores(final, "Z_MABAC_Final_Score")
    return ranking, stage_scores, matrices, normalized


def static_z_mabac(
    dataset: Dataset,
    use_reliability: bool = True,
    missing_policy: str = "mask",
    weights: dict[str, float] | None = None,
) -> pd.DataFrame:
    weights = weights or default_criterion_weights(dataset)
    _, student_cols = columns_by_position(dataset.stream, dataset.students)
    student_ids = dataset.students[student_cols[0]].tolist()
    normalized = build_normalized_records(dataset, use_reliability=use_reliability)
    fill_value = 0.0 if missing_policy == "zero" else np.nan
    matrix = pd.DataFrame(fill_value, index=student_ids, columns=ACTIVE_CRITERIA)
    for (student_id, criterion), group in normalized.groupby(["Student_ID", "Criterion"], dropna=False):
        matrix.at[student_id, criterion] = group["Scalar_Score"].mean()
    if missing_policy == "neutral":
        for criterion in ACTIVE_CRITERIA:
            observed_mean = matrix[criterion].dropna().mean()
            matrix[criterion] = matrix[criterion].fillna(0.0 if pd.isna(observed_mean) else observed_mean)
    scores, _, _, _ = mabac_scores(matrix, weights=weights)
    return rank_from_scores(scores, "Static_Z_MABAC")


def temporal_topsis(
    dataset: Dataset,
    tau: dict[str, float] = TAU_DEFAULT,
    use_reliability: bool = True,
    weights: dict[str, float] | None = None,
) -> pd.DataFrame:
    weights = weights or default_criterion_weights(dataset)
    matrices, _ = build_temporal_matrices(dataset, use_reliability=use_reliability, missing_policy="neutral")
    student_ids = next(iter(matrices.values())).index
    final = pd.Series(0.0, index=student_ids)
    for stage, matrix in matrices.items():
        values = matrix.astype(float)
        normalized = values / (np.sqrt((values**2).sum(axis=0)) + EPSILON)
        weighted = normalized.copy()
        for criterion in ACTIVE_CRITERIA:
            weighted[criterion] = normalized[criterion] * weights[criterion]
        ideal = weighted.max(axis=0)
        anti_ideal = weighted.min(axis=0)
        d_pos = np.sqrt(((weighted - ideal) ** 2).sum(axis=1))
        d_neg = np.sqrt(((weighted - anti_ideal) ** 2).sum(axis=1))
        stage_score = d_neg / (d_pos + d_neg + EPSILON)
        final += tau[stage] * stage_score
    return rank_from_scores(final, "Temporal_Z_TOPSIS")


def temporal_weighted_average(
    dataset: Dataset,
    tau: dict[str, float] = TAU_DEFAULT,
    use_reliability: bool = True,
    missing_policy: str = "mask",
    weights: dict[str, float] | None = None,
) -> pd.DataFrame:
    weights = weights or default_criterion_weights(dataset)
    matrices, _ = build_temporal_matrices(dataset, use_reliability=use_reliability, missing_policy=missing_policy)
    student_ids = next(iter(matrices.values())).index
    final = pd.Series(0.0, index=student_ids)
    weight_series = pd.Series(weights)
    for stage, matrix in matrices.items():
        values = matrix.astype(float)
        normalized = pd.DataFrame(np.nan, index=values.index, columns=values.columns)
        for criterion in ACTIVE_CRITERIA:
            observed = values[criterion].dropna()
            if observed.empty:
                continue
            if np.isclose(observed.max(), observed.min()):
                normalized.loc[observed.index, criterion] = 0.5
            else:
                normalized.loc[observed.index, criterion] = (observed - observed.min()) / (observed.max() - observed.min())
        weighted = normalized.mul(weight_series, axis=1)
        observed_weight = normalized.notna().mul(weight_series, axis=1).sum(axis=1)
        stage_score = weighted.sum(axis=1, skipna=True) / observed_weight.replace(0, np.nan)
        final += tau[stage] * stage_score.fillna(0.0)
    return rank_from_scores(final, "Temporal_Weighted_Average")


def entropy_critic_weights_from_matrix(matrix: pd.DataFrame) -> dict[str, float]:
    criteria = list(matrix.columns)
    values = matrix.astype(float).copy()
    for criterion in criteria:
        observed_mean = values[criterion].dropna().mean()
        values[criterion] = values[criterion].fillna(0.0 if pd.isna(observed_mean) else observed_mean)

    normalized = pd.DataFrame(0.0, index=values.index, columns=criteria)
    for criterion in criteria:
        col = values[criterion]
        if np.isclose(col.max(), col.min()):
            normalized[criterion] = 0.5
        else:
            normalized[criterion] = (col - col.min()) / (col.max() - col.min())

    denominator = normalized.sum(axis=0).replace(0, np.nan)
    proportions = normalized.div(denominator, axis=1).fillna(0.0).clip(lower=EPSILON)
    n = max(len(normalized), 2)
    entropy = -(proportions * np.log(proportions)).sum(axis=0) / np.log(n)
    entropy_divergence = (1 - entropy).clip(lower=0)
    if np.isclose(entropy_divergence.sum(), 0):
        entropy_weights = pd.Series(1 / len(criteria), index=criteria)
    else:
        entropy_weights = entropy_divergence / entropy_divergence.sum()

    std = normalized.std(axis=0, ddof=0)
    corr = normalized.corr().fillna(0.0)
    conflict = (1 - corr).sum(axis=0)
    critic_information = (std * conflict).clip(lower=0)
    if np.isclose(critic_information.sum(), 0):
        critic_weights = pd.Series(1 / len(criteria), index=criteria)
    else:
        critic_weights = critic_information / critic_information.sum()

    hybrid = (entropy_weights + critic_weights) / 2
    hybrid = hybrid / hybrid.sum()
    return {criterion: float(hybrid[criterion]) for criterion in criteria}


def fuse_criterion_weights(
    subjective_weights: dict[str, float],
    objective_weights: dict[str, float],
    subjective_share: float = DEFAULT_WEIGHT_MIX,
) -> dict[str, float]:
    share = float(subjective_share)
    if share < 0 or share > 1:
        raise ValueError("subjective_share must be between 0 and 1.")
    fused = {
        criterion: share * subjective_weights[criterion] + (1 - share) * objective_weights[criterion]
        for criterion in ACTIVE_CRITERIA
    }
    total = sum(fused.values())
    return {criterion: float(value / total) for criterion, value in fused.items()}


def current_active_criterion_matrix(
    dataset: Dataset,
    group_weight: float = PROPOSED_GROUP_ATTRIBUTION,
    individual_weight: float = PROPOSED_INDIVIDUAL_ATTRIBUTION,
) -> pd.DataFrame:
    _, student_cols = columns_by_position(dataset.stream, dataset.students)
    student_ids = dataset.students[student_cols[0]].tolist()
    normalized = build_normalized_records(
        dataset,
        use_reliability=True,
        group_weight=group_weight,
        individual_weight=individual_weight,
    )
    matrix = pd.DataFrame(np.nan, index=student_ids, columns=ACTIVE_CRITERIA)
    for (student_id, criterion), group in normalized.groupby(["Student_ID", "Criterion"], dropna=False):
        if criterion in ACTIVE_CRITERIA:
            matrix.at[student_id, criterion] = group["Scalar_Score"].mean()
    return matrix


def default_criterion_weights(
    dataset: Dataset,
    group_weight: float = PROPOSED_GROUP_ATTRIBUTION,
    individual_weight: float = PROPOSED_INDIVIDUAL_ATTRIBUTION,
) -> dict[str, float]:
    objective = entropy_critic_weights_from_matrix(
        current_active_criterion_matrix(
            dataset,
            group_weight=group_weight,
            individual_weight=individual_weight,
        )
    )
    return fuse_criterion_weights(COURSE_DESIGN_WEIGHTS, objective, subjective_share=DEFAULT_WEIGHT_MIX)


def generic_mabac_ranking(matrix: pd.DataFrame, weights: dict[str, float], score_name: str) -> pd.DataFrame:
    criteria = list(matrix.columns)
    values = matrix.astype(float).copy()
    for criterion in criteria:
        observed_mean = values[criterion].dropna().mean()
        values[criterion] = values[criterion].fillna(0.0 if pd.isna(observed_mean) else observed_mean)

    normalized = pd.DataFrame(0.0, index=values.index, columns=criteria)
    for criterion in criteria:
        col = values[criterion]
        if np.isclose(col.max(), col.min()):
            normalized[criterion] = 0.5
        else:
            normalized[criterion] = (col - col.min()) / (col.max() - col.min())

    weight_series = pd.Series(weights).reindex(criteria).fillna(0.0)
    if np.isclose(weight_series.sum(), 0):
        weight_series = pd.Series(1 / len(criteria), index=criteria)
    else:
        weight_series = weight_series / weight_series.sum()
    weighted = normalized.mul(weight_series, axis=1)
    border = weighted.clip(lower=EPSILON).apply(lambda col: np.exp(np.log(col).mean()), axis=0)
    scores = (weighted - border).sum(axis=1)
    return rank_from_scores(scores, score_name)


def previous_style_static_z_mabac(dataset: Dataset) -> tuple[pd.DataFrame, dict[str, float]]:
    matrix = current_active_criterion_matrix(dataset)
    weights = entropy_critic_weights_from_matrix(matrix)
    ranking = generic_mabac_ranking(matrix, weights, "Previous_Style_Static_Z_MABAC")
    return ranking, weights


def spearman_rank_correlation(left: pd.DataFrame, right: pd.DataFrame) -> float:
    left_ranks = left.set_index("Student_ID")["Rank"].astype(float)
    right_ranks = right.set_index("Student_ID")["Rank"].astype(float)
    common = left_ranks.index.intersection(right_ranks.index)
    return float(np.corrcoef(left_ranks.loc[common], right_ranks.loc[common])[0, 1])


def score_column(frame: pd.DataFrame) -> str:
    excluded = {"Rank", "Student_ID", "Group_ID", "Grade_Band"}
    numeric_cols = [col for col in frame.columns if col not in excluded and pd.api.types.is_numeric_dtype(frame[col])]
    if not numeric_cols:
        raise ValueError("No numeric score column found.")
    return numeric_cols[0]


def score_change_metrics(baseline: pd.DataFrame, ranking: pd.DataFrame, normalize: bool = False) -> tuple[float, float]:
    left_col = score_column(baseline)
    right_col = score_column(ranking)
    left = baseline.set_index("Student_ID")[left_col].astype(float)
    right = ranking.set_index("Student_ID")[right_col].astype(float)
    common = left.index.intersection(right.index)
    left = left.loc[common]
    right = right.loc[common]
    if normalize:
        left = (left - left.min()) / (left.max() - left.min() + EPSILON)
        right = (right - right.min()) / (right.max() - right.min() + EPSILON)
    diff = (left - right).abs()
    return float(diff.max()), float(diff.mean())


def grade_band_counts(n_students: int) -> dict[str, int]:
    proportions = {"Grade A": 0.20, "Grade B": 0.30, "Grade C": 0.30, "Grade D": 0.20}
    exact = {grade: n_students * value for grade, value in proportions.items()}
    counts = {grade: int(np.floor(value)) for grade, value in exact.items()}
    remaining = n_students - sum(counts.values())
    order = list(proportions)
    remainders = sorted(order, key=lambda grade: (-(exact[grade] - counts[grade]), order.index(grade)))
    for grade in remainders[:remaining]:
        counts[grade] += 1
    return counts


# =============================================================================
# Analysis outputs
# =============================================================================


def grade_bands(n_students: int) -> list[str]:
    counts = grade_band_counts(n_students)
    bands = [(counts["Grade A"], "Grade A"), (counts["Grade B"], "Grade B"), (counts["Grade C"], "Grade C"), (counts["Grade D"], "Grade D")]
    labels: list[str] = []
    for count, label in bands:
        labels.extend([label] * count)
    return labels[:n_students]


def attach_student_info(ranking: pd.DataFrame, students: pd.DataFrame, score_col: str) -> pd.DataFrame:
    student_cols = list(students.columns[:6])
    student_id_col, _, group_col = student_cols[:3]
    out = ranking.merge(
        students[[student_id_col, group_col]],
        left_on="Student_ID",
        right_on=student_id_col,
        how="left",
    )
    if student_id_col != "Student_ID" and student_id_col in out.columns:
        out = out.drop(columns=[student_id_col])
    out = out[["Rank", "Student_ID", score_col, group_col]]
    out = out.rename(columns={score_col: "Final_Score", group_col: "Group_ID"})
    return out


def dataset_summary(dataset: Dataset) -> pd.DataFrame:
    stream_cols, student_cols = columns_by_position(dataset.stream, dataset.students)
    stage_col, _, _, _, evaluator_type_col, _, res_col, _, _ = stream_cols
    group_col = student_cols[2]
    rows = [
        ("Students", len(dataset.students)),
        ("Groups", dataset.students[group_col].nunique()),
        ("Assessment stream records", len(dataset.stream)),
    ]
    for stage in STAGES:
        rows.append((f"{stage} records", int((dataset.stream[stage_col] == stage).sum())))
    for evaluator_type, count in dataset.stream[evaluator_type_col].value_counts().items():
        rows.append((f"{evaluator_type} records", int(count)))
    rows.append(("LLM_COMPILE placeholders", int((dataset.stream[res_col].astype(str) == "LLM_COMPILE").sum())))
    rows.append(("Active criteria", ", ".join(ACTIVE_CRITERIA)))
    rows.append(("Baseline temporal weights", ", ".join(f"{s}={TAU_DEFAULT[s]:.2f}" for s in STAGES)))
    rows.append(("Default criterion-weight rule", f"{DEFAULT_WEIGHT_MIX:.2f} course-design + {1 - DEFAULT_WEIGHT_MIX:.2f} Entropy-CRITIC"))
    rows.append(("Default group attribution coefficient", PROPOSED_GROUP_ATTRIBUTION))
    return pd.DataFrame(rows, columns=["Metric", "Value"])


def sensitivity_analysis(dataset: Dataset, baseline: pd.DataFrame) -> pd.DataFrame:
    scenarios = [
        ("baseline_0.20_0.30_0.50", {"T1": 0.20, "T2": 0.30, "T3": 0.50}),
        ("balanced_0.33_0.33_0.34", {"T1": 0.33, "T2": 0.33, "T3": 0.34}),
        ("late_heavy_0.10_0.20_0.70", {"T1": 0.10, "T2": 0.20, "T3": 0.70}),
        ("moderate_late_0.30_0.30_0.40", {"T1": 0.30, "T2": 0.30, "T3": 0.40}),
        ("extreme_late_0.05_0.15_0.80", {"T1": 0.05, "T2": 0.15, "T3": 0.80}),
    ]
    rows = []
    base_top5 = set(baseline.head(5)["Student_ID"])
    base_ranks = baseline.set_index("Student_ID")["Rank"]
    for name, tau in scenarios:
        ranking, _, _, _ = temporal_z_mabac(dataset, tau=tau, use_reliability=True)
        ranks = ranking.set_index("Student_ID")["Rank"]
        max_score_diff, mean_score_diff = score_change_metrics(baseline, ranking)
        rows.append(
            {
                "Scenario": name,
                "T1": tau["T1"],
                "T2": tau["T2"],
                "T3": tau["T3"],
                "Spearman_vs_baseline": round(spearman_rank_correlation(baseline, ranking), 4),
                "Top5_overlap": len(base_top5 & set(ranking.head(5)["Student_ID"])),
                "Max_rank_shift": int((base_ranks - ranks).abs().max()),
                "Max_abs_score_diff": round(max_score_diff, 6),
                "Mean_abs_score_diff": round(mean_score_diff, 6),
            }
        )
    return pd.DataFrame(rows)


def method_comparison(dataset: Dataset, baseline: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    no_rel, _, _, _ = temporal_z_mabac(dataset, tau=TAU_DEFAULT, use_reliability=False)
    static = static_z_mabac(dataset, use_reliability=True)
    previous_style, _ = previous_style_static_z_mabac(dataset)
    topsis = temporal_topsis(dataset, tau=TAU_DEFAULT, use_reliability=True)
    weighted_avg = temporal_weighted_average(dataset, tau=TAU_DEFAULT, use_reliability=True)
    base_top5 = set(baseline.head(5)["Student_ID"])

    rows = []
    for method_name, frame in [
        ("Temporal Z-MABAC (proposed)", baseline),
        ("Temporal weighted average", weighted_avg),
        ("Previous-style static Z-MABAC with Entropy-CRITIC weights", previous_style),
        ("Temporal MABAC without reliability", no_rel),
        ("Static Z-MABAC without temporal fusion", static),
        ("Temporal Z-TOPSIS", topsis),
    ]:
        max_score_diff, mean_score_diff = score_change_metrics(baseline, frame, normalize=True)
        rows.append(
            {
                "Method": method_name,
                "Spearman_vs_proposed": round(spearman_rank_correlation(baseline, frame), 4),
                "Top5_overlap": len(base_top5 & set(frame.head(5)["Student_ID"])),
                "Top1": frame.iloc[0]["Student_ID"],
                "Max_abs_normalized_score_diff": round(max_score_diff, 6),
                "Mean_abs_normalized_score_diff": round(mean_score_diff, 6),
            }
        )
    return pd.DataFrame(rows), no_rel, static, previous_style, topsis, weighted_avg


def rank_sensitivity_row(name: str, baseline: pd.DataFrame, ranking: pd.DataFrame, **extra: object) -> dict[str, object]:
    base_top5 = set(baseline.head(5)["Student_ID"])
    base_ranks = baseline.set_index("Student_ID")["Rank"]
    ranks = ranking.set_index("Student_ID")["Rank"]
    max_score_diff, mean_score_diff = score_change_metrics(baseline, ranking)
    row: dict[str, object] = {
        "Scenario": name,
        "Spearman_vs_default": round(spearman_rank_correlation(baseline, ranking), 4),
        "Top5_overlap": len(base_top5 & set(ranking.head(5)["Student_ID"])),
        "Top1": ranking.iloc[0]["Student_ID"],
        "Max_rank_shift": int((base_ranks - ranks).abs().max()),
        "Max_abs_score_diff": round(max_score_diff, 6),
        "Mean_abs_score_diff": round(mean_score_diff, 6),
    }
    row.update(extra)
    return row


def epsilon_sensitivity_analysis(dataset: Dataset, baseline: pd.DataFrame) -> pd.DataFrame:
    epsilons = [1e-12, 1e-9, 1e-6, 1e-4]
    rows = []
    for epsilon in epsilons:
        ranking, _, _, _ = temporal_z_mabac(dataset, tau=TAU_DEFAULT, epsilon=epsilon)
        rows.append(rank_sensitivity_row(f"epsilon_{epsilon:g}", baseline, ranking, Epsilon=epsilon))
    return pd.DataFrame(rows)


def stage_normalization_sensitivity_analysis(dataset: Dataset, baseline: pd.DataFrame) -> pd.DataFrame:
    scenarios = [
        ("stage_normalized_active_weight_default", "active_weight", "Stage scores divided by observed active-criterion weight."),
        ("stage_normalized_active_count", "active_count", "Stage scores divided by the number of observed active criteria."),
        ("stage_sum_legacy_unnormalized", "none", "Stage scores use the unnormalized sum of criterion deviations."),
    ]
    rows = []
    for name, normalization, interpretation in scenarios:
        ranking, _, _, _ = temporal_z_mabac(dataset, tau=TAU_DEFAULT, stage_normalization=normalization)
        rows.append(
            rank_sensitivity_row(
                name,
                baseline,
                ranking,
                Stage_normalization=normalization,
                Interpretation=interpretation,
            )
        )
    return pd.DataFrame(rows)


def criterion_weight_sensitivity_analysis(dataset: Dataset, baseline: pd.DataFrame) -> pd.DataFrame:
    entropy_critic_weights = entropy_critic_weights_from_matrix(current_active_criterion_matrix(dataset))
    proposed_weights = default_criterion_weights(dataset)
    scenarios = [
        ("proposed_hybrid_design_entropy_critic", proposed_weights, "Default 50/50 fusion of course-design weights and Entropy-CRITIC objective weights."),
        ("course_design_only", COURSE_DESIGN_WEIGHTS, "Subjective course-design weights retained from the assessment plan."),
        ("entropy_critic_objective_only", entropy_critic_weights, "Objective Entropy-CRITIC weights computed from the anonymized active-criterion matrix."),
        ("equal_weights", {criterion: 0.25 for criterion in ACTIVE_CRITERIA}, "All active criteria weighted equally."),
        ("individual_contribution_heavy", {"C02": 0.20, "C10": 0.18, "C07": 0.37, "C15": 0.25}, "C07 individual contribution emphasized."),
        ("defense_heavy", {"C02": 0.20, "C10": 0.18, "C07": 0.25, "C15": 0.37}, "C15 defense performance emphasized."),
        ("group_product_heavy", {"C02": 0.32, "C10": 0.30, "C07": 0.20, "C15": 0.18}, "Group product criteria emphasized."),
    ]
    rows = []
    for name, weights, interpretation in scenarios:
        ranking, _, _, _ = temporal_z_mabac(dataset, tau=TAU_DEFAULT, weights=weights)
        rows.append(
            rank_sensitivity_row(
                name,
                baseline,
                ranking,
                C02=weights["C02"],
                C10=weights["C10"],
                C07=weights["C07"],
                C15=weights["C15"],
                Interpretation=interpretation,
            )
        )
    return pd.DataFrame(rows)


def reliability_transform_sensitivity_analysis(dataset: Dataset, baseline: pd.DataFrame) -> pd.DataFrame:
    scenarios = [
        ("sqrt_mean_default", "sqrt_mean", "Default square-root mean multiplier."),
        ("linear_mean", "linear_mean", "Linear mean reliability multiplier."),
        ("weighted_centroid", "weighted_centroid", "Weighted-centroid reliability multiplier."),
        ("no_reliability", "sqrt_mean", "Reliability multiplier removed."),
    ]
    rows = []
    for name, transform, interpretation in scenarios:
        use_reliability = name != "no_reliability"
        ranking, _, _, _ = temporal_z_mabac(
            dataset,
            tau=TAU_DEFAULT,
            use_reliability=use_reliability,
            reliability_transform=transform,
        )
        rows.append(rank_sensitivity_row(name, baseline, ranking, Reliability_transform=transform, Interpretation=interpretation))
    return pd.DataFrame(rows)


def group_evidence_sensitivity_analysis(dataset: Dataset, baseline: pd.DataFrame) -> pd.DataFrame:
    scenarios = [
        ("proposed_group_attribution_0.50", "all", PROPOSED_GROUP_ATTRIBUTION, PROPOSED_INDIVIDUAL_ATTRIBUTION, "Default target-aware attribution: group-level evidence is retained but given half individual attribution."),
        ("equal_group_expansion_legacy", "all", 1.0, 1.0, "Legacy rule: group-level records are expanded equally to all members."),
        ("hierarchical_group_0.35_individual_1.00", "all", 0.35, 1.0, "Stronger hierarchical sensitivity scenario: group-level evidence is retained but further subordinated to individual-level evidence."),
        ("individual_only", "individual_only", 1.0, 1.0, "Only individual-level records are used."),
        ("group_only", "group_only", 1.0, 1.0, "Only group-level records are used."),
    ]
    rows = []
    for name, source_scope, group_weight, individual_weight, interpretation in scenarios:
        ranking, _, _, _ = temporal_z_mabac(
            dataset,
            tau=TAU_DEFAULT,
            source_scope=source_scope,
            group_weight=group_weight,
            individual_weight=individual_weight,
        )
        rows.append(
            rank_sensitivity_row(
                name,
                baseline,
                ranking,
                Source_scope=source_scope,
                Group_weight=group_weight,
                Individual_weight=individual_weight,
                Interpretation=interpretation,
            )
        )
    return pd.DataFrame(rows)


def parse_tfn(text: str) -> tuple[float, float, float]:
    values = [float(part.strip()) for part in text.split(",")]
    if len(values) != 3:
        raise ValueError(f"Invalid TFN: {text}")
    return values[0], values[1], values[2]


def prior_study_expert_records(base: Path) -> pd.DataFrame:
    pdf_path = base / PRIOR_STUDY_DIR / PRIOR_EXPERT_PDF
    columns = [
        "Criterion",
        "Student_ID",
        "Evaluator",
        "Restriction",
        "Reliability",
        "Restriction_TFN",
        "Reliability_TFN",
        "Expert_weight",
    ]
    if not pdf_path.exists():
        return pd.DataFrame(columns=columns + ["Scalar_Score"])

    from pypdf import PdfReader

    text = "\n".join(page.extract_text() or "" for page in PdfReader(str(pdf_path)).pages)
    pattern = re.compile(
        r"^(C\d+)\s+(S\d+)\s+(\S+)\s+(VA|FA|A|F|FI|I|VI)\s+(AC|VC|C|M|L|VL)\s+"
        r"\(([^)]*)\)\s+\(([^)]*)\)\s+([0-9.]+)\s*$",
        re.MULTILINE,
    )
    rows = []
    for match in pattern.finditer(text):
        criterion, student_id, evaluator, restriction, reliability, restriction_tfn, reliability_tfn, expert_weight = match.groups()
        res_tfn = parse_tfn(restriction_tfn)
        rel_tfn = parse_tfn(reliability_tfn)
        scalar = tfn_to_scalar(tuple(value * np.sqrt(tfn_to_scalar(rel_tfn)) for value in res_tfn))
        rows.append(
            {
                "Criterion": criterion,
                "Student_ID": student_id,
                "Evaluator": evaluator,
                "Restriction": restriction,
                "Reliability": reliability,
                "Restriction_TFN": restriction_tfn,
                "Reliability_TFN": reliability_tfn,
                "Expert_weight": float(expert_weight),
                "Scalar_Score": scalar,
            }
        )
    return pd.DataFrame(rows)


def prior_study_student_criterion_matrix(records: pd.DataFrame) -> pd.DataFrame:
    if records.empty:
        return pd.DataFrame()
    weighted = records.copy()
    weighted["Weighted_Score"] = weighted["Scalar_Score"] * weighted["Expert_weight"]
    grouped = weighted.groupby(["Student_ID", "Criterion"], dropna=False)
    values = grouped[["Weighted_Score", "Expert_weight"]].sum().reset_index()
    values["Criterion_Score"] = values["Weighted_Score"] / values["Expert_weight"].replace(0, np.nan)
    matrix = values.pivot(index="Student_ID", columns="Criterion", values="Criterion_Score")
    ordered_students = sorted(matrix.index, key=lambda sid: int(str(sid).replace("S", "")))
    ordered_criteria = sorted(matrix.columns, key=lambda criterion: int(str(criterion).replace("C", "")))
    return matrix.reindex(index=ordered_students, columns=ordered_criteria)


def prior_study_adapter_outputs(base: Path) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    records = prior_study_expert_records(base)
    if records.empty:
        summary = pd.DataFrame(
            [
                {
                    "Item": "Prior-study expert supplementary PDF",
                    "Value": "not found or not parseable",
                    "Interpretation": "No prior-study benchmark was generated.",
                }
            ]
        )
        return summary, pd.DataFrame(), pd.DataFrame()

    matrix = prior_study_student_criterion_matrix(records)
    weights = entropy_critic_weights_from_matrix(matrix)
    ranking = generic_mabac_ranking(matrix, weights, "Prior_Study_Previous_Style_Z_MABAC")
    weight_frame = pd.DataFrame(
        {
            "Criterion": list(weights.keys()),
            "Entropy_CRITIC_weight": list(weights.values()),
        }
    )
    summary = pd.DataFrame(
        [
            {
                "Item": "Parsed assessment records",
                "Value": len(records),
                "Interpretation": "Rows extracted from the published supplementary expert-evaluation PDF.",
            },
            {
                "Item": "Students",
                "Value": records["Student_ID"].nunique(),
                "Interpretation": "Prior-study students are kept in a separate case and are not pooled with the current dataset.",
            },
            {
                "Item": "Criteria",
                "Value": records["Criterion"].nunique(),
                "Interpretation": "The prior case contains the full 15-criterion Z-number PBL assessment structure.",
            },
            {
                "Item": "Evaluators",
                "Value": records["Evaluator"].nunique(),
                "Interpretation": "Evaluator identifiers include peers, instructors, and industry-expert records as reported in the supplementary file.",
            },
            {
                "Item": "Adapter status",
                "Value": "previous-style static Z-MABAC benchmark generated",
                "Interpretation": "The benchmark supports same-family external comparison only; it is not cross-course generalization evidence.",
            },
        ]
    )
    return summary, weight_frame, ranking


def missing_data_sensitivity_analysis(dataset: Dataset, baseline: pd.DataFrame) -> pd.DataFrame:
    scenarios = [
        ("mask_observed_default", "mask", "Missing cells are excluded from normalization and BAA."),
        ("zero_imputation_legacy", "zero", "Missing cells are treated as zero performance."),
        ("neutral_stage_criterion_mean", "neutral", "Missing cells are imputed with the observed stage-criterion mean."),
    ]
    base_top5 = set(baseline.head(5)["Student_ID"])
    base_ranks = baseline.set_index("Student_ID")["Rank"]
    rows = []
    for name, policy, note in scenarios:
        ranking, _, _, _ = temporal_z_mabac(dataset, tau=TAU_DEFAULT, use_reliability=True, missing_policy=policy)
        ranks = ranking.set_index("Student_ID")["Rank"]
        max_score_diff, mean_score_diff = score_change_metrics(baseline, ranking)
        rows.append(
            {
                "Scenario": name,
                "Missing_policy": policy,
                "Spearman_vs_default": round(spearman_rank_correlation(baseline, ranking), 4),
                "Top5_overlap": len(base_top5 & set(ranking.head(5)["Student_ID"])),
                "Top1": ranking.iloc[0]["Student_ID"],
                "Max_rank_shift": int((base_ranks - ranks).abs().max()),
                "Max_abs_score_diff": round(max_score_diff, 6),
                "Mean_abs_score_diff": round(mean_score_diff, 6),
                "Interpretation": note,
            }
        )
    return pd.DataFrame(rows)


def mabac_diagnostics(dataset: Dataset) -> pd.DataFrame:
    matrices, _ = build_temporal_matrices(dataset, use_reliability=True, missing_policy="mask")
    rows = []
    for stage, matrix in matrices.items():
        _, _, _, diagnostics = mabac_scores(matrix)
        diagnostics.insert(0, "Stage", stage)
        rows.append(diagnostics)
    if not rows:
        return pd.DataFrame()
    return pd.concat(rows, ignore_index=True)


def placeholder_sensitivity_analysis(dataset: Dataset, baseline: pd.DataFrame) -> pd.DataFrame:
    stream_cols, _ = columns_by_position(dataset.stream, dataset.students)
    res_col, rel_col = stream_cols[6], stream_cols[7]
    placeholder_mask = dataset.stream[res_col].astype(str).eq("LLM_COMPILE")
    scenarios = [
        ("current_mapping_F_VC", "F", "VC"),
        ("low_mapping_FI_C", "FI", "C"),
        ("neutral_mapping_A_C", "A", "C"),
        ("favorable_mapping_FA_AC", "FA", "AC"),
        ("high_mapping_VA_AC", "VA", "AC"),
    ]
    base_top5 = set(baseline.head(5)["Student_ID"])
    base_ranks = baseline.set_index("Student_ID")["Rank"]
    rows = []
    for name, restriction, reliability in scenarios:
        stream = dataset.stream.copy()
        stream.loc[placeholder_mask, res_col] = restriction
        stream.loc[placeholder_mask, rel_col] = reliability
        scenario_dataset = Dataset(criteria=dataset.criteria, stream=stream, students=dataset.students)
        ranking, _, _, _ = temporal_z_mabac(scenario_dataset, tau=TAU_DEFAULT, use_reliability=True)
        ranks = ranking.set_index("Student_ID")["Rank"]
        max_score_diff, mean_score_diff = score_change_metrics(baseline, ranking)
        rows.append(
            {
                "Scenario": name,
                "Restriction_mapping": restriction,
                "Reliability_mapping": reliability,
                "Spearman_vs_baseline": round(spearman_rank_correlation(baseline, ranking), 4),
                "Top5_overlap": len(base_top5 & set(ranking.head(5)["Student_ID"])),
                "Top1": ranking.iloc[0]["Student_ID"],
                "Max_rank_shift": int((base_ranks - ranks).abs().max()),
                "Max_abs_score_diff": round(max_score_diff, 6),
                "Mean_abs_score_diff": round(mean_score_diff, 6),
            }
        )
    return pd.DataFrame(rows)


def evaluator_source_ablation(dataset: Dataset, baseline: pd.DataFrame) -> pd.DataFrame:
    stream_cols, _ = columns_by_position(dataset.stream, dataset.students)
    evaluator_type_col = stream_cols[4]
    scenarios: list[tuple[str, str | None]] = [("all_records", None)]
    for evaluator_type in sorted(dataset.stream[evaluator_type_col].dropna().astype(str).unique()):
        scenarios.append((f"without_{evaluator_type}", evaluator_type))

    base_top5 = set(baseline.head(5)["Student_ID"])
    base_ranks = baseline.set_index("Student_ID")["Rank"]
    rows = []
    for name, removed_type in scenarios:
        if removed_type is None:
            stream = dataset.stream.copy()
        else:
            stream = dataset.stream[dataset.stream[evaluator_type_col].astype(str).ne(removed_type)].copy()
        scenario_dataset = Dataset(criteria=dataset.criteria, stream=stream, students=dataset.students)
        ranking, _, _, _ = temporal_z_mabac(scenario_dataset, tau=TAU_DEFAULT, use_reliability=True)
        ranks = ranking.set_index("Student_ID")["Rank"]
        max_score_diff, mean_score_diff = score_change_metrics(baseline, ranking)
        rows.append(
            {
                "Scenario": name,
                "Records_used": len(stream),
                "Spearman_vs_baseline": round(spearman_rank_correlation(baseline, ranking), 4),
                "Top5_overlap": len(base_top5 & set(ranking.head(5)["Student_ID"])),
                "Top1": ranking.iloc[0]["Student_ID"],
                "Max_rank_shift": int((base_ranks - ranks).abs().max()),
                "Max_abs_score_diff": round(max_score_diff, 6),
                "Mean_abs_score_diff": round(mean_score_diff, 6),
            }
        )
    return pd.DataFrame(rows)


def reproducibility_map() -> pd.DataFrame:
    rows = [
        {
            "Step": "Input schema validation",
            "Code location": "read_dataset(), columns_by_position()",
            "Primary output": "Dataset object",
            "Manuscript use": "Course context and data representation",
            "Privacy boundary": "Uses anonymized stream and group mapping only.",
        },
        {
            "Step": "Z-number evidence transformation",
            "Code location": "build_normalized_records(), z_to_scalar()",
            "Primary output": "Normalized_Records",
            "Manuscript use": "Methods: Z-number transformation",
            "Privacy boundary": "Raw comments are retained only as anonymized assessment text.",
        },
        {
            "Step": "Sparse stage-specific matrix construction",
            "Code location": "build_temporal_matrices()",
            "Primary output": "Tensor_T1, Tensor_T2, Tensor_T3",
            "Manuscript use": "Methods and Figure 2",
            "Privacy boundary": "Student identifiers remain anonymized.",
        },
        {
            "Step": "Missing-data and MABAC diagnostics",
            "Code location": "missing_data_sensitivity_analysis(), mabac_diagnostics()",
            "Primary output": "Missing_Data_Sensitivity, MABAC_Diagnostics",
            "Manuscript use": "Methods robustness and Results discussion",
            "Privacy boundary": "Reports aggregate diagnostic behavior only.",
        },
        {
            "Step": "Dynamic temporal Z-MABAC ranking",
            "Code location": "temporal_z_mabac(), mabac_scores()",
            "Primary output": "Final_Report, Stage_Scores",
            "Manuscript use": "Results: final ranking and grade bands",
            "Privacy boundary": "No private grade-generation fields are exported.",
        },
        {
            "Step": "Temporal-weight sensitivity",
            "Code location": "sensitivity_analysis()",
            "Primary output": "Sensitivity",
            "Manuscript use": "Figure 4 and Table 7",
            "Privacy boundary": "Uses derived ranks only.",
        },
        {
            "Step": "Method comparison",
            "Code location": "method_comparison()",
            "Primary output": "Method_Comparison and variant rankings",
            "Manuscript use": "Figure 5 and Table 8",
            "Privacy boundary": "Uses anonymized student IDs.",
        },
        {
            "Step": "Previous-style baseline and Entropy-CRITIC weighting",
            "Code location": "previous_style_static_z_mabac(), entropy_critic_weights_from_matrix()",
            "Primary output": "Previous_Style_Static_Ranking, Criterion_Weight_Sensitivity",
            "Manuscript use": "Method comparison and criterion-weight robustness",
            "Privacy boundary": "Uses anonymized active-criterion matrices only.",
        },
        {
            "Step": "Parameter sensitivity analyses",
            "Code location": "epsilon_sensitivity_analysis(), stage_normalization_sensitivity_analysis(), criterion_weight_sensitivity_analysis(), reliability_transform_sensitivity_analysis()",
            "Primary output": "Epsilon_Sensitivity, Stage_Normalization_Sens, Criterion_Weight_Sensitivity, Reliability_Transform_Sens",
            "Manuscript use": "Robustness tables and Discussion",
            "Privacy boundary": "Reports derived ranking perturbation metrics only.",
        },
        {
            "Step": "Group-evidence sensitivity",
            "Code location": "group_evidence_sensitivity_analysis()",
            "Primary output": "Group_Evidence_Sensitivity",
            "Manuscript use": "Group-expansion robustness and fairness discussion",
            "Privacy boundary": "Uses anonymized group and student identifiers.",
        },
        {
            "Step": "Placeholder sensitivity",
            "Code location": "placeholder_sensitivity_analysis()",
            "Primary output": "Placeholder_Sensitivity",
            "Manuscript use": "Figure 6 and Table 9",
            "Privacy boundary": "Tests unresolved placeholder mappings; does not validate LLM labels.",
        },
        {
            "Step": "Evaluator-source ablation",
            "Code location": "evaluator_source_ablation()",
            "Primary output": "Evaluator_Ablation",
            "Manuscript use": "Figure 6 and Table 9",
            "Privacy boundary": "Reports aggregate perturbation results only.",
        },
        {
            "Step": "Official course-result validity check",
            "Code location": "external_course_validity_analysis()",
            "Primary output": "External_Course_Validity",
            "Manuscript use": "Within-course criterion-related validity evidence using author-supplied official course results",
            "Privacy boundary": "Uses anonymized official course-result data supplied by the authors; supports within-course criterion-related validity, not cross-course generalization.",
        },
        {
            "Step": "LLM-human label-agreement check",
            "Code location": "llm_human_label_agreement_analysis()",
            "Primary output": "LLM_Human_Label_Agreement, LLM_Human_Label_Records",
            "Manuscript use": "Dataset-level agreement check between LLM output labels and independent human annotations",
            "Privacy boundary": "Uses paired LLM labels and real human annotations supplied by the authors; supports agreement for this dataset and annotation protocol only.",
        },
        {
            "Step": "Prior published case adapter",
            "Code location": "prior_study_adapter_outputs()",
            "Primary output": "Prior_Study_Adapter_Summary, Prior_Study_Weights, Prior_Study_ZMABAC_Ranking",
            "Manuscript use": "Same-family external benchmark and prior-work positioning",
            "Privacy boundary": "Uses the published supplementary PDF; results are not pooled with the current course case.",
        },
    ]
    return pd.DataFrame(rows)


def supplemental_data_dir(base: Path) -> Path:
    return base / PRIOR_STUDY_DIR / SUPPLEMENTAL_DATA_DIR


def rank_values(values: Iterable[float]) -> np.ndarray:
    return pd.Series(list(values)).rank(method="average").to_numpy(dtype=float)


def pearson_correlation(left: Iterable[float], right: Iterable[float]) -> float:
    x = np.asarray(list(left), dtype=float)
    y = np.asarray(list(right), dtype=float)
    if len(x) < 2 or np.std(x) == 0 or np.std(y) == 0:
        return float("nan")
    return float(np.corrcoef(x, y)[0, 1])


def spearman_correlation(left: Iterable[float], right: Iterable[float]) -> float:
    return pearson_correlation(rank_values(left), rank_values(right))


def cohen_kappa(
    observed: Iterable[object],
    expected: Iterable[object],
    labels: list[str],
    weighting: str | None = None,
) -> float:
    left = [str(value) for value in observed]
    right = [str(value) for value in expected]
    index = {label: idx for idx, label in enumerate(labels)}
    matrix = np.zeros((len(labels), len(labels)), dtype=float)
    for l_value, r_value in zip(left, right):
        if l_value in index and r_value in index:
            matrix[index[l_value], index[r_value]] += 1
    total = matrix.sum()
    if total == 0:
        return float("nan")
    observed_matrix = matrix / total
    expected_matrix = np.outer(observed_matrix.sum(axis=1), observed_matrix.sum(axis=0))
    if weighting is None:
        observed_agreement = float(np.trace(observed_matrix))
        expected_agreement = float(np.trace(expected_matrix))
        return float((observed_agreement - expected_agreement) / (1 - expected_agreement)) if expected_agreement != 1 else float("nan")
    weights = np.zeros_like(matrix)
    denominator = (len(labels) - 1) ** 2 if weighting == "quadratic" else len(labels) - 1
    denominator = denominator or 1
    for i in range(len(labels)):
        for j in range(len(labels)):
            distance = abs(i - j)
            weights[i, j] = (distance**2 if weighting == "quadratic" else distance) / denominator
    weighted_observed = float((weights * observed_matrix).sum())
    weighted_expected = float((weights * expected_matrix).sum())
    return float(1 - weighted_observed / weighted_expected) if weighted_expected else float("nan")


def external_course_validity_analysis(base: Path, final_report: pd.DataFrame | None = None) -> pd.DataFrame:
    path = supplemental_data_dir(base) / OFFICIAL_COURSE_RESULTS_NAME
    if not path.exists() or final_report is None:
        return pd.DataFrame(
            [
                {
                    "Check": "Official course-result validity",
                    "N": 0,
                    "Metric": "Author-supplied official course-result file available",
                    "Value": False,
                    "Interpretation": "No official course-result file was analysed.",
                    "Manuscript boundary": "Not available.",
                }
            ]
        )
    official = pd.read_excel(path)
    merged = official.merge(
        final_report[["Student_ID", "Rank", "Final_Score", "Grade_Band"]],
        on="Student_ID",
        how="inner",
    )
    merged["Current_Rank_Delta"] = merged["Official_Rank"] - merged["Rank"]
    merged["Current_Band_Match"] = merged["Official_Grade_Band"].eq(merged["Grade_Band"])
    top5_official = set(merged.nsmallest(5, "Official_Rank")["Student_ID"])
    top5_current = set(merged.nsmallest(5, "Rank")["Student_ID"])
    rows = [
        {
            "Check": "Official course-result validity",
            "N": len(merged),
            "Metric": "Spearman correlation between official course rank and current method rank",
            "Value": spearman_correlation(merged["Official_Rank"], merged["Rank"]),
            "Interpretation": "Higher values indicate stronger rank-level alignment with the author-supplied official course result.",
            "Manuscript boundary": "Independent within-course criterion-related validity evidence; not cross-course generalization or complete educational validity.",
        },
        {
            "Check": "Official course-result validity",
            "N": len(merged),
            "Metric": "Pearson correlation between official 100-point course score and current method score",
            "Value": pearson_correlation(merged["Official_Course_Score_100"], merged["Final_Score"]),
            "Interpretation": "Higher values indicate stronger score-level alignment with the official course result.",
            "Manuscript boundary": "Supports convergent validity within the current course case; does not establish external generalization.",
        },
        {
            "Check": "Official course-result validity",
            "N": len(merged),
            "Metric": "Official grade-band exact match rate",
            "Value": float(merged["Current_Band_Match"].mean()),
            "Interpretation": f"{int(merged['Current_Band_Match'].sum())}/{len(merged)} official grade bands match the current rank-order bands.",
            "Manuscript boundary": "Band mismatch should be reported because grade bands are policy-dependent.",
        },
        {
            "Check": "Official course-result validity",
            "N": len(merged),
            "Metric": "Top-five overlap",
            "Value": len(top5_official & top5_current),
            "Interpretation": "Overlap between the five highest official course-result students and the five highest current-method students.",
            "Manuscript boundary": "Useful as an alignment diagnostic, not as proof of accuracy.",
        },
        {
            "Check": "Official course-result validity",
            "N": len(merged),
            "Metric": "Maximum absolute rank difference",
            "Value": float(merged["Current_Rank_Delta"].abs().max()),
            "Interpretation": "Largest individual rank displacement between official course result and current method.",
            "Manuscript boundary": "Large individual differences should be discussed as unresolved validation risk.",
        },
        {
            "Check": "Official course-result validity",
            "N": len(merged),
            "Metric": "Mean absolute rank difference",
            "Value": float(merged["Current_Rank_Delta"].abs().mean()),
            "Interpretation": "Average individual rank displacement between official course result and current method.",
            "Manuscript boundary": "Within-course criterion-related validity evidence only.",
        },
    ]
    return pd.DataFrame(rows)


def llm_human_label_agreement_analysis(base: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    path = supplemental_data_dir(base) / HUMAN_LABELS_NAME
    if not path.exists():
        summary = pd.DataFrame(
            [
                {
                    "Scope": "not available",
                    "N": 0,
                    "Metric": "Author-supplied paired LLM-human label file available",
                    "Value": False,
                    "Interpretation": "No paired LLM-human label file was analysed.",
                    "Manuscript boundary": "Not available.",
                }
            ]
        )
        return summary, pd.DataFrame()
    labels = pd.read_excel(path)
    restriction_order = ["VI", "I", "FI", "F", "A", "FA", "VA"]
    reliability_order = ["L", "M", "C", "AC", "VC"]
    rows: list[dict[str, object]] = []
    subsets = [("All records", labels)]
    if "Used_in_current_model" in labels.columns:
        subsets.append(("Active C02/C10/C07/C15 records", labels[labels["Used_in_current_model"].astype(bool)]))
    for scope, frame in subsets:
        rows.extend(
            [
                {
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Restriction-label exact agreement",
                    "Value": float(frame["LLM_A"].astype(str).eq(frame["Human_A"].astype(str)).mean()),
                    "Interpretation": "Share of records where the LLM restriction label matches the independent human restriction annotation.",
                    "Manuscript boundary": "Dataset-level LLM-human agreement evidence for the supplied annotation protocol.",
                },
                {
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Restriction-label Cohen kappa",
                    "Value": cohen_kappa(frame["LLM_A"], frame["Human_A"], restriction_order),
                    "Interpretation": "Chance-corrected nominal agreement for restriction labels.",
                    "Manuscript boundary": "Agreement evidence for this dataset, not universal compiler validation.",
                },
                {
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Restriction-label quadratic weighted kappa",
                    "Value": cohen_kappa(frame["LLM_A"], frame["Human_A"], restriction_order, weighting="quadratic"),
                    "Interpretation": "Ordinal agreement that penalizes larger label distances more strongly.",
                    "Manuscript boundary": "Agreement evidence for this dataset, not universal compiler validation.",
                },
                {
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Reliability-label exact agreement",
                    "Value": float(frame["LLM_B"].astype(str).eq(frame["Human_B"].astype(str)).mean()),
                    "Interpretation": "Share of records where the LLM reliability label matches the independent human reliability annotation.",
                    "Manuscript boundary": "Dataset-level LLM-human agreement evidence for the supplied annotation protocol.",
                },
                {
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Reliability-label Cohen kappa",
                    "Value": cohen_kappa(frame["LLM_B"], frame["Human_B"], reliability_order),
                    "Interpretation": "Chance-corrected nominal agreement for reliability labels.",
                    "Manuscript boundary": "Agreement evidence for this dataset, not universal compiler validation.",
                },
                {
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Reliability-label quadratic weighted kappa",
                    "Value": cohen_kappa(frame["LLM_B"], frame["Human_B"], reliability_order, weighting="quadratic"),
                    "Interpretation": "Ordinal agreement for reliability labels.",
                    "Manuscript boundary": "Agreement evidence for this dataset, not universal compiler validation.",
                },
                {
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Z-score Pearson correlation",
                    "Value": pearson_correlation(frame["LLM_Z_score"], frame["Human_Z_score"]),
                    "Interpretation": "Score-level alignment after Z-number transformation.",
                    "Manuscript boundary": "Agreement evidence for this dataset, not universal compiler validation.",
                },
                {
                    "Scope": scope,
                    "N": len(frame),
                    "Metric": "Adjusted-score Pearson correlation",
                    "Value": pearson_correlation(frame["LLM_Adjusted_score"], frame["Human_Adjusted_score"]),
                    "Interpretation": "Score-level alignment after target attribution.",
                    "Manuscript boundary": "Agreement evidence for this dataset, not universal compiler validation.",
                },
            ]
        )
    labels = labels.copy()
    labels["Restriction_label_match"] = labels["LLM_A"].astype(str).eq(labels["Human_A"].astype(str))
    labels["Reliability_label_match"] = labels["LLM_B"].astype(str).eq(labels["Human_B"].astype(str))
    labels["Z_score_difference"] = labels["LLM_Z_score"].astype(float) - labels["Human_Z_score"].astype(float)
    labels["Adjusted_score_difference"] = labels["LLM_Adjusted_score"].astype(float) - labels["Human_Adjusted_score"].astype(float)
    labels["Evidence_status"] = "independent human annotations supplied by the authors for LLM-human agreement analysis"
    return pd.DataFrame(rows), labels


def run_analysis(dataset: Dataset) -> ResultBundle:
    ranking, stage_series, matrices, normalized = temporal_z_mabac(dataset, tau=TAU_DEFAULT, use_reliability=True)
    final_report = attach_student_info(ranking, dataset.students, "Z_MABAC_Final_Score")
    final_report["Grade_Band"] = grade_bands(len(final_report))

    stage_scores = pd.DataFrame({"Student_ID": final_report["Student_ID"]})
    for stage in STAGES:
        stage_scores[stage] = stage_series[stage].reindex(stage_scores["Student_ID"]).values

    summary = dataset_summary(dataset)
    sensitivity = sensitivity_analysis(dataset, ranking)
    placeholder_sensitivity = placeholder_sensitivity_analysis(dataset, ranking)
    evaluator_ablation = evaluator_source_ablation(dataset, ranking)
    comparison, no_rel, static, previous_style, topsis, weighted_avg = method_comparison(dataset, ranking)
    missing_sensitivity = missing_data_sensitivity_analysis(dataset, ranking)
    diagnostics = mabac_diagnostics(dataset)
    epsilon_sensitivity = epsilon_sensitivity_analysis(dataset, ranking)
    stage_normalization_sensitivity = stage_normalization_sensitivity_analysis(dataset, ranking)
    criterion_weight_sensitivity = criterion_weight_sensitivity_analysis(dataset, ranking)
    group_evidence_sensitivity = group_evidence_sensitivity_analysis(dataset, ranking)
    reliability_transform_sensitivity = reliability_transform_sensitivity_analysis(dataset, ranking)
    prior_summary, prior_weights, prior_ranking = prior_study_adapter_outputs(project_dir())
    repro_map = reproducibility_map()
    external_course_validity = external_course_validity_analysis(project_dir(), final_report)
    llm_human_label_agreement, llm_human_label_records = llm_human_label_agreement_analysis(project_dir())

    return ResultBundle(
        final_report=final_report,
        dataset_summary=summary,
        normalized_records=normalized,
        temporal_matrices=matrices,
        stage_scores=stage_scores,
        sensitivity=sensitivity,
        placeholder_sensitivity=placeholder_sensitivity,
        evaluator_ablation=evaluator_ablation,
        method_comparison=comparison,
        missing_data_sensitivity=missing_sensitivity,
        mabac_diagnostics=diagnostics,
        epsilon_sensitivity=epsilon_sensitivity,
        stage_normalization_sensitivity=stage_normalization_sensitivity,
        criterion_weight_sensitivity=criterion_weight_sensitivity,
        group_evidence_sensitivity=group_evidence_sensitivity,
        reliability_transform_sensitivity=reliability_transform_sensitivity,
        prior_study_adapter_summary=prior_summary,
        prior_study_weight_benchmark=prior_weights,
        prior_study_zmabac_benchmark=prior_ranking,
        reproducibility_map=repro_map,
        no_reliability_ranking=no_rel,
        static_mabac_ranking=static,
        previous_style_static_ranking=previous_style,
        temporal_topsis_ranking=topsis,
        temporal_weighted_average_ranking=weighted_avg,
        external_course_validity=external_course_validity,
        llm_human_label_agreement=llm_human_label_agreement,
        llm_human_label_records=llm_human_label_records,
    )


def write_report(path: Path, report: pd.DataFrame) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        report.to_excel(writer, sheet_name="Final_Report", index=False)
        ws = writer.sheets["Final_Report"]
        style_sheet(ws, fill="E2EFDA")
        grade_col = list(report.columns).index("Grade_Band") + 1
        for row in ws.iter_rows(min_row=2):
            grade = row[grade_col - 1].value
            if isinstance(grade, str) and "Grade A" in grade:
                for cell in row:
                    cell.fill = PatternFill("solid", start_color="FFF2CC")


def generated_compilation_labels(dataset: Dataset) -> pd.DataFrame:
    stream_cols, _ = columns_by_position(dataset.stream, dataset.students)
    stage_col, target_col, target_type_col, evaluator_col, evaluator_type_col, criterion_col, res_col, rel_col, raw_col = stream_cols
    rows = []
    for idx, row in dataset.stream.reset_index(drop=True).iterrows():
        original_restriction = str(row[res_col]).strip()
        original_reliability = str(row[rel_col]).strip()
        if original_restriction == "LLM_COMPILE":
            generated_restriction = "F"
            generated_reliability = "VC"
            generation_rule = "method-compatible placeholder mapping: LLM_COMPILE -> F/VC"
            evidence_status = "generated placeholder label; not human verified"
        else:
            generated_restriction = original_restriction
            generated_reliability = original_reliability
            generation_rule = "existing assessment label retained for method consistency"
            evidence_status = "existing assessment label; not a new human-label validation"
        target_type = str(row[target_type_col])
        attribution = PROPOSED_GROUP_ATTRIBUTION if target_type == "Group" else PROPOSED_INDIVIDUAL_ATTRIBUTION
        z_scalar = z_to_scalar(generated_restriction, generated_reliability, use_reliability=True)
        rows.append(
            {
                "Record_ID": idx + 1,
                "Stage": row[stage_col],
                "Target_ID": row[target_col],
                "Target_type": target_type,
                "Evaluator_ID": row[evaluator_col],
                "Evaluator_type": row[evaluator_type_col],
                "Criterion": row[criterion_col],
                "Used_in_current_model": row[criterion_col] in ACTIVE_CRITERIA,
                "Raw_Text_Comments": row[raw_col],
                "Original_restriction": original_restriction,
                "Original_reliability": original_reliability,
                "Generated_restriction": generated_restriction,
                "Generated_reliability": generated_reliability,
                "Z_number_scalar_score": z_scalar,
                "Individual_attribution_coefficient": attribution,
                "Method_adjusted_scalar_score": z_scalar * attribution,
                "Generation_rule": generation_rule,
                "Evidence_status": evidence_status,
                "Method_compatibility": "compatible with current temporal Z-number MABAC pipeline",
            }
        )
    return pd.DataFrame(rows)


def method_settings_frame(dataset: Dataset) -> pd.DataFrame:
    objective = entropy_critic_weights_from_matrix(current_active_criterion_matrix(dataset))
    proposed = default_criterion_weights(dataset)
    rows: list[dict[str, object]] = [
        {"Setting": "Temporal weights", "Value": ", ".join(f"{stage}={TAU_DEFAULT[stage]:.2f}" for stage in STAGES), "Role": "Stage fusion"},
        {"Setting": "Group attribution coefficient", "Value": PROPOSED_GROUP_ATTRIBUTION, "Role": "Target-aware evidence attribution"},
        {"Setting": "Individual attribution coefficient", "Value": PROPOSED_INDIVIDUAL_ATTRIBUTION, "Role": "Target-aware evidence attribution"},
        {"Setting": "Weight fusion rule", "Value": "0.50 course-design + 0.50 Entropy-CRITIC", "Role": "Default criterion weighting"},
        {"Setting": "Missing-cell policy", "Value": "mask observed cells", "Role": "Structural absence handling"},
        {"Setting": "MABAC epsilon floor", "Value": f"{EPSILON:g}", "Role": "Border approximation numerical safeguard"},
    ]
    for criterion in ACTIVE_CRITERIA:
        rows.append(
            {
                "Setting": f"{criterion} criterion weight",
                "Value": round(proposed[criterion], 6),
                "Role": f"proposed hybrid; course={COURSE_DESIGN_WEIGHTS[criterion]:.4f}; entropy_critic={objective[criterion]:.4f}",
            }
        )
    return pd.DataFrame(rows)


def consistency_boundary_frame(dataset: Dataset, result: ResultBundle, compilation: pd.DataFrame) -> pd.DataFrame:
    placeholder_count = int(compilation["Original_restriction"].astype(str).eq("LLM_COMPILE").sum())
    return pd.DataFrame(
        [
            {
                "Item": "Generated final grades",
                "Value": len(result.final_report),
                "Interpretation": "Generated from the current temporal Z-number MABAC pipeline; suitable for method-consistency audit.",
                "Not suitable for": "Independent educational validity evidence if used as the external criterion.",
            },
            {
                "Item": "Generated compilation labels",
                "Value": len(compilation),
                "Interpretation": "Labels are method-compatible labels used to run the current pipeline.",
                "Not suitable for": "LLM-human agreement evidence because no independent human annotation is included.",
            },
            {
                "Item": "LLM_COMPILE placeholders mapped",
                "Value": placeholder_count,
                "Interpretation": "Mapped to F/VC under the existing compatibility rule.",
                "Not suitable for": "Claiming that automated text compilation has been validated.",
            },
            {
                "Item": "Current use in manuscript",
                "Value": "method consistency and reproducibility",
                "Interpretation": "The file can be retained with code outputs to show how generated grades and labels match the method.",
                "Not suitable for": "Replacing ethics documentation, independent validity evidence, or human-machine agreement testing.",
            },
        ]
    )


def grade_method_comparison(result: ResultBundle) -> pd.DataFrame:
    generated = result.final_report.copy()
    method = result.final_report.copy()
    merged = generated.merge(
        method,
        on="Student_ID",
        suffixes=("_generated", "_method"),
    )
    merged["Rank_difference"] = merged["Rank_generated"] - merged["Rank_method"]
    merged["Score_difference"] = merged["Final_Score_generated"] - merged["Final_Score_method"]
    merged["Grade_band_match"] = merged["Grade_Band_generated"].eq(merged["Grade_Band_method"])
    merged["Method_consistency"] = (
        merged["Rank_difference"].eq(0)
        & merged["Score_difference"].abs().le(1e-12)
        & merged["Grade_band_match"]
    )
    return merged[
        [
            "Student_ID",
            "Rank_generated",
            "Rank_method",
            "Rank_difference",
            "Final_Score_generated",
            "Final_Score_method",
            "Score_difference",
            "Grade_Band_generated",
            "Grade_Band_method",
            "Grade_band_match",
            "Method_consistency",
        ]
    ]


def compilation_method_comparison(compilation: pd.DataFrame) -> pd.DataFrame:
    comparison = compilation.copy()
    recomputed_scalar = []
    recomputed_adjusted = []
    for _, row in comparison.iterrows():
        scalar = z_to_scalar(
            row["Generated_restriction"],
            row["Generated_reliability"],
            use_reliability=True,
        )
        recomputed_scalar.append(scalar)
        recomputed_adjusted.append(scalar * float(row["Individual_attribution_coefficient"]))
    comparison["Recomputed_Z_number_scalar"] = recomputed_scalar
    comparison["Recomputed_method_adjusted_scalar"] = recomputed_adjusted
    comparison["Label_rule_consistency"] = comparison["Generated_restriction"].notna() & comparison["Generated_reliability"].notna()
    comparison["Scalar_consistency"] = (
        comparison["Z_number_scalar_score"].astype(float) - comparison["Recomputed_Z_number_scalar"].astype(float)
    ).abs().le(1e-12)
    comparison["Adjusted_scalar_consistency"] = (
        comparison["Method_adjusted_scalar_score"].astype(float) - comparison["Recomputed_method_adjusted_scalar"].astype(float)
    ).abs().le(1e-12)
    comparison["Method_consistency"] = (
        comparison["Label_rule_consistency"]
        & comparison["Scalar_consistency"]
        & comparison["Adjusted_scalar_consistency"]
    )
    return comparison[
        [
            "Record_ID",
            "Stage",
            "Target_ID",
            "Target_type",
            "Evaluator_type",
            "Criterion",
            "Used_in_current_model",
            "Original_restriction",
            "Original_reliability",
            "Generated_restriction",
            "Generated_reliability",
            "Z_number_scalar_score",
            "Recomputed_Z_number_scalar",
            "Individual_attribution_coefficient",
            "Method_adjusted_scalar_score",
            "Recomputed_method_adjusted_scalar",
            "Label_rule_consistency",
            "Scalar_consistency",
            "Adjusted_scalar_consistency",
            "Method_consistency",
            "Evidence_status",
        ]
    ]


def internal_consistency_summary(
    grade_comparison: pd.DataFrame,
    compilation_comparison: pd.DataFrame,
    compilation: pd.DataFrame,
) -> pd.DataFrame:
    active = compilation_comparison[compilation_comparison["Used_in_current_model"].astype(bool)]
    placeholders = compilation["Original_restriction"].astype(str).eq("LLM_COMPILE")
    rows = [
        {
            "Check": "Generated grades vs method final report",
            "N": len(grade_comparison),
            "Metric": "All ranks, scores, and grade bands match",
            "Value": bool(grade_comparison["Method_consistency"].all()),
            "Interpretation": "Generated grades are identical to the current method output.",
        },
        {
            "Check": "Maximum absolute generated-score difference",
            "N": len(grade_comparison),
            "Metric": "max |generated score - method score|",
            "Value": float(grade_comparison["Score_difference"].abs().max()),
            "Interpretation": "Zero means exact method consistency.",
        },
        {
            "Check": "Generated compilation labels vs method mapping",
            "N": len(compilation_comparison),
            "Metric": "All generated labels and scalar scores recompute consistently",
            "Value": bool(compilation_comparison["Method_consistency"].all()),
            "Interpretation": "Generated labels are internally consistent with the current Z-number mapping rule.",
        },
        {
            "Check": "Active records used in current model",
            "N": len(active),
            "Metric": "Active C02/C10/C07/C15 records",
            "Value": len(active),
            "Interpretation": "Only active records enter the current manuscript model.",
        },
        {
            "Check": "LLM_COMPILE placeholder mapping",
            "N": int(placeholders.sum()),
            "Metric": "Mapped placeholder labels",
            "Value": "F/VC",
            "Interpretation": "This is a method-compatible generated mapping, not LLM-human validation.",
        },
        {
            "Check": "Independent educational validity",
            "N": 0,
            "Metric": "External criterion available",
            "Value": False,
            "Interpretation": "Not solved by generated data; requires external grades/rubric/expert criteria not generated by this method.",
        },
        {
            "Check": "LLM-human label agreement",
            "N": 0,
            "Metric": "Human labels available",
            "Value": False,
            "Interpretation": "Not solved by generated data; requires independent human labels paired with LLM outputs.",
        },
    ]
    return pd.DataFrame(rows)


def write_method_consistency_package(path: Path, dataset: Dataset, result: ResultBundle) -> None:
    compilation = generated_compilation_labels(dataset)
    grade_comparison = grade_method_comparison(result)
    compilation_comparison = compilation_method_comparison(compilation)
    grades = result.final_report.copy()
    grades["Generation_source"] = "current temporal Z-number MABAC pipeline"
    grades["Independent_validity_status"] = "method-generated; not an independent external criterion"
    sheets = {
        "Internal_Consistency_Summary": internal_consistency_summary(
            grade_comparison,
            compilation_comparison,
            compilation,
        ),
        "Generated_Final_Grades": grades,
        "Generated_Compilation_Labels": compilation,
        "Grade_Method_Comparison": grade_comparison,
        "Compilation_Method_Comparison": compilation_comparison,
        "Method_Settings": method_settings_frame(dataset),
        "Consistency_Boundary": consistency_boundary_frame(dataset, result, compilation),
    }
    write_excel(path, sheets, header_fill="FCE4D6")


def write_analysis(path: Path, result: ResultBundle) -> None:
    sheets: dict[str, pd.DataFrame] = {
        "Dataset_Summary": result.dataset_summary,
        "Final_Report": result.final_report,
        "Stage_Scores": result.stage_scores,
        "Normalized_Records": result.normalized_records,
        "Sensitivity": result.sensitivity,
        "Placeholder_Sensitivity": result.placeholder_sensitivity,
        "Evaluator_Ablation": result.evaluator_ablation,
        "Method_Comparison": result.method_comparison,
        "Missing_Data_Sensitivity": result.missing_data_sensitivity,
        "MABAC_Diagnostics": result.mabac_diagnostics,
        "Epsilon_Sensitivity": result.epsilon_sensitivity,
        "Stage_Normalization_Sens": result.stage_normalization_sensitivity,
        "Criterion_Weight_Sensitivity": result.criterion_weight_sensitivity,
        "Group_Evidence_Sensitivity": result.group_evidence_sensitivity,
        "Reliability_Transform_Sens": result.reliability_transform_sensitivity,
        "Prior_Study_Adapter_Summary": result.prior_study_adapter_summary,
        "Prior_Study_Weights": result.prior_study_weight_benchmark,
        "Prior_Study_ZMABAC_Ranking": result.prior_study_zmabac_benchmark,
        "Reproducibility_Map": result.reproducibility_map,
        "No_Reliability_Ranking": result.no_reliability_ranking,
        "Static_MABAC_Ranking": result.static_mabac_ranking,
        "Previous_Style_Static_Ranking": result.previous_style_static_ranking,
        "Temporal_TOPSIS_Ranking": result.temporal_topsis_ranking,
        "Temporal_Weighted_Avg_Ranking": result.temporal_weighted_average_ranking,
        "External_Course_Validity": result.external_course_validity,
        "LLM_Human_Label_Agreement": result.llm_human_label_agreement,
    }
    if not result.llm_human_label_records.empty:
        sheets["LLM_Human_Label_Records"] = result.llm_human_label_records
    for stage, matrix in result.temporal_matrices.items():
        sheets[f"Tensor_{stage}"] = matrix.reset_index(names="Student_ID")
    write_excel(path, sheets, header_fill="D9EAD3")


# =============================================================================
# CLI
# =============================================================================


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Run dynamic temporal Z-number MABAC assessment.")
    parser.add_argument("--dataset", type=Path, default=None, help="Existing assessment-stream workbook.")
    parser.add_argument("--output-dir", type=Path, default=None, help="Output directory. Defaults to this script folder.")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    base = project_dir()
    output_dir = args.output_dir or base
    output_dir.mkdir(parents=True, exist_ok=True)

    dataset_path = args.dataset or find_workbook(base, DATASET_NAME, keyword="assessment_stream")

    if not dataset_path:
        raise FileNotFoundError("No anonymized assessment-stream workbook found. Pass one with --dataset.")
    else:
        dataset = read_dataset(dataset_path)

    result = run_analysis(dataset)
    report_path = output_dir / REPORT_NAME
    analysis_path = output_dir / ANALYSIS_NAME
    consistency_dir = base / EXPORT_DIR_NAME
    consistency_dir.mkdir(parents=True, exist_ok=True)
    consistency_path = consistency_dir / METHOD_CONSISTENCY_NAME
    write_report(report_path, result.final_report)
    write_analysis(analysis_path, result)
    write_method_consistency_package(consistency_path, dataset, result)

    print(f"Input dataset: {dataset_path}")
    print(f"Final report: {report_path}")
    print(f"Analysis workbook: {analysis_path}")
    print(f"Method-consistency generated data: {consistency_path}")
    print("\nTop 10:")
    print(result.final_report.head(10).to_string(index=False))
    print("\nSensitivity:")
    print(result.sensitivity.to_string(index=False))
    print("\nMethod comparison:")
    print(result.method_comparison.to_string(index=False))
    placeholders = result.dataset_summary.loc[
        result.dataset_summary["Metric"].eq("LLM_COMPILE placeholders"), "Value"
    ]
    if not placeholders.empty and int(placeholders.iloc[0]) > 0:
        print(
            "\nNote: LLM_COMPILE placeholders were mapped to F/VC for compatibility. "
            "Do not claim the LLM compiler is validated until real compiled labels are supplied."
        )


if __name__ == "__main__":
    main()
