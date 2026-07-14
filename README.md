# Temporal Z-number MABAC Assessment Pipeline

This repository contains the public reproducibility code for a temporal Z-number MABAC decision-support workflow for process-oriented project-based learning assessment. The code runs on anonymized assessment-stream workbooks and produces final rankings, robustness checks, method-comparison tables, validation summaries, and manuscript figures.

GitHub repository: [zyqml/temporal-z-mabac-pbl-assessment](https://github.com/zyqml/temporal-z-mabac-pbl-assessment)

Private grade-generation inputs are not part of this repository. The `data/` folder contains only anonymized, shareable reproducibility inputs.

## Repository structure

```text
.
??? data/
?   ??? .gitkeep
??? results/
?   ??? figures/
?   ?   ??? .gitkeep
?   ??? .gitkeep
??? scripts/
?   ??? build_public_shareable_pdf.py
?   ??? generate_manuscript_figures.py
?   ??? run_external_validation.py
?   ??? run_pipeline.py
??? src/
?   ??? __init__.py
?   ??? temporal_z_mabac_pipeline.py
??? .gitignore
??? README.md
??? requirements.txt
```

## Included input files

The main pipeline uses the included anonymized workbook:

```text
data/anonymized_assessment_stream.xlsx
```

The workbook must contain these sheets:

- `Criteria_Weights`
- `Assessment_Stream`
- `Student_Group_Map`

For external validation, the following included files are used:

- `real_course_results_S1.xlsx`, `real_course_results_S2.xlsx`, `real_course_results_S3.xlsx`
- `real_assessment_stream_S1.xlsx`, `real_assessment_stream_S2.xlsx`, `real_assessment_stream_S3.xlsx`
- `real_human_labels_S1.xlsx`, `real_human_labels_S2.xlsx`, `real_human_labels_S3.xlsx`
- `data_inventory.xlsx`

The package also supports optional single-case validation files named `real_course_results.xlsx` and `real_human_labels.xlsx`.

Input workbooks use English display headers with spaces, for example `Student ID`, `Group ID`, `Official Rank`, `Official Course Score 100`, and `Official Grade Band`. Human-label workbooks use headers such as `LLM A`, `LLM B`, `Human A`, `Human B`, `LLM Z Score`, `Human Z Score`, `LLM Adjusted Score`, and `Human Adjusted Score`. The scripts normalize these display headers internally during execution.

## Installation

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

On macOS or Linux, activate the environment with:

```bash
source .venv/bin/activate
```

## Reproduce the main analysis

```bash
python scripts/run_pipeline.py --dataset data/anonymized_assessment_stream.xlsx --output-dir results
```

Main outputs:

- `results/temporal_z_mabac_final_report.xlsx`
- `results/temporal_z_mabac_validation_analysis.xlsx`
- `results/method_consistency_generated_data.xlsx`

## Generate manuscript figures

Run the main analysis first, then run:

```bash
python scripts/generate_manuscript_figures.py
```

Figures are written to `results/figures/` in PNG, SVG, PDF, and TIFF formats.

## Run external validation

After placing the semester-level validation files in `data/`, run:

```bash
python scripts/run_external_validation.py
```

The script writes:

```text
results/external_validation_full.xlsx
```

## Build a public PDF package

If `results/public_anonymized_assessment_package.xlsx` and figure files are available, run:

```bash
python scripts/build_public_shareable_pdf.py
```

## Method summary

The implementation performs five main steps:

1. Convert Z-number linguistic labels into scalar scores using triangular fuzzy restriction and reliability components.
2. Expand group-level and individual-level records into student-level evidence with target-aware attribution coefficients.
3. Build stage-specific criterion matrices for T1, T2, and T3 while masking structurally missing cells.
4. Compute fused criterion weights from course-design weights and Entropy-CRITIC objective weights.
5. Apply temporal Z-number MABAC, sensitivity checks, method ablations, external course-result validation, and LLM-human label-agreement analysis.

## Public-data boundary

Do not upload private grade-generation inputs or identifiable student records. The repository is intended for anonymized assessment streams and derived reproducibility artifacts only.
