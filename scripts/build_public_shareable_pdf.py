from __future__ import annotations

from pathlib import Path

import pandas as pd
from PIL import Image as PILImage
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import Image as RLImage
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


PROJECT = Path(__file__).resolve().parents[1]
EXPORT_DIR = PROJECT / "results"
FIG_DIR = EXPORT_DIR / "figures"
PUBLIC_XLSX = EXPORT_DIR / "public_anonymized_assessment_package.xlsx"
OUT = EXPORT_DIR / "public_shareable_assessment_package.pdf"


def clean(value: object) -> str:
    if pd.isna(value):
        return ""
    if isinstance(value, float):
        return f"{value:.4f}"
    return str(value)


def add_df_table(story: list, frame: pd.DataFrame, max_rows: int | None = None, max_cols: int | None = None) -> None:
    if max_rows is not None:
        frame = frame.head(max_rows)
    if max_cols is not None:
        frame = frame.iloc[:, :max_cols]
    cell_style = ParagraphStyle(
        "SmallTableCell",
        parent=STYLES["Normal"],
        fontName="Helvetica",
        fontSize=6.4,
        leading=7.5,
        wordWrap="CJK",
    )
    header_style = ParagraphStyle(
        "SmallTableHeader",
        parent=cell_style,
        fontName="Helvetica-Bold",
        textColor=colors.white,
    )
    data = [[Paragraph(clean(col), header_style) for col in frame.columns]]
    data.extend([[Paragraph(clean(value), cell_style) for value in row] for row in frame.to_numpy()])
    usable_width = A4[0] - 1.2 * inch
    col_count = max(len(frame.columns), 1)
    if col_count == 2:
        col_widths = [usable_width * 0.36, usable_width * 0.64]
    elif col_count == 3:
        col_widths = [usable_width * 0.24, usable_width * 0.30, usable_width * 0.46]
    elif col_count == 4:
        col_widths = [usable_width * 0.18, usable_width * 0.28, usable_width * 0.28, usable_width * 0.26]
    else:
        col_widths = [usable_width / col_count] * col_count
    table = Table(data, repeatRows=1, hAlign="LEFT", colWidths=col_widths)
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#2B6CB0")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 7),
                ("LEADING", (0, 0), (-1, -1), 8),
                ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#CBD5E0")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F7FAFC")]),
                ("LEFTPADDING", (0, 0), (-1, -1), 3),
                ("RIGHTPADDING", (0, 0), (-1, -1), 3),
                ("TOPPADDING", (0, 0), (-1, -1), 2),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
            ]
        )
    )
    story.append(table)
    story.append(Spacer(1, 0.12 * inch))


def add_png(story: list, file_name: str, caption: str, width: float = 6.45) -> None:
    image_path = FIG_DIR / file_name
    with PILImage.open(image_path) as img:
        px_w, px_h = img.size
    draw_w = width * inch
    draw_h = draw_w * px_h / px_w
    max_h = 6.0 * inch
    if draw_h > max_h:
        draw_h = max_h
        draw_w = draw_h * px_w / px_h
    story.append(RLImage(str(image_path), width=draw_w, height=draw_h))
    story.append(Paragraph(caption, STYLES["Caption"]))
    story.append(Spacer(1, 0.15 * inch))


def build() -> None:
    sheets = pd.read_excel(PUBLIC_XLSX, sheet_name=None)

    doc = SimpleDocTemplate(
        str(OUT),
        pagesize=A4,
        rightMargin=0.5 * inch,
        leftMargin=0.5 * inch,
        topMargin=0.55 * inch,
        bottomMargin=0.55 * inch,
    )

    story: list = []
    story.append(Paragraph("Public Shareable Assessment Package", STYLES["PkgTitle"]))
    story.append(Paragraph("Temporal Z-number MABAC assessment decision-support framework", STYLES["PkgSubtitle"]))
    story.append(Spacer(1, 0.2 * inch))
    story.append(
        Paragraph(
            "This PDF integrates the shareable manuscript evidence: anonymized assessment data summaries, public ranking outputs, robustness checks, official course-result validity summaries, LLM-human label-agreement summaries, multi-semester model summaries, reproducibility mapping, and manuscript figures. Private grade-generation materials are excluded and are not part of the public evidence chain. The previously published PLOS One dataset is treated as same-family external material for positioning and possible future adapter-based validation; it is not pooled with the current anonymized course case.",
            STYLES["Body"],
        )
    )
    story.append(Spacer(1, 0.18 * inch))
    story.append(Paragraph("Included public files and outputs", STYLES["Heading2"]))
    included = pd.DataFrame(
        {
            "Material": [
                "public_anonymized_assessment_package.xlsx",
                "manuscript_tables.xlsx",
                "figures/*.png, *.svg, *.pdf, *.tiff",
                "src/temporal_z_mabac_pipeline.py",
                "scripts/generate_manuscript_figures.py",
            ],
            "Role": [
                "Public anonymized dataset, derived model outputs, official course-result validity summaries, LLM-human agreement summaries, and multi-semester model summaries",
                "Separated manuscript tables",
                "Separated manuscript figure files",
                "Main analysis and reproducibility script",
                "Python figure-generation script",
            ],
        }
    )
    add_df_table(story, included)
    story.append(Paragraph("Dataset summary", STYLES["Heading2"]))
    add_df_table(story, sheets["Dataset_Summary"])
    story.append(PageBreak())
    story.append(Paragraph("Public final ranking", STYLES["Heading2"]))
    add_df_table(story, sheets["Public_Final_Ranking"], max_rows=28)
    story.append(PageBreak())

    story.append(Paragraph("Key figures", STYLES["PkgHeading1"]))
    add_png(story, "figure01_framework.png", "Figure 1. Assessment framework.")
    add_png(story, "figure03_final_ranking.png", "Figure 3. Final ranking and grade-band allocation.", width=5.9)
    story.append(PageBreak())
    add_png(story, "figure04_temporal_weight_sensitivity.png", "Figure 4. Temporal-weight sensitivity.")
    add_png(story, "figure05_method_comparison.png", "Figure 5. Method comparison and rank trajectories.")
    story.append(PageBreak())
    add_png(story, "figure06_placeholder_robustness.png", "Figure 6. Placeholder scope and stress-test effect.")
    add_png(story, "figure07_evaluator_source_ablation.png", "Figure 7. Evaluator-source dependence diagnostic matrix.")

    story.append(Paragraph("Robustness and comparison outputs", STYLES["PkgHeading1"]))
    story.append(Paragraph("Temporal-weight sensitivity", STYLES["Heading2"]))
    add_df_table(story, sheets["Sensitivity"])
    story.append(Paragraph("Method comparison", STYLES["Heading2"]))
    add_df_table(story, sheets["Method_Comparison"])
    story.append(Paragraph("Missing-data sensitivity", STYLES["Heading2"]))
    add_df_table(story, sheets["Missing_Data_Sensitivity"])
    story.append(Paragraph("MABAC diagnostics", STYLES["Heading2"]))
    add_df_table(story, sheets["MABAC_Diagnostics"], max_rows=12)
    story.append(Paragraph("Epsilon sensitivity", STYLES["Heading2"]))
    add_df_table(story, sheets["Epsilon_Sensitivity"])
    story.append(Paragraph("Stage-score normalization sensitivity", STYLES["Heading2"]))
    add_df_table(story, sheets["Stage_Normalization_Sens"])
    story.append(Paragraph("Criterion-weight sensitivity", STYLES["Heading2"]))
    add_df_table(story, sheets["Criterion_Weight_Sensitivity"])
    story.append(Paragraph("Group-evidence sensitivity", STYLES["Heading2"]))
    add_df_table(story, sheets["Group_Evidence_Sensitivity"])
    story.append(Paragraph("Reliability-transform sensitivity", STYLES["Heading2"]))
    add_df_table(story, sheets["Reliability_Transform_Sens"])
    story.append(Paragraph("Placeholder sensitivity", STYLES["Heading2"]))
    add_df_table(story, sheets["Placeholder_Sensitivity"])
    story.append(Paragraph("Evaluator-source ablation", STYLES["Heading2"]))
    add_df_table(story, sheets["Evaluator_Ablation"])
    story.append(Paragraph("Official course-result validity", STYLES["Heading2"]))
    add_df_table(story, sheets["External_Course_Validity"])
    story.append(Paragraph("LLM-human label agreement", STYLES["Heading2"]))
    add_df_table(story, sheets["LLM_Human_Label_Agreement"], max_rows=16)
    story.append(Paragraph("Multi-semester temporal Z-MABAC model summary", STYLES["Heading2"]))
    add_df_table(story, sheets["Semester_Model_Summary"])
    story.append(Paragraph("Multi-semester grade-band distribution", STYLES["Heading2"]))
    add_df_table(story, sheets["Semester_Grade_Distribution"])
    story.append(Paragraph("Top ten model-ranked students in each semester run", STYLES["Heading2"]))
    add_df_table(story, sheets["Semester_Top10"], max_rows=30)
    story.append(PageBreak())

    story.append(Paragraph("Reproducibility map", STYLES["PkgHeading1"]))
    add_df_table(story, sheets["Reproducibility_Map"], max_rows=20)
    story.append(
        Paragraph(
            "Boundary note: the shareable package supports reproduction of manuscript-level calculations from anonymized assessment-stream data and derived result sheets. It includes author-supplied official course-result validity summaries, LLM-human agreement summaries, and multi-semester model summaries as bounded reproducibility context. It does not include or describe private internal grade-generation materials and does not merge the previous published case or other semester cohorts into the present 28-student temporal Z-MABAC case.",
            STYLES["Body"],
        )
    )

    doc.build(story)
    print(OUT)


STYLES = getSampleStyleSheet()
STYLES.add(ParagraphStyle(name="PkgTitle", parent=STYLES["Title"], alignment=TA_CENTER, fontSize=16, leading=20, textColor=colors.HexColor("#1A202C")))
STYLES.add(ParagraphStyle(name="PkgSubtitle", parent=STYLES["Normal"], alignment=TA_CENTER, fontSize=10, leading=13, textColor=colors.HexColor("#4A5568")))
STYLES.add(ParagraphStyle(name="PkgHeading1", parent=STYLES["Heading1"], fontSize=13, leading=16, textColor=colors.HexColor("#2B6CB0")))
STYLES.add(ParagraphStyle(name="PkgHeading2", parent=STYLES["Heading2"], fontSize=10.5, leading=13, textColor=colors.HexColor("#2C7A7B")))
STYLES.add(ParagraphStyle(name="Body", parent=STYLES["BodyText"], fontSize=9, leading=12))
STYLES.add(ParagraphStyle(name="Caption", parent=STYLES["BodyText"], fontSize=7.5, leading=9, textColor=colors.HexColor("#4A5568"), spaceAfter=6))


if __name__ == "__main__":
    build()
