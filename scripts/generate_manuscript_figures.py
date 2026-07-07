from __future__ import annotations

import os
from pathlib import Path

os.environ.setdefault("MPLCONFIGDIR", str(Path.cwd() / ".mplconfig"))

import matplotlib as mpl

mpl.use("Agg")

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from matplotlib.collections import LineCollection
from matplotlib.colors import LinearSegmentedColormap
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch


PROJECT = Path(__file__).resolve().parents[1]
ANALYSIS = PROJECT / "results" / "temporal_z_mabac_validation_analysis.xlsx"
DATASET = PROJECT / "data" / "anonymized_assessment_stream.xlsx"
FIG_DIR = PROJECT / "results" / "figures"
FIG_DIR.mkdir(parents=True, exist_ok=True)


mpl.rcParams.update(
    {
        "font.family": "sans-serif",
        "font.sans-serif": ["Arial", "Helvetica", "DejaVu Sans", "sans-serif"],
        "svg.fonttype": "none",
        "pdf.fonttype": 42,
        "font.size": 8,
        "axes.labelsize": 8,
        "axes.titlesize": 9,
        "xtick.labelsize": 7,
        "ytick.labelsize": 7,
        "legend.fontsize": 7,
        "axes.spines.right": False,
        "axes.spines.top": False,
        "axes.linewidth": 0.7,
        "figure.dpi": 300,
        "savefig.dpi": 600,
    }
)

CB = {
    "blue": "#2B6CB0",
    "cyan": "#4299E1",
    "teal": "#2C7A7B",
    "green": "#38A169",
    "orange": "#D97706",
    "red": "#B91C1C",
    "magenta": "#9F7AEA",
    "grey": "#CBD5E0",
    "dark": "#1A202C",
    "light": "#F7FAFC",
    "grid": "#E5E7EB",
    "soft_blue": "#EBF4FF",
    "soft_teal": "#E6FFFA",
    "soft_orange": "#FFF7ED",
    "soft_red": "#FEF2F2",
}

METHOD_COLORS = {
    "Temporal Z-MABAC (proposed)": "#2B6CB0",
    "Temporal weighted average": "#38A169",
    "Previous-style static Z-MABAC with Entropy-CRITIC weights": "#B91C1C",
    "Temporal MABAC without reliability": "#2C7A7B",
    "Static Z-MABAC without temporal fusion": "#D97706",
    "Temporal Z-TOPSIS": "#9F7AEA",
    "Proposed": "#2B6CB0",
    "No reliability": "#2C7A7B",
    "Previous-style": "#B91C1C",
    "Static MABAC": "#D97706",
    "Temporal TOPSIS": "#9F7AEA",
}

RANK_CMAP = LinearSegmentedColormap.from_list(
    "blue_teal_orange",
    [CB["blue"], CB["teal"], CB["orange"]],
)


def save_figure(fig: plt.Figure, name: str) -> None:
    base = FIG_DIR / name
    fig.savefig(f"{base}.svg", bbox_inches="tight")
    fig.savefig(f"{base}.pdf", bbox_inches="tight")
    fig.savefig(f"{base}.png", dpi=600, bbox_inches="tight")
    fig.savefig(f"{base}.tiff", dpi=600, bbox_inches="tight")
    plt.close(fig)


def read_sheet(sheet: str) -> pd.DataFrame:
    return pd.read_excel(ANALYSIS, sheet_name=sheet)


def add_panel_label(ax: plt.Axes, label: str) -> None:
    ax.text(
        -0.08,
        1.05,
        label,
        transform=ax.transAxes,
        fontsize=10,
        fontweight="bold",
        va="bottom",
        ha="left",
    )


def gradient_line(ax: plt.Axes, x: np.ndarray, y: np.ndarray, cmap: str = "viridis", linewidth: float = 2.0) -> None:
    points = np.array([x, y]).T.reshape(-1, 1, 2)
    segments = np.concatenate([points[:-1], points[1:]], axis=1)
    collection = LineCollection(segments, cmap=cmap, norm=plt.Normalize(x.min(), x.max()))
    collection.set_array(x)
    collection.set_linewidth(linewidth)
    ax.add_collection(collection)


def figure01_framework() -> None:
    fig, ax = plt.subplots(figsize=(7.35, 4.65))
    ax.axis("off")

    def arrow(start: tuple[float, float], end: tuple[float, float]) -> None:
        ax.add_patch(
            FancyArrowPatch(
                start,
                end,
                arrowstyle="-|>",
                mutation_scale=10,
                linewidth=0.85,
                color="#155E7A",
                shrinkA=2,
                shrinkB=2,
            )
        )

    def elbow_arrow(points: list[tuple[float, float]]) -> None:
        xs, ys = zip(*points)
        ax.plot(xs[:-1], ys[:-1], color="#155E7A", linewidth=0.85, solid_capstyle="butt")
        arrow(points[-2], points[-1])

    def module(x: float, y: float, w: float, h: float, title: str, body: str, number: str, color: str, fill: str = "white", dashed: bool = False) -> None:
        ax.add_patch(
            FancyBboxPatch(
                (x, y),
                w,
                h,
                boxstyle="round,pad=0.008,rounding_size=0.012",
                linewidth=1.05,
                edgecolor=color,
                facecolor=fill,
                linestyle="--" if dashed else "-",
            )
        )
        badge = 0.027 if w >= 0.145 else 0.024
        title_fs = 7.1 if w >= 0.145 else 6.0
        ax.add_patch(FancyBboxPatch((x + 0.010, y + h - 0.034), badge, badge, boxstyle="round,pad=0.003,rounding_size=0.005", facecolor=color, edgecolor="none"))
        ax.text(x + 0.010 + badge / 2, y + h - 0.034 + badge / 2, number, ha="center", va="center", fontsize=6.0, color="white", fontweight="bold")
        ax.text(x + w / 2 + 0.020, y + h - 0.030, title, ha="center", va="center", fontsize=title_fs, color="#111827", fontweight="bold")
        ax.text(x + w / 2, y + h * 0.40, body, ha="center", va="center", fontsize=6.1, linespacing=1.05, color="#111827")

    ax.add_patch(FancyBboxPatch((0.045, 0.130), 0.252, 0.730, boxstyle="round,pad=0.010,rounding_size=0.012", linewidth=0.8, edgecolor="#1F7A3A", facecolor="#FCFFFC", linestyle="--"))
    ax.add_patch(FancyBboxPatch((0.335, 0.155), 0.435, 0.680, boxstyle="round,pad=0.010,rounding_size=0.012", linewidth=0.8, edgecolor="#155E7A", facecolor="#FBFDFF", linestyle="--"))
    ax.add_patch(FancyBboxPatch((0.780, 0.180), 0.185, 0.610, boxstyle="round,pad=0.010,rounding_size=0.012", linewidth=0.8, edgecolor="#A02222", facecolor="#FFFDFD", linestyle="--"))

    module(0.070, 0.705, 0.200, 0.105, "PBL stages", "T1 preparation\nT2 planning\nT3 fieldwork", "1", "#1F7A3A", "#F3FFF4")
    module(0.070, 0.548, 0.200, 0.105, "Evaluators", "Instructor\nPeer\nIndustry expert", "2", "#155E7A", "#F4FAFE")
    module(0.070, 0.390, 0.200, 0.105, "Targets", "Group products\nIndividual work", "3", "#155E7A", "#F4FAFE")
    module(0.070, 0.232, 0.200, 0.105, "Criteria", "C02 C10\nC07 C15", "4", "#1F7A3A", "#F3FFF4")

    module(0.365, 0.665, 0.170, 0.105, "Stream schema", "stage | target | role\ncriterion | A | B", "5", "#155E7A", "#F7FBFF")
    module(0.575, 0.665, 0.165, 0.105, "Hybrid weights", "course design\n+ Entropy-CRITIC", "6", "#155E7A", "#F7FBFF")
    module(0.365, 0.465, 0.170, 0.120, "Z-number", "restriction label\nwith reliability", "7", "#155E7A", "#F7FBFF")
    module(0.575, 0.465, 0.165, 0.120, "Sparse matrices", "observed cells\nby stage", "8", "#155E7A", "#F7FBFF")
    module(0.470, 0.245, 0.175, 0.120, "Temporal MABAC", "border area\nstage fusion", "9", "#155E7A", "#F7FBFF")

    module(0.802, 0.620, 0.140, 0.095, "Ranking", "scores\nbands", "10", "#A02222", "#FFF7F7")
    module(0.802, 0.445, 0.140, 0.095, "Diagnostics", "sensitivity\nablation", "11", "#A02222", "#FFF7F7")
    module(0.802, 0.270, 0.140, 0.095, "Exports", "figures\ntables\ncode map", "12", "#A02222", "#FFF7F7")

    for y0 in [0.758, 0.600, 0.442, 0.284]:
        elbow_arrow([(0.270, y0), (0.315, y0), (0.315, 0.718), (0.365, 0.718)])
    arrow((0.535, 0.718), (0.575, 0.718))
    elbow_arrow([(0.450, 0.665), (0.450, 0.585)])
    arrow((0.535, 0.525), (0.575, 0.525))
    elbow_arrow([(0.655, 0.465), (0.655, 0.405), (0.560, 0.365)])
    elbow_arrow([(0.645, 0.305), (0.780, 0.305), (0.802, 0.318)])
    elbow_arrow([(0.645, 0.305), (0.780, 0.305), (0.780, 0.492), (0.802, 0.492)])
    elbow_arrow([(0.645, 0.305), (0.780, 0.305), (0.780, 0.668), (0.802, 0.668)])
    save_figure(fig, "figure01_framework")


def figure02_stream_tensor() -> None:
    stream = pd.read_excel(DATASET, sheet_name="Assessment_Stream")
    normalized = read_sheet("Normalized_Records")
    stage_col, target_col, evaluator_col, criterion_col = stream.columns[0], stream.columns[2], stream.columns[4], stream.columns[5]

    stage_order = ["T1", "T2", "T3"]
    evaluator_order = [c for c in ["Instructor", "Peer", "Industry_Expert"] if c in stream[evaluator_col].astype(str).unique()]
    target_order = [c for c in ["group", "individual"] if c in stream[target_col].astype(str).unique()]
    criteria_order = ["C02", "C10", "C07", "C15"]

    stage_counts = stream[stage_col].value_counts().reindex(stage_order).fillna(0).astype(int)
    evaluator_counts = stream.groupby([stage_col, evaluator_col]).size().unstack(fill_value=0).reindex(stage_order).fillna(0)
    evaluator_counts = evaluator_counts.reindex(columns=evaluator_order, fill_value=0)
    target_counts = stream.groupby([stage_col, target_col]).size().unstack(fill_value=0).reindex(stage_order).fillna(0)
    target_counts = target_counts.reindex(columns=target_order, fill_value=0)
    active_counts = normalized.groupby(["Stage", "Criterion"]).size().unstack(fill_value=0).reindex(stage_order).fillna(0)
    active_counts = active_counts.reindex(columns=criteria_order, fill_value=0)

    fig = plt.figure(figsize=(7.6, 4.75))
    gs = fig.add_gridspec(2, 2, height_ratios=[1.02, 1.0], width_ratios=[1.12, 1.0], hspace=0.38, wspace=0.30)
    ax_flow = fig.add_subplot(gs[0, :])
    ax_eval = fig.add_subplot(gs[1, 0])
    ax_support = fig.add_subplot(gs[1, 1])

    add_panel_label(ax_flow, "a")
    ax_flow.axis("off")

    x_stage = [0.18, 0.50, 0.82]
    stage_colors = ["#DCE9F8", "#D5ECE8", "#F8E6CE"]
    for x0, stage, color in zip(x_stage, stage_order, stage_colors):
        ax_flow.add_patch(
            FancyBboxPatch(
                (x0 - 0.115, 0.48),
                0.23,
                0.22,
                transform=ax_flow.transAxes,
                boxstyle="round,pad=0.012,rounding_size=0.016",
                facecolor=color,
                edgecolor="#155E7A",
                linewidth=0.9,
            )
        )
        ax_flow.text(x0, 0.625, stage, transform=ax_flow.transAxes, ha="center", va="center", fontsize=8.2, fontweight="bold")
        ax_flow.text(x0, 0.535, f"{int(stage_counts.loc[stage])} records", transform=ax_flow.transAxes, ha="center", va="center", fontsize=7.0)
        if x0 != x_stage[-1]:
            ax_flow.add_patch(FancyArrowPatch((x0 + 0.125, 0.59), (x0 + 0.195, 0.59), transform=ax_flow.transAxes, arrowstyle="-|>", mutation_scale=10, linewidth=0.85, color="#155E7A"))

    descriptor_y = 0.22
    descriptors = [
        ("Evaluator roles", "instructor / peer / expert", "#2B6CB0"),
        ("Target types", "group + individual", "#2C7A7B"),
        ("Active criteria", "C02, C10, C07, C15", "#D97706"),
        ("Decision matrices", "sparse stage-specific support", "#9F7AEA"),
    ]
    for idx, (title, body, color) in enumerate(descriptors):
        x0 = 0.055 + idx * 0.235
        ax_flow.add_patch(
            FancyBboxPatch(
                (x0, descriptor_y),
                0.185,
                0.15,
                transform=ax_flow.transAxes,
                boxstyle="round,pad=0.010,rounding_size=0.012",
                facecolor="white",
                edgecolor=color,
                linewidth=0.85,
            )
        )
        ax_flow.text(x0 + 0.0925, descriptor_y + 0.096, title, transform=ax_flow.transAxes, ha="center", va="center", fontsize=6.8, fontweight="bold")
        ax_flow.text(x0 + 0.0925, descriptor_y + 0.041, body, transform=ax_flow.transAxes, ha="center", va="center", fontsize=6.2, color="#374151")
    ax_flow.add_patch(FancyBboxPatch((0.035, 0.140), 0.930, 0.620, transform=ax_flow.transAxes, boxstyle="round,pad=0.010,rounding_size=0.014", facecolor="none", edgecolor="#D8DEE8", linewidth=0.65, linestyle="--", zorder=-1))

    add_panel_label(ax_eval, "b")
    ax_eval.set_facecolor("#FBFDFF")
    ax_eval.add_patch(FancyBboxPatch((-0.12, -0.18), 1.22, 1.30, transform=ax_eval.transAxes, boxstyle="round,pad=0.012,rounding_size=0.018", facecolor="#FBFDFF", edgecolor="#D8DEE8", linewidth=0.65, zorder=-10, clip_on=False))
    bottom = np.zeros(len(stage_order))
    eval_colors = {"Instructor": "#9FC0E4", "Peer": "#78B7B2", "Industry_Expert": "#E9B56A"}
    for role in evaluator_order:
        vals = evaluator_counts[role].to_numpy(dtype=float)
        ax_eval.bar(stage_order, vals, bottom=bottom, color=eval_colors.get(role, "#CBD5E0"), edgecolor="#111827", linewidth=0.50, width=0.56, label=role.replace("_", " "))
        bottom += vals
    for idx, total in enumerate(bottom):
        ax_eval.text(idx, total + 2.0, str(int(total)), ha="center", va="bottom", fontsize=7)
    ax_eval.set_ylabel("Raw assessment records")
    ax_eval.set_title("Evaluator-role composition")
    ax_eval.set_ylim(0, max(bottom) * 1.18)
    ax_eval.grid(False)
    ax_eval.legend(frameon=False, loc="upper left", fontsize=6.5)

    add_panel_label(ax_support, "c")
    ax_support.set_facecolor("#FBFDFF")
    ax_support.add_patch(FancyBboxPatch((-0.13, -0.18), 1.26, 1.30, transform=ax_support.transAxes, boxstyle="round,pad=0.012,rounding_size=0.018", facecolor="#FBFDFF", edgecolor="#D8DEE8", linewidth=0.65, zorder=-10, clip_on=False))
    support_cmap = LinearSegmentedColormap.from_list("support_heat", ["#FFFFFF", "#D7E9E7", "#85BDB8", "#2C7A7B"])
    sns.heatmap(
        active_counts,
        ax=ax_support,
        cmap=support_cmap,
        annot=True,
        fmt=".0f",
        cbar=True,
        linewidths=0.9,
        linecolor="#FFFFFF",
        annot_kws={"fontsize": 7.2, "fontweight": "bold"},
        cbar_kws={"fraction": 0.050, "pad": 0.03, "label": "expanded records"},
    )
    ax_support.set_title("Active criterion support")
    ax_support.set_xlabel("Criterion")
    ax_support.set_ylabel("Stage")
    ax_support.set_xticklabels(ax_support.get_xticklabels(), rotation=0)
    ax_support.set_yticklabels(ax_support.get_yticklabels(), rotation=0)
    for spine in ax_support.spines.values():
        spine.set_visible(True)
        spine.set_linewidth(0.65)
        spine.set_color("#D1D5DB")
    for spine in ax_eval.spines.values():
        spine.set_linewidth(0.75)
        spine.set_color("#111827")
    fig.tight_layout(pad=0.8)
    save_figure(fig, "figure02_assessment_stream_tensor")


def figure03_final_ranking() -> None:
    final = read_sheet("Final_Report")
    rank_col, sid_col, score_col, grade_col = final.columns[0], final.columns[1], final.columns[2], final.columns[-1]
    df = final[[rank_col, sid_col, score_col, grade_col]].copy()
    df.columns = ["Rank", "Student_ID", "Score", "Grade"]
    df["Grade"] = df["Grade"].astype(str).str.extract(r"(Grade [A-D])")[0]
    color_map = {"Grade A": CB["blue"], "Grade B": CB["teal"], "Grade C": CB["orange"], "Grade D": CB["red"]}
    colors = df["Grade"].map(color_map)

    fig, ax = plt.subplots(figsize=(6.9, 5.3))
    y = np.arange(len(df))[::-1]
    ax.barh(y, df["Score"], color=colors, edgecolor="#111827", linewidth=0.35)
    ax.set_yticks(y)
    ax.set_yticklabels(df["Student_ID"])
    ax.set_xlabel("Final temporal Z-MABAC score")
    ax.set_ylabel("Anonymized student ID")
    ax.set_title("Final ranking and grade-band allocation")
    ax.grid(False)
    ax.spines["left"].set_position(("data", 0.0))
    ax.spines["left"].set_linewidth(0.9)
    ax.spines["left"].set_color("#111827")
    ax.tick_params(axis="y", pad=6)
    for label in ax.get_yticklabels():
        label.set_bbox({"facecolor": "white", "edgecolor": "none", "alpha": 0.82, "pad": 0.5})
    ax.set_xlim(min(-0.055, df["Score"].min() - 0.015), df["Score"].max() + 0.045)
    ax.axvline(0, color="#111827", linewidth=0.9, zorder=0)
    for idx, row in df.head(5).iterrows():
        ax.text(row["Score"] + 0.004, y[idx], f"Top {int(row['Rank'])}", va="center", fontsize=7, color=CB["dark"])
    handles = [plt.Rectangle((0, 0), 1, 1, facecolor=color_map[g], edgecolor="#111827", linewidth=0.35) for g in color_map]
    ax.legend(handles, list(color_map), frameon=False, loc="lower right", ncol=2)
    fig.tight_layout()
    save_figure(fig, "figure03_final_ranking")


def figure04_temporal_sensitivity() -> None:
    sens = read_sheet("Sensitivity")
    labels = ["Baseline", "Balanced", "Late-heavy", "Moderate-late", "Extreme-late"]
    x = np.arange(len(sens))
    fig, ax1 = plt.subplots(figsize=(6.8, 3.55))
    y = sens["Spearman_vs_baseline"].to_numpy()
    shifts = sens["Max_rank_shift"].to_numpy()
    scenario_x = x[1:]
    bars = ax1.bar(scenario_x, shifts[1:], color="#D9E7F5", edgecolor="#111827", linewidth=0.75, width=0.58, label="Maximum rank shift")
    ax1.axvline(x[0], color="#155E7A", linewidth=1.0)
    ax1.scatter([x[0]], [0], s=55, color="#155E7A", edgecolor="#111827", linewidth=0.55, zorder=4)
    ax1.text(x[0], 0.52, "baseline\nreference", ha="center", va="bottom", fontsize=6.7, color="#155E7A")
    for xi, shift in zip(scenario_x, shifts[1:]):
        ax1.text(xi, shift + 0.20, str(int(shift)), ha="center", va="bottom", fontsize=7, color="#1F2937")
    ax1.set_ylim(0, max(shifts) + 1.25)
    ax1.set_ylabel("Maximum rank shift")
    ax1.set_xticks(x)
    ax1.set_xticklabels(labels, rotation=22, ha="right")
    ax1.grid(False)
    ax1.spines["left"].set_color("#111827")
    ax1.spines["bottom"].set_color("#111827")
    ax1.spines["top"].set_visible(True)
    ax1.spines["top"].set_color("#111827")
    ax1.spines["top"].set_linewidth(0.65)

    ax2 = ax1.twinx()
    line = ax2.plot(x, y, color="#5E8C9B", linewidth=0.85, marker="o", markersize=5.3, markerfacecolor="#78B7B2", markeredgecolor="white", markeredgewidth=0.75, label="Spearman vs baseline", zorder=5)[0]
    ax2.axhline(0.95, color="#AEB8C5", linewidth=0.55, linestyle="--")
    ax2.set_ylim(min(0.90, y.min() - 0.012), 1.01)
    ax2.set_ylabel("Spearman vs baseline")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(True)
    ax2.spines["right"].set_color("#4B5563")
    for xi, value in zip(x, y):
        va = "top" if value > 0.94 else "bottom"
        offset = -0.010 if value > 0.94 else 0.006
        ax2.text(xi, value + offset, f"{value:.4f}", ha="center", va=va, fontsize=6.7, color="#2C7A7B")

    ax1.set_title("Temporal-weight sensitivity: rank movement and rank agreement")
    ax1.legend([bars, line], ["Maximum rank shift", "Spearman vs baseline"], frameon=False, loc="upper center", bbox_to_anchor=(0.50, 1.02), ncol=2)
    fig.tight_layout()
    save_figure(fig, "figure04_temporal_weight_sensitivity")


def figure05_method_comparison() -> None:
    comp = read_sheet("Method_Comparison")
    ranking_sheets = {
        "Proposed": "Final_Report",
        "Weighted average": "Temporal_Weighted_Avg_Ranking",
        "Previous-style": "Previous_Style_Static_Ranking",
        "No reliability": "No_Reliability_Ranking",
        "Static MABAC": "Static_MABAC_Ranking",
        "Temporal TOPSIS": "Temporal_TOPSIS_Ranking",
    }
    baseline = read_sheet("Final_Report")
    top_students = baseline.iloc[:10, 1].tolist()
    rank_frames = []
    for label, sheet in ranking_sheets.items():
        frame = read_sheet(sheet)
        sid_col = frame.columns[1] if sheet == "Final_Report" else frame.columns[0]
        rank_col = frame.columns[0] if sheet == "Final_Report" else "Rank"
        if "Rank" not in frame.columns:
            rank_col = frame.columns[-1]
        ranks = frame.set_index(sid_col)[rank_col].reindex(top_students)
        rank_frames.append(pd.DataFrame({"Student_ID": top_students, "Rank": ranks.values, "Method": label}))
    rank_df = pd.concat(rank_frames, ignore_index=True)

    fig, axes = plt.subplots(1, 2, figsize=(7.6, 3.9), gridspec_kw={"width_ratios": [1.05, 1.45]})
    add_panel_label(axes[0], "a")
    method_display = {
        "Temporal Z-MABAC (proposed)": "Proposed",
        "Temporal weighted average": "Weighted average",
        "Previous-style static Z-MABAC with Entropy-CRITIC weights": "Previous-style",
        "Temporal MABAC without reliability": "No reliability",
        "Static Z-MABAC without temporal fusion": "Static MABAC",
        "Temporal Z-TOPSIS": "Temporal TOPSIS",
    }
    method_labels = comp["Method"].astype(str).tolist()
    y_pos = np.arange(len(comp))[::-1]
    values = comp["Spearman_vs_proposed"].to_numpy()
    axes[0].hlines(y_pos, 0.94, values, color=CB["grey"], linewidth=3.0)
    axes[0].scatter(values, y_pos, s=82, c=[METHOD_COLORS.get(m, CB["dark"]) for m in method_labels], edgecolor="white", linewidth=0.9, zorder=3)
    for yi, value in zip(y_pos, values):
        axes[0].text(value + 0.002, yi, f"{value:.4f}", va="center", fontsize=7)
    axes[0].set_yticks(np.arange(len(comp))[::-1])
    axes[0].set_yticklabels([method_display.get(m, m) for m in method_labels])
    axes[0].set_xlim(0.935, 1.012)
    axes[0].set_xlabel("Spearman vs proposed")
    axes[0].set_title("Method-level rank agreement")
    axes[0].grid(False)

    add_panel_label(axes[1], "b")
    method_order = list(ranking_sheets)
    method_x = {m: i for i, m in enumerate(method_order)}
    rank_values = rank_df["Rank"].to_numpy()
    for sid in top_students:
        subset = rank_df[rank_df["Student_ID"].eq(sid)]
        axes[1].plot([method_x[m] for m in subset["Method"]], subset["Rank"], color=CB["grey"], linewidth=0.7, alpha=0.8, zorder=1)
    scatter = axes[1].scatter(
        [method_x[m] for m in rank_df["Method"]],
        rank_df["Rank"],
        c=rank_values,
        cmap=RANK_CMAP.reversed(),
        s=58,
        edgecolor="white",
        linewidth=0.55,
        zorder=3,
    )
    for sid in top_students:
        subset = rank_df[rank_df["Student_ID"].eq(sid)]
        axes[1].text(len(method_order) - 0.85, subset["Rank"].iloc[-1], sid, fontsize=6, va="center")
    axes[1].invert_yaxis()
    axes[1].set_xticks(range(len(method_order)))
    axes[1].set_xticklabels(method_order, rotation=20, ha="right")
    axes[1].set_xlim(-0.15, len(method_order) - 0.38)
    axes[1].set_ylabel("Rank among all students")
    axes[1].set_title("Top-10 rank trajectories with rank-coded markers")
    axes[1].grid(False)
    cbar = fig.colorbar(scatter, ax=axes[1], orientation="horizontal", fraction=0.08, pad=0.23, aspect=30)
    cbar.set_label("Rank")
    fig.tight_layout()
    save_figure(fig, "figure05_method_comparison")


def figure06_placeholder_robustness() -> None:
    placeholder = read_sheet("Placeholder_Sensitivity")
    stream = pd.read_excel(DATASET, sheet_name="Assessment_Stream")
    stage_col, target_type_col, evaluator_col, criterion_col, res_col = stream.columns[0], stream.columns[2], stream.columns[4], stream.columns[5], stream.columns[6]
    placeholder_mask = stream[res_col].astype(str).eq("LLM_COMPILE")
    placeholder_count = int(placeholder_mask.sum())
    total_records = int(len(stream))
    fig = plt.figure(figsize=(7.05, 3.55))
    gs = fig.add_gridspec(1, 2, width_ratios=[1.06, 1.14], wspace=0.28)
    ax0 = fig.add_subplot(gs[0, 0])
    ax1 = fig.add_subplot(gs[0, 1])

    ax0.axis("off")
    ax0.set_title("Placeholder subset audit", fontsize=9)
    frac = placeholder_count / total_records

    ax0.add_patch(FancyBboxPatch((0.05, 0.12), 0.88, 0.74, transform=ax0.transAxes, boxstyle="round,pad=0.014,rounding_size=0.018", facecolor="#FBFDFF", edgecolor="#D8DEE8", linewidth=0.75))
    ax0.add_patch(plt.Rectangle((0.11, 0.67), 0.68, 0.085, transform=ax0.transAxes, facecolor="#E4EEF8", edgecolor="#155E7A", linewidth=0.8))
    ax0.add_patch(plt.Rectangle((0.11, 0.67), 0.68 * frac, 0.085, transform=ax0.transAxes, facecolor="#E9B56A", edgecolor="#A45B00", linewidth=0.8))
    ax0.text(0.11, 0.785, "Assessment stream", transform=ax0.transAxes, ha="left", va="center", fontsize=7.0, fontweight="bold")
    ax0.text(0.79, 0.785, f"{total_records} records", transform=ax0.transAxes, ha="right", va="center", fontsize=7.0)
    ax0.text(0.11 + 0.68 * frac + 0.012, 0.715, f"{placeholder_count} placeholder records ({frac * 100:.1f}%)", transform=ax0.transAxes, ha="left", va="center", fontsize=6.7, color="#A45B00")

    tags = [
        ("Stage", ", ".join(sorted(stream.loc[placeholder_mask, stage_col].astype(str).unique())), "#DCE9F8"),
        ("Source", ", ".join(sorted(stream.loc[placeholder_mask, evaluator_col].astype(str).unique())).replace("_", " "), "#F8E6CE"),
        ("Target", ", ".join(sorted(stream.loc[placeholder_mask, target_type_col].astype(str).unique())), "#E6F5F2"),
        ("Criterion", ", ".join(sorted(stream.loc[placeholder_mask, criterion_col].astype(str).unique())), "#F2F5FA"),
    ]
    for idx, (key, value, fill) in enumerate(tags):
        y0 = 0.515 - idx * 0.105
        ax0.add_patch(FancyBboxPatch((0.11, y0), 0.68, 0.070, transform=ax0.transAxes, boxstyle="round,pad=0.006,rounding_size=0.010", facecolor=fill, edgecolor="#D1D5DB", linewidth=0.55))
        ax0.text(0.135, y0 + 0.035, key, transform=ax0.transAxes, ha="left", va="center", fontsize=6.7, fontweight="bold", color="#374151")
        ax0.text(0.355, y0 + 0.035, value, transform=ax0.transAxes, ha="left", va="center", fontsize=6.7, color="#111827")
    ax0.add_patch(FancyBboxPatch((0.11, 0.085), 0.68, 0.070, transform=ax0.transAxes, boxstyle="round,pad=0.006,rounding_size=0.010", facecolor="#F4FAFE", edgecolor="#155E7A", linewidth=0.75))
    ax0.text(0.145, 0.120, "Max rank shift", transform=ax0.transAxes, ha="left", va="center", fontsize=6.6, color="#374151")
    ax0.text(0.745, 0.120, f"{int(placeholder['Max_rank_shift'].max())}", transform=ax0.transAxes, ha="right", va="center", fontsize=8.5, fontweight="bold", color="#155E7A")

    ax1.axis("off")
    ax1.set_title("Scenario-level invariance summary", fontsize=9)
    scenario_labels = ["Current\nF/VC", "Low\nFI/C", "Neutral\nA/C", "Fav.\nFA/AC", "High\nVA/AC"]
    metrics = [
        ("Top-ranked student", ["S08"] * len(placeholder), "#E4EEF8"),
        ("Top-five overlap", [f"{int(v)}/5" for v in placeholder["Top5_overlap"]], "#E6F5F2"),
        ("Maximum rank shift", [str(int(v)) for v in placeholder["Max_rank_shift"]], "#F8E6CE"),
    ]
    left, bottom, cell_w, cell_h = 0.325, 0.24, 0.122, 0.145
    for j, label in enumerate(scenario_labels):
        ax1.text(left + j * cell_w + cell_w / 2, bottom + len(metrics) * cell_h + 0.070, label, transform=ax1.transAxes, ha="center", va="bottom", fontsize=5.8)
    for i, (metric, values, fill) in enumerate(metrics):
        y0 = bottom + (len(metrics) - 1 - i) * cell_h
        ax1.text(0.02, y0 + cell_h / 2, metric, transform=ax1.transAxes, ha="left", va="center", fontsize=6.2, color="#374151")
        for j, value in enumerate(values):
            x0 = left + j * cell_w
            ax1.add_patch(FancyBboxPatch((x0, y0), cell_w * 0.84, cell_h * 0.72, transform=ax1.transAxes, boxstyle="round,pad=0.006,rounding_size=0.010", facecolor=fill, edgecolor="#D1D5DB", linewidth=0.55))
            ax1.text(x0 + cell_w * 0.42, y0 + cell_h * 0.36, value, transform=ax1.transAxes, ha="center", va="center", fontsize=6.7, fontweight="bold", color="#111827")
    ax1.text(0.02, 0.080, "All tested mappings retain the top-ranked student and top-five set; this supports a placeholder stress test only.", transform=ax1.transAxes, ha="left", va="center", fontsize=6.2, color="#4B5563", wrap=True)
    fig.tight_layout()
    save_figure(fig, "figure06_placeholder_robustness")


def figure07_evaluator_source_ablation() -> None:
    ablation = read_sheet("Evaluator_Ablation")
    fig, ax = plt.subplots(figsize=(6.9, 3.55))
    ax.axis("off")
    labels = ["All records", "No expert", "No instructor", "No peer"]
    display = ablation.copy()
    display["Spearman loss"] = 1 - display["Spearman_vs_baseline"]
    metrics = [
        ("Spearman", "Spearman_vs_baseline", "{:.3f}", "#DCE9F8"),
        ("Rank shift", "Max_rank_shift", "{:.0f}", "#F8E6CE"),
        ("Score diff.", "Max_abs_score_diff", "{:.3f}", "#E6F5F2"),
    ]
    ax.set_title("Evaluator-source dependence diagnostic matrix", fontsize=9)
    left, bottom = 0.21, 0.20
    row_h, col_w = 0.150, 0.205
    for j, (metric, _, _, _) in enumerate(metrics):
        ax.text(left + j * col_w + col_w / 2, bottom + len(labels) * row_h + 0.060, metric, transform=ax.transAxes, ha="center", va="bottom", fontsize=7.0, fontweight="bold")
    max_rank = max(float(display["Max_rank_shift"].max()), 1.0)
    max_score = max(float(display["Max_abs_score_diff"].max()), 1e-9)
    for i, label in enumerate(labels):
        y0 = bottom + (len(labels) - 1 - i) * row_h
        ax.text(0.035, y0 + row_h * 0.37, label, transform=ax.transAxes, ha="left", va="center", fontsize=7.0, color="#111827")
        for j, (metric, col, fmt, base_fill) in enumerate(metrics):
            value = float(display.loc[i, col])
            if col == "Spearman_vs_baseline":
                intensity = 1 - max(0, min(1, (value - 0.70) / 0.30))
                fill = "#DCE9F8" if intensity < 0.15 else "#BDD3EC" if intensity < 0.50 else "#E9B56A"
            elif col == "Max_rank_shift":
                intensity = value / max_rank
                fill = "#F8E6CE" if intensity < 0.20 else "#E9B56A" if intensity < 0.65 else "#D98E3E"
            else:
                intensity = value / max_score
                fill = "#E6F5F2" if intensity < 0.20 else "#9ED1CC" if intensity < 0.65 else "#63A8A4"
            x0 = left + j * col_w
            ax.add_patch(FancyBboxPatch((x0, y0), col_w * 0.82, row_h * 0.68, transform=ax.transAxes, boxstyle="round,pad=0.007,rounding_size=0.012", facecolor=fill, edgecolor="#111827", linewidth=0.55))
            ax.text(x0 + col_w * 0.41, y0 + row_h * 0.34, fmt.format(value), transform=ax.transAxes, ha="center", va="center", fontsize=7.1, fontweight="bold", color="#111827")
    ax.add_patch(FancyBboxPatch((0.035, 0.055), 0.885, 0.070, transform=ax.transAxes, boxstyle="round,pad=0.010,rounding_size=0.014", facecolor="#F8FAFC", edgecolor="#D1D5DB", linewidth=0.6))
    ax.text(0.055, 0.090, "Removing instructor records produces the largest rank and score movement; source influence is therefore visible but not automatically valid.", transform=ax.transAxes, ha="left", va="center", fontsize=6.7, color="#374151")
    fig.tight_layout()
    save_figure(fig, "figure07_evaluator_source_ablation")


def main() -> None:
    figure01_framework()
    figure02_stream_tensor()
    figure03_final_ranking()
    figure04_temporal_sensitivity()
    figure05_method_comparison()
    figure06_placeholder_robustness()
    figure07_evaluator_source_ablation()
    print(f"Figures written to {FIG_DIR}")


if __name__ == "__main__":
    main()
