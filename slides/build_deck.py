"""
Build the "Hidden Hungry" PPTX slide deck.

Generates publication-quality chart PNGs, then assembles them into a
PowerPoint presentation targeting the MHRC leadership audience.

Usage:
    python slides/build_deck.py
"""

from __future__ import annotations

import os
import pathlib

import matplotlib
matplotlib.use("Agg")

import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np
import pandas as pd
import seaborn as sns
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt, Emu

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
ROOT = pathlib.Path(__file__).resolve().parent.parent
DATA_PATH = ROOT / "data" / "raw" / "Case_dataset.csv"
ASSETS = pathlib.Path(__file__).resolve().parent / "assets"
OUTPUT = pathlib.Path(__file__).resolve().parent / "Team_XX_IvyCompetition.pptx"

# ---------------------------------------------------------------------------
# Design tokens
# ---------------------------------------------------------------------------
BLUE = "#4a90d9"
RED = "#d94a4a"
AMBER = "#e8a838"
DARK_GRAY = "#2d2d2d"
LIGHT_GRAY = "#f5f5f5"
MID_GRAY = "#888888"
WHITE = "#ffffff"

BLUE_RGB = RGBColor(0x4A, 0x90, 0xD9)
RED_RGB = RGBColor(0xD9, 0x4A, 0x4A)
AMBER_RGB = RGBColor(0xE8, 0xA8, 0x38)
DARK_GRAY_RGB = RGBColor(0x2D, 0x2D, 0x2D)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)

DPI = 300
CHART_W, CHART_H = 10, 5.5

sns.set_theme(style="whitegrid", palette="muted", font_scale=1.1)


# ===================================================================
# DATA
# ===================================================================

def load_and_clean() -> pd.DataFrame:
    df = pd.read_csv(DATA_PATH)

    sentinel_values = [-996, -997, -998]
    for col in df.select_dtypes(include="number").columns:
        df[col] = df[col].replace(sentinel_values, np.nan)

    if df["snap_any"].dtype == object:
        df["snap_any"] = df["snap_any"].map({"True": 1, "False": 0}).astype(int)
    elif df["snap_any"].dtype == bool:
        df["snap_any"] = df["snap_any"].astype(int)

    df["has_children"] = (df["num_children"] > 0).astype(int)
    df["has_elderly"] = (df["num_elderly"] > 0).astype(int)
    df["insecure_label"] = df["food_insecure_flag_adult"].map(
        {0: "Food Secure", 1: "Food Insecure"}
    )

    insecure = df[df["food_insecure_flag_adult"] == 1]
    df["assist_status"] = "Secure"
    df.loc[
        (df["food_insecure_flag_adult"] == 1)
        & ((df["snap_any"] == 1) | (df["foodpantry"] == 1)),
        "assist_status",
    ] = "Assisted Insecure"
    df.loc[
        (df["food_insecure_flag_adult"] == 1)
        & (df["snap_any"] == 0)
        & (df["foodpantry"] == 0),
        "assist_status",
    ] = "Hidden Hungry"

    return df


# ===================================================================
# CHART GENERATORS
# ===================================================================

def _save(fig: plt.Figure, name: str) -> pathlib.Path:
    path = ASSETS / f"{name}.png"
    fig.savefig(path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path


def make_chart_hook(df: pd.DataFrame) -> pathlib.Path:
    """Slide 2: Food Secure vs Food Insecure bar chart."""
    counts = df["food_insecure_flag_adult"].value_counts().sort_index()
    total = len(df)
    labels = ["Food Secure", "Food Insecure"]
    values = [counts.get(0, 0), counts.get(1, 0)]
    pcts = [v / total * 100 for v in values]

    fig, ax = plt.subplots(figsize=(CHART_W, CHART_H))
    bars = ax.bar(labels, pcts, color=[BLUE, RED], width=0.55, edgecolor="white")
    for bar, pct in zip(bars, pcts):
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height() + 1.2,
            f"{pct:.0f}%",
            ha="center", va="bottom", fontsize=28, fontweight="bold",
            color=DARK_GRAY,
        )
    ax.set_ylabel("% of Households", fontsize=16)
    ax.set_ylim(0, 100)
    ax.tick_params(axis="x", labelsize=18)
    ax.tick_params(axis="y", labelsize=14)
    ax.set_title("")
    sns.despine(left=True, bottom=True)
    return _save(fig, "hook_bar")


def make_chart_poverty(df: pd.DataFrame) -> pathlib.Path:
    """Slide 3: Insecurity rate by poverty band (horizontal bar)."""
    band_order = [
        "<=1.0 (at/below poverty)",
        "1.0-1.3 (near poverty)",
        "1.3-2.0 (low income)",
        "2.0-4.0 (moderate)",
        ">4.0 (higher)",
    ]
    rates = (
        df.groupby("poverty_band")["food_insecure_flag_adult"]
        .mean()
        .reindex([b for b in band_order if b in df["poverty_band"].values])
        * 100
    )

    fig, ax = plt.subplots(figsize=(CHART_W, CHART_H))
    colors = [RED if r > 30 else AMBER if r > 15 else BLUE for r in rates]
    bars = ax.barh(rates.index, rates.values, color=colors, height=0.6, edgecolor="white")
    for bar, val in zip(bars, rates.values):
        ax.text(
            bar.get_width() + 1, bar.get_y() + bar.get_height() / 2,
            f"{val:.0f}%", va="center", fontsize=14, fontweight="bold", color=DARK_GRAY,
        )
    ax.set_xlabel("Food Insecurity Rate (%)", fontsize=14)
    ax.set_xlim(0, max(rates.values) + 10)
    ax.invert_yaxis()
    ax.tick_params(axis="y", labelsize=13)
    sns.despine(left=True, bottom=True)
    return _save(fig, "poverty_bar")


def make_chart_donut(df: pd.DataFrame) -> pathlib.Path:
    """Slide 4: Among food-insecure HHs — assistance breakdown donut."""
    insecure = df[df["food_insecure_flag_adult"] == 1]
    n_hidden = ((insecure["snap_any"] == 0) & (insecure["foodpantry"] == 0)).sum()
    n_assisted = len(insecure) - n_hidden

    sizes = [n_hidden, n_assisted]
    labels = ["No Assistance", "Receiving Assistance"]
    colors = [RED, AMBER]
    pct_hidden = n_hidden / len(insecure) * 100

    fig, ax = plt.subplots(figsize=(7, 7))
    wedges, texts, autotexts = ax.pie(
        sizes,
        labels=labels,
        colors=colors,
        autopct="%1.0f%%",
        startangle=90,
        pctdistance=0.75,
        wedgeprops=dict(width=0.4, edgecolor="white"),
        textprops=dict(fontsize=16),
    )
    for t in autotexts:
        t.set_fontsize(20)
        t.set_fontweight("bold")
        t.set_color("white")
    ax.text(0, 0, f"{pct_hidden:.0f}%\nHidden", ha="center", va="center",
            fontsize=32, fontweight="bold", color=RED)
    return _save(fig, "donut_assist")


def make_chart_stacked(df: pd.DataFrame) -> pathlib.Path:
    """Slide 5: Stacked bar — secure vs insecure by assistance status."""
    ct = pd.crosstab(df["insecure_label"], df["assist_status"])
    order_cols = ["Secure", "Assisted Insecure", "Hidden Hungry"]
    ct = ct.reindex(columns=[c for c in order_cols if c in ct.columns])
    ct_pct = ct.div(ct.sum(axis=1), axis=0) * 100

    fig, ax = plt.subplots(figsize=(CHART_W, CHART_H))
    color_map = {"Secure": BLUE, "Assisted Insecure": AMBER, "Hidden Hungry": RED}
    ct_pct.plot.barh(
        stacked=True, ax=ax,
        color=[color_map.get(c, MID_GRAY) for c in ct_pct.columns],
        edgecolor="white",
    )
    ax.set_xlabel("% of Group", fontsize=14)
    ax.set_xlim(0, 100)
    ax.legend(fontsize=12, loc="lower right")
    ax.tick_params(axis="y", labelsize=14)
    sns.despine(left=True, bottom=True)
    return _save(fig, "stacked_assist")


def make_chart_comparison(df: pd.DataFrame) -> pathlib.Path:
    """Slide 6: Three-column comparison table rendered as a figure."""
    hidden = df[df["assist_status"] == "Hidden Hungry"]
    assisted = df[df["assist_status"] == "Assisted Insecure"]

    metrics = [
        ("% Employed Adult", "any_employed_adult"),
        ("% With Children", "has_children"),
        ("Mean Poverty Ratio", "poverty_ratio"),
        ("% With Vehicle", "anyvehicle"),
        ("Mean HH Size", "household_size"),
        ("% With Elderly", "has_elderly"),
    ]

    rows = []
    for label, col in metrics:
        is_pct = label.startswith("%")
        h_val = hidden[col].mean()
        a_val = assisted[col].mean()
        all_val = df[col].mean()
        if is_pct:
            rows.append([label, f"{h_val*100:.0f}%", f"{a_val*100:.0f}%", f"{all_val*100:.0f}%"])
        else:
            rows.append([label, f"{h_val:.2f}", f"{a_val:.2f}", f"{all_val:.2f}"])

    fig, ax = plt.subplots(figsize=(CHART_W, 4.5))
    ax.axis("off")

    col_labels = ["Metric", "Hidden Hungry", "Assisted Insecure", "All Households"]
    table = ax.table(
        cellText=rows,
        colLabels=col_labels,
        cellLoc="center",
        loc="center",
    )
    table.auto_set_font_size(False)
    table.set_fontsize(14)
    table.scale(1, 2.0)

    for (r, c), cell in table.get_celld().items():
        cell.set_edgecolor("#cccccc")
        if r == 0:
            cell.set_facecolor(DARK_GRAY)
            cell.set_text_props(color="white", fontweight="bold")
        elif c == 1:
            cell.set_facecolor("#fde8e8")
        elif c == 2:
            cell.set_facecolor("#fef6e8")
        else:
            cell.set_facecolor(LIGHT_GRAY)

    return _save(fig, "comparison_table")


def make_chart_employment(df: pd.DataFrame) -> pathlib.Path:
    """Slide 7: Three-panel employment analysis."""
    fig, axes = plt.subplots(1, 3, figsize=(CHART_W + 4, CHART_H))

    # Panel 1: Insecurity rate by employment
    emp_rate = df.groupby("any_employed_adult")["food_insecure_flag_adult"].mean() * 100
    labels_1 = ["No Employed\nAdult", "Employed\nAdult"]
    axes[0].bar(labels_1, [emp_rate.get(0, 0), emp_rate.get(1, 0)],
                color=[MID_GRAY, BLUE], edgecolor="white")
    for i, v in enumerate([emp_rate.get(0, 0), emp_rate.get(1, 0)]):
        axes[0].text(i, v + 1, f"{v:.0f}%", ha="center", fontsize=14, fontweight="bold")
    axes[0].set_ylabel("Food Insecurity Rate (%)", fontsize=12)
    axes[0].set_title("Insecurity by Employment", fontsize=13, fontweight="bold")
    axes[0].set_ylim(0, 55)

    # Panel 2: Employment among insecure groups
    hidden = df[df["assist_status"] == "Hidden Hungry"]
    assisted = df[df["assist_status"] == "Assisted Insecure"]
    emp_hidden = hidden["any_employed_adult"].mean() * 100
    emp_assisted = assisted["any_employed_adult"].mean() * 100
    axes[1].bar(["Hidden\nHungry", "Assisted\nInsecure"],
                [emp_hidden, emp_assisted],
                color=[RED, AMBER], edgecolor="white")
    for i, v in enumerate([emp_hidden, emp_assisted]):
        axes[1].text(i, v + 1, f"{v:.0f}%", ha="center", fontsize=14, fontweight="bold")
    axes[1].set_ylabel("% with Employed Adult", fontsize=12)
    axes[1].set_title("Employment by Group", fontsize=13, fontweight="bold")
    axes[1].set_ylim(0, 100)

    # Panel 3: SNAP participation among employed insecure
    insecure = df[df["food_insecure_flag_adult"] == 1]
    ct = pd.crosstab(insecure["any_employed_adult"], insecure["snap_any"], normalize="index") * 100
    labels_3 = ["Unemployed\nInsecure", "Employed\nInsecure"]
    snap_pct = [ct.loc[0, 1] if 1 in ct.columns else 0, ct.loc[1, 1] if 1 in ct.columns else 0]
    no_snap_pct = [100 - s for s in snap_pct]
    axes[2].bar(labels_3, snap_pct, label="SNAP", color=AMBER, edgecolor="white")
    axes[2].bar(labels_3, no_snap_pct, bottom=snap_pct, label="No SNAP", color=MID_GRAY, edgecolor="white")
    for i, v in enumerate(snap_pct):
        axes[2].text(i, v / 2, f"{v:.0f}%", ha="center", va="center",
                     fontsize=13, fontweight="bold", color="white")
    axes[2].set_ylabel("% of Group", fontsize=12)
    axes[2].set_title("SNAP × Employment", fontsize=13, fontweight="bold")
    axes[2].legend(fontsize=11)
    axes[2].set_ylim(0, 100)

    for ax in axes:
        sns.despine(ax=ax, left=True, bottom=True)

    fig.tight_layout(pad=2)
    return _save(fig, "employment_panels")


def make_chart_heatmap(df: pd.DataFrame) -> pathlib.Path:
    """Slide 8: Heatmap — insecurity rate by children × employment × vehicle."""
    df2 = df.copy()
    df2["emp_label"] = df2["any_employed_adult"].map({0: "Unemployed", 1: "Employed"})
    df2["veh_label"] = df2["anyvehicle"].map({0: "No Vehicle", 1: "Vehicle"})
    df2["child_label"] = df2["has_children"].map({0: "No Children", 1: "Children"})

    compound = (
        df2.groupby(["child_label", "emp_label", "veh_label"])
        .agg(
            insecurity_rate=("food_insecure_flag_adult", "mean"),
            n=("food_insecure_flag_adult", "size"),
        )
        .reset_index()
    )
    compound["insecurity_rate"] *= 100
    compound["row_label"] = compound["child_label"] + " + " + compound["emp_label"]

    pivot = compound.pivot_table(
        index="row_label", columns="veh_label",
        values="insecurity_rate", aggfunc="first",
    )
    row_order = [
        "Children + Unemployed",
        "Children + Employed",
        "No Children + Unemployed",
        "No Children + Employed",
    ]
    pivot = pivot.reindex([r for r in row_order if r in pivot.index])

    fig, ax = plt.subplots(figsize=(8, 5))
    sns.heatmap(
        pivot, annot=True, fmt=".0f", cmap="YlOrRd",
        linewidths=2, linecolor="white",
        annot_kws={"size": 18, "weight": "bold"},
        cbar_kws={"label": "Food Insecurity Rate (%)", "shrink": 0.8},
        ax=ax,
    )
    ax.set_xlabel("", fontsize=14)
    ax.set_ylabel("", fontsize=14)
    ax.tick_params(axis="both", labelsize=13)
    fig.tight_layout()
    return _save(fig, "heatmap_compound")


def make_chart_snap_by_band(df: pd.DataFrame) -> pathlib.Path:
    """Slide 8: SNAP & pantry participation by poverty band (food-insecure HHs only)."""
    pov_order = [
        "<=1.0 (at/below poverty)",
        "1.0-1.3 (near poverty)",
        "1.3-2.0 (low income)",
        "2.0-4.0 (moderate)",
        ">4.0 (higher)",
    ]
    insecure = df[df["food_insecure_flag_adult"] == 1]
    band_rates = (
        insecure.groupby("poverty_band")
        .agg(snap_pct=("snap_any", "mean"), pantry_pct=("foodpantry", "mean"))
        .mul(100)
        .reindex([b for b in pov_order if b in insecure["poverty_band"].values])
    )

    fig, ax = plt.subplots(figsize=(CHART_W, CHART_H))
    x = np.arange(len(band_rates))
    w = 0.35
    b1 = ax.bar(x - w / 2, band_rates["snap_pct"], w, label="SNAP %",
                color=AMBER, edgecolor="white")
    b2 = ax.bar(x + w / 2, band_rates["pantry_pct"], w, label="Food Pantry %",
                color=BLUE, edgecolor="white")
    for bar in list(b1) + list(b2):
        h = bar.get_height()
        if h > 1:
            ax.text(bar.get_x() + bar.get_width() / 2, h + 1.2,
                    f"{h:.0f}%", ha="center", va="bottom", fontsize=12,
                    fontweight="bold", color=DARK_GRAY)
    ax.set_xticks(x)
    ax.set_xticklabels(band_rates.index, rotation=25, ha="right", fontsize=12)
    ax.set_ylabel("% Participating (food-insecure HHs)", fontsize=13)
    ax.set_ylim(0, 100)
    ax.legend(fontsize=13)
    sns.despine(left=True, bottom=True)
    fig.tight_layout()
    return _save(fig, "snap_by_band")


def make_chart_region_hidden(df: pd.DataFrame) -> pathlib.Path:
    """Slide 9: Region distribution by poverty band (Hidden Hungry only)."""
    pov_order = [
        "<=1.0 (at/below poverty)",
        "1.0-1.3 (near poverty)",
        "1.3-2.0 (low income)",
        "2.0-4.0 (moderate)",
        ">4.0 (higher)",
    ]
    hidden = df[df["assist_status"] == "Hidden Hungry"]
    ct = pd.crosstab(hidden["poverty_band"], hidden["region"])
    ct = ct.reindex([b for b in pov_order if b in ct.index]).fillna(0)
    ct.columns = [f"Region {c}" for c in ct.columns]

    region_colors = ["#4a90d9", "#7ab3e0", "#d94a4a", "#e8a838"]

    fig, ax = plt.subplots(figsize=(CHART_W, CHART_H))
    ct.plot.bar(stacked=True, ax=ax,
                color=region_colors[: len(ct.columns)],
                edgecolor="white", width=0.6)
    ax.set_xticklabels(ct.index, rotation=25, ha="right", fontsize=12)
    ax.set_xlabel("")
    ax.set_ylabel("Number of Hidden Hungry Households", fontsize=13)
    ax.legend(title="Census Region", fontsize=11, title_fontsize=12,
              bbox_to_anchor=(1.01, 1), loc="upper left")
    sns.despine(left=True, bottom=True)
    fig.tight_layout()
    return _save(fig, "region_hidden")


def make_chart_correlation(df: pd.DataFrame) -> pathlib.Path:
    """Appendix: Ranked correlation bar chart."""
    numeric_cols = [
        "poverty_ratio", "household_size", "snap_any", "foodpantry",
        "any_employed_adult", "head_age", "anyvehicle",
        "dist_sm", "dist_walmart", "nearsnap_dist",
        "fah_event_count", "fafh_event_count", "has_children", "has_elderly",
    ]
    corrs = df[numeric_cols].corrwith(df["food_insecure_flag_adult"]).dropna()
    corrs = corrs.reindex(corrs.abs().sort_values(ascending=True).index)

    fig, ax = plt.subplots(figsize=(CHART_W, CHART_H + 1))
    colors = [RED if v > 0 else BLUE for v in corrs.values]
    ax.barh(corrs.index, corrs.values, color=colors, edgecolor="white")
    ax.axvline(0, color=DARK_GRAY, linewidth=0.8)
    ax.set_xlabel("Pearson Correlation with Food Insecurity", fontsize=13)
    ax.tick_params(axis="y", labelsize=12)
    sns.despine(left=True, bottom=True)
    fig.tight_layout()
    return _save(fig, "correlation_bar")


# ===================================================================
# PPTX ASSEMBLY
# ===================================================================

SLIDE_WIDTH = Inches(13.333)
SLIDE_HEIGHT = Inches(7.5)


def _add_slide(prs: Presentation, layout_idx: int = 6) -> object:
    """Add a blank slide (layout 6 is usually 'Blank')."""
    layout = prs.slide_layouts[layout_idx]
    return prs.slides.add_slide(layout)


def _add_text_box(slide, left, top, width, height, text, font_size=20,
                  bold=False, color=DARK_GRAY_RGB, alignment=PP_ALIGN.LEFT,
                  font_name="Calibri"):
    from pptx.util import Pt, Inches
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color
    p.font.name = font_name
    p.alignment = alignment
    return txBox


def _add_image(slide, img_path, left, top, width=None, height=None):
    kwargs = {"image_file": str(img_path), "left": left, "top": top}
    if width:
        kwargs["width"] = width
    if height:
        kwargs["height"] = height
    return slide.shapes.add_picture(**kwargs)


def _set_slide_bg(slide, color_hex: str):
    from pptx.oxml.ns import qn
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor.from_string(color_hex.lstrip("#"))


def build_pptx(df: pd.DataFrame, charts: dict[str, pathlib.Path]) -> None:
    prs = Presentation()
    prs.slide_width = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    M = Inches(0.6)  # margin

    # ---- Slide 1: Title ----
    s1 = _add_slide(prs)
    _set_slide_bg(s1, DARK_GRAY)
    _add_text_box(
        s1, M, Inches(1.8), Inches(12), Inches(1.5),
        "The Hidden Hungry",
        font_size=48, bold=True, color=WHITE_RGB, alignment=PP_ALIGN.CENTER,
    )
    _add_text_box(
        s1, M, Inches(3.3), Inches(12), Inches(1),
        "Finding the Families the Safety Net Misses",
        font_size=28, bold=False, color=AMBER_RGB, alignment=PP_ALIGN.CENTER,
    )
    _add_text_box(
        s1, M, Inches(5.0), Inches(12), Inches(0.8),
        "Ivy Data Visualization & Storytelling Case Competition 2026",
        font_size=18, bold=False, color=WHITE_RGB, alignment=PP_ALIGN.CENTER,
    )
    _add_text_box(
        s1, M, Inches(5.8), Inches(12), Inches(0.6),
        "Team XX",
        font_size=16, bold=False, color=WHITE_RGB, alignment=PP_ALIGN.CENTER,
    )

    # ---- Slide 2: The Hook ----
    s2 = _add_slide(prs)
    _add_text_box(
        s2, M, Inches(0.3), Inches(12), Inches(0.6),
        "1 in 4 Midwest Households Is Food Insecure",
        font_size=36, bold=True, color=DARK_GRAY_RGB, alignment=PP_ALIGN.CENTER,
    )
    _add_image(s2, charts["hook"], Inches(1.8), Inches(1.2), width=Inches(9.5))
    n_total = len(df)
    _add_text_box(
        s2, M, Inches(6.7), Inches(12), Inches(0.5),
        f"Data: USDA FoodAPS survey of {n_total:,} Midwest households",
        font_size=14, bold=False, color=RGBColor(0x88, 0x88, 0x88),
        alignment=PP_ALIGN.CENTER,
    )

    # ---- Slide 3: What Drives Food Insecurity? ----
    s3 = _add_slide(prs)
    _add_text_box(
        s3, M, Inches(0.2), Inches(12), Inches(0.6),
        "Poverty Is the Strongest Predictor — But Not the Only One",
        font_size=30, bold=True, color=DARK_GRAY_RGB, alignment=PP_ALIGN.CENTER,
    )
    _add_image(s3, charts["poverty"], Inches(1.5), Inches(0.9), width=Inches(10))

    # Stat callouts: vehicle access and children
    no_veh_rate = df[df["anyvehicle"] == 0]["food_insecure_flag_adult"].mean() * 100
    veh_rate = df[df["anyvehicle"] == 1]["food_insecure_flag_adult"].mean() * 100
    child_rate = df[df["has_children"] == 1]["food_insecure_flag_adult"].mean() * 100
    nochild_rate = df[df["has_children"] == 0]["food_insecure_flag_adult"].mean() * 100
    child_gap = child_rate - nochild_rate

    _add_text_box(
        s3, Inches(1.5), Inches(5.6), Inches(4.8), Inches(0.5),
        f"🚗  No vehicle → {no_veh_rate:.0f}% insecurity",
        font_size=20, bold=True, color=RED_RGB,
    )
    _add_text_box(
        s3, Inches(1.5), Inches(6.1), Inches(4.8), Inches(0.4),
        f"Nearly double the rate of those with a car ({veh_rate:.0f}%)",
        font_size=14, color=RGBColor(0x88, 0x88, 0x88),
    )

    _add_text_box(
        s3, Inches(7.0), Inches(5.6), Inches(4.8), Inches(0.5),
        f"👨\u200d👩\u200d👧  Children → +{child_gap:.0f}pp insecurity",
        font_size=20, bold=True, color=RED_RGB,
    )
    _add_text_box(
        s3, Inches(7.0), Inches(6.1), Inches(4.8), Inches(0.4),
        f"Families with children: {child_rate:.0f}% vs without: {nochild_rate:.0f}%",
        font_size=14, color=RGBColor(0x88, 0x88, 0x88),
    )

    _add_text_box(
        s3, M, Inches(6.8), Inches(12), Inches(0.4),
        "Food insecurity rate by household poverty band  |  USDA FoodAPS",
        font_size=13, color=RGBColor(0xAA, 0xAA, 0xAA), alignment=PP_ALIGN.CENTER,
    )

    # ---- Slide 4: The Surprise — Who Is Getting Help? ----
    s4 = _add_slide(prs)
    _add_text_box(
        s4, Inches(0.3), Inches(0.2), Inches(6.5), Inches(0.6),
        "Among Food-Insecure Households…",
        font_size=28, bold=True, color=DARK_GRAY_RGB,
    )
    _add_image(s4, charts["donut"], Inches(3.5), Inches(0.9), height=Inches(5.8))

    insecure = df[df["food_insecure_flag_adult"] == 1]
    n_hidden = ((insecure["snap_any"] == 0) & (insecure["foodpantry"] == 0)).sum()
    pct_hidden = n_hidden / len(insecure) * 100

    _add_text_box(
        s4, Inches(0.3), Inches(2.5), Inches(3.2), Inches(1.2),
        f"{pct_hidden:.0f}% Receive\nNo Assistance",
        font_size=36, bold=True, color=RED_RGB, alignment=PP_ALIGN.LEFT,
    )
    _add_text_box(
        s4, Inches(0.3), Inches(4.0), Inches(3.2), Inches(1.0),
        "No SNAP. No food pantry.\nNothing.",
        font_size=20, bold=False, color=DARK_GRAY_RGB, alignment=PP_ALIGN.LEFT,
    )

    # ---- Slide 5: The Stacked View ----
    s5 = _add_slide(prs)
    _add_text_box(
        s5, M, Inches(0.2), Inches(12), Inches(0.6),
        "The Gap Is Dramatically Larger for Insecure Households",
        font_size=30, bold=True, color=DARK_GRAY_RGB, alignment=PP_ALIGN.CENTER,
    )
    _add_image(s5, charts["stacked"], Inches(1.5), Inches(1.0), width=Inches(10))

    # ---- Slide 6: Who Are the Hidden Hungry? ----
    s6 = _add_slide(prs)
    _add_text_box(
        s6, M, Inches(0.2), Inches(12), Inches(0.6),
        "Working Families Just Above the Line",
        font_size=34, bold=True, color=DARK_GRAY_RGB, alignment=PP_ALIGN.CENTER,
    )
    _add_image(s6, charts["comparison"], Inches(1.5), Inches(1.2), width=Inches(10))
    _add_text_box(
        s6, M, Inches(6.4), Inches(12), Inches(0.6),
        "The Hidden Hungry are more likely to be employed, have children, "
        "and earn just above program eligibility thresholds.",
        font_size=16, color=RGBColor(0x88, 0x88, 0x88), alignment=PP_ALIGN.CENTER,
    )

    # ---- Slide 7: Working but Hungry ----
    s7 = _add_slide(prs)
    _add_text_box(
        s7, M, Inches(0.2), Inches(12), Inches(0.6),
        "62% of Food-Insecure Households Have a Working Adult",
        font_size=30, bold=True, color=DARK_GRAY_RGB, alignment=PP_ALIGN.CENTER,
    )
    _add_image(s7, charts["employment"], Inches(0.5), Inches(1.0), width=Inches(12))

    # ---- Slide 8: SNAP Coverage by Poverty Band ----
    s8 = _add_slide(prs)
    _add_text_box(
        s8, M, Inches(0.2), Inches(12), Inches(0.6),
        "SNAP Reaches the Poorest — but Leaves the Near-Poor Behind",
        font_size=30, bold=True, color=DARK_GRAY_RGB, alignment=PP_ALIGN.CENTER,
    )
    _add_image(s8, charts["snap_band"], Inches(1.5), Inches(1.0), width=Inches(10))
    _add_text_box(
        s8, M, Inches(6.7), Inches(12), Inches(0.5),
        "Among food-insecure households only  |  "
        "Coverage drops sharply in the 1.0–2.0× bands where the Hidden Hungry live",
        font_size=14, color=RGBColor(0x88, 0x88, 0x88), alignment=PP_ALIGN.CENTER,
    )

    # ---- Slide 9: Regional Distribution of Hidden Hungry ----
    s9 = _add_slide(prs)
    _add_text_box(
        s9, M, Inches(0.2), Inches(12), Inches(0.6),
        "Hidden Hunger Is Not Concentrated in One Region — It's Everywhere",
        font_size=28, bold=True, color=DARK_GRAY_RGB, alignment=PP_ALIGN.CENTER,
    )
    _add_image(s9, charts["region_hidden"], Inches(1.5), Inches(1.0), width=Inches(10))
    _add_text_box(
        s9, M, Inches(6.7), Inches(12), Inches(0.5),
        "Hidden Hungry households (food insecure, no SNAP, no pantry) by poverty band and Census region",
        font_size=14, color=RGBColor(0x88, 0x88, 0x88), alignment=PP_ALIGN.CENTER,
    )

    # ---- Slide 10: Compound Risk ----
    s10 = _add_slide(prs)
    _add_text_box(
        s10, M, Inches(0.2), Inches(12), Inches(0.6),
        "Risk Compounds — But So Does Invisibility",
        font_size=30, bold=True, color=DARK_GRAY_RGB, alignment=PP_ALIGN.CENTER,
    )
    _add_image(s10, charts["heatmap"], Inches(2.5), Inches(1.0), width=Inches(8))
    _add_text_box(
        s10, M, Inches(6.5), Inches(12), Inches(0.6),
        "Food insecurity rate (%) by children × employment × vehicle access",
        font_size=14, color=RGBColor(0x88, 0x88, 0x88), alignment=PP_ALIGN.CENTER,
    )

    # ---- Slide 11: Where MHRC Should Focus ----
    s11 = _add_slide(prs)
    _set_slide_bg(s11, "f5f5f5")
    _add_text_box(
        s11, M, Inches(0.3), Inches(12), Inches(0.7),
        "Where MHRC Should Focus",
        font_size=36, bold=True, color=DARK_GRAY_RGB, alignment=PP_ALIGN.CENTER,
    )

    _add_text_box(
        s11, Inches(1.0), Inches(1.5), Inches(5.2), Inches(0.5),
        "PRIMARY TARGET",
        font_size=18, bold=True, color=RED_RGB,
    )
    _add_text_box(
        s11, Inches(1.0), Inches(2.0), Inches(5.2), Inches(1.5),
        "Working families in the 1.0–2.0× poverty band "
        "with no current program enrollment.\n\n"
        "Action: Eligibility screening & awareness outreach "
        "at community touchpoints (schools, clinics, employers).",
        font_size=17, color=DARK_GRAY_RGB,
    )

    _add_text_box(
        s11, Inches(7.0), Inches(1.5), Inches(5.2), Inches(0.5),
        "SECONDARY TARGET",
        font_size=18, bold=True, color=AMBER_RGB,
    )
    _add_text_box(
        s11, Inches(7.0), Inches(2.0), Inches(5.2), Inches(1.5),
        "Families with children and no vehicle — "
        "highest compound risk of food insecurity.\n\n"
        "Action: Mobile pantry routes prioritized "
        "to no-vehicle, high-child neighborhoods.",
        font_size=17, color=DARK_GRAY_RGB,
    )

    _add_text_box(
        s11, M, Inches(4.5), Inches(12), Inches(0.5),
        "▬" * 60,
        font_size=8, color=RGBColor(0xCC, 0xCC, 0xCC), alignment=PP_ALIGN.CENTER,
    )

    _add_text_box(
        s11, Inches(1.0), Inches(5.0), Inches(11), Inches(1.5),
        "The safety net's biggest gap is not funding — it's finding.\n"
        "These families are employed, housed, and invisible to current screening.",
        font_size=20, bold=True, color=DARK_GRAY_RGB, alignment=PP_ALIGN.CENTER,
    )

    # ---- Slide 12: Call to Action + Limitations ----
    s12 = _add_slide(prs)
    _add_text_box(
        s12, M, Inches(0.3), Inches(12), Inches(0.7),
        "Three Actions MHRC Can Take Now",
        font_size=34, bold=True, color=DARK_GRAY_RGB, alignment=PP_ALIGN.CENTER,
    )

    actions = [
        ("1", "Deploy eligibility screening at community touchpoints",
         "Schools, clinics, and WIC offices are where hidden-hungry families already go."),
        ("2", "Partner with employers to reach the working poor",
         "Workplace benefit fairs and payroll inserts can bridge the awareness gap."),
        ("3", "Prioritize mobile pantry for no-vehicle households",
         "Families without a car face 2–3× the food insecurity rate."),
    ]
    y_start = Inches(1.5)
    for i, (num, title, desc) in enumerate(actions):
        y = y_start + Inches(i * 1.5)
        _add_text_box(
            s12, Inches(1.0), y, Inches(0.6), Inches(0.6),
            num, font_size=32, bold=True, color=RED_RGB, alignment=PP_ALIGN.CENTER,
        )
        _add_text_box(
            s12, Inches(1.8), y, Inches(10), Inches(0.5),
            title, font_size=22, bold=True, color=DARK_GRAY_RGB,
        )
        _add_text_box(
            s12, Inches(1.8), y + Inches(0.5), Inches(10), Inches(0.5),
            desc, font_size=16, color=RGBColor(0x88, 0x88, 0x88),
        )

    _add_text_box(
        s12, Inches(1.0), Inches(6.0), Inches(11), Inches(1.0),
        "Limitations: Cross-sectional survey (no causal claims). "
        "FoodAPS design oversamples SNAP households.",
        font_size=14, color=RGBColor(0xAA, 0xAA, 0xAA), alignment=PP_ALIGN.CENTER,
    )
    _add_text_box(
        s12, M, Inches(6.7), Inches(12), Inches(0.5),
        '"The safety net catches some — but more than half fall through."',
        font_size=18, bold=True, color=RED_RGB, alignment=PP_ALIGN.CENTER,
    )

    # ---- Slide 13: Appendix ----
    s13 = _add_slide(prs)
    _add_text_box(
        s13, M, Inches(0.3), Inches(12), Inches(0.6),
        "Appendix: What Correlates with Food Insecurity?",
        font_size=30, bold=True, color=DARK_GRAY_RGB, alignment=PP_ALIGN.CENTER,
    )
    _add_image(s13, charts["correlation"], Inches(1.5), Inches(1.1), width=Inches(10))
    _add_text_box(
        s13, M, Inches(6.8), Inches(12), Inches(0.5),
        "Data source: USDA FoodAPS household survey  |  "
        "Pearson correlation with adult food insecurity flag",
        font_size=13, color=RGBColor(0xAA, 0xAA, 0xAA), alignment=PP_ALIGN.CENTER,
    )

    prs.save(str(OUTPUT))
    print(f"Saved: {OUTPUT}")


# ===================================================================
# MAIN
# ===================================================================

def main():
    ASSETS.mkdir(parents=True, exist_ok=True)

    print("Loading data …")
    df = load_and_clean()
    print(f"  {len(df):,} households loaded.\n")

    print("Generating charts …")
    charts = {}
    charts["hook"] = make_chart_hook(df)
    print("  ✓ hook bar")
    charts["poverty"] = make_chart_poverty(df)
    print("  ✓ poverty bar")
    charts["donut"] = make_chart_donut(df)
    print("  ✓ donut")
    charts["stacked"] = make_chart_stacked(df)
    print("  ✓ stacked bar")
    charts["comparison"] = make_chart_comparison(df)
    print("  ✓ comparison table")
    charts["employment"] = make_chart_employment(df)
    print("  ✓ employment panels")
    charts["snap_band"] = make_chart_snap_by_band(df)
    print("  ✓ snap by band")
    charts["region_hidden"] = make_chart_region_hidden(df)
    print("  ✓ region hidden")
    charts["heatmap"] = make_chart_heatmap(df)
    print("  ✓ heatmap")
    charts["correlation"] = make_chart_correlation(df)
    print("  ✓ correlation bar\n")

    print("Assembling PPTX …")
    build_pptx(df, charts)
    print("Done!")


if __name__ == "__main__":
    main()
