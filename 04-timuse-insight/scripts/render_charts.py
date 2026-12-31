#!/usr/bin/env python3
"""Render high-DPI plain-Chinese Huawei-style charts for TIMUSE PPTX (keeps cover visual intact)."""

from __future__ import annotations

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
import numpy as np

plt.rcParams["font.sans-serif"] = ["Noto Sans CJK SC", "WenQuanYi Zen Hei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

OUT_DIR = Path(__file__).resolve().parent.parent / "research" / "figures"
OUT_DIR.mkdir(parents=True, exist_ok=True)

RED = "#C7000B"
RED_DARK = "#9E0009"
RED_PALE = "#FDEBEC"
NAVY = "#1F3A5F"
GRAY_LIGHT = "#BFBFBF"
GRID = "#E6E6E6"
BG_WHITE = "#FFFFFF"
TEXT_DARK = "#262626"
TEXT_SUB = "#595959"


def render_urgent_tradeoff() -> None:
    """URGENT 2026 perceptual quality vs content fidelity scatter."""
    cont = [
        ("BSRNN-Flow", 2.931, 78.91, 0.694, (-30, -21)),
        ("UniPASE", 3.134, 86.85, 0.720, (-22, -24)),
        ("Sidon-v0.1", 3.051, 76.33, 0.507, (-60, -2)),
    ]
    disc = [
        ("AnyEnhance", 2.877, 53.51, 0.451, (9, -3)),
        ("LLaSE-G1", 2.833, 61.23, 0.460, (9, -4)),
        ("UniSE", 3.196, 59.22, 0.508, (-20, -17)),
        ("Metis-SE", 3.168, 74.80, 0.511, (-66, -10)),
        ("SenSE", 3.133, 80.46, 0.592, (-32, -22)),
    ]
    timuse = ("TIMUSE", 3.225, 80.61, 0.640, (-128, -2))

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(6.45, 4.4), dpi=300,
                                   gridspec_kw={"height_ratios": [2.25, 1.08], "hspace": 0.44},
                                   facecolor=BG_WHITE)
    ax1.set_facecolor(BG_WHITE)
    rect = patches.Rectangle((78.2, 3.11), 11.2, 0.145, facecolor=RED_PALE, edgecolor=RED, lw=0.7, ls="--", alpha=0.52, zorder=0)
    ax1.add_patch(rect)
    ax1.text(89.1, 3.246, "更好听 · 更保真区", ha="right", va="top", fontsize=6.4, color=RED_DARK, fontweight="bold")

    for name, ovrl, cacc, spk, off in cont:
        ax1.scatter(cacc, ovrl, s=spk * 210, marker="s", facecolor="#EEF3F8", edgecolor=NAVY, linewidth=1.6, zorder=3)
        ax1.annotate(f"{name}\n(音色 {spk:.2f})", (cacc, ovrl), xytext=off, textcoords="offset points",
                     fontsize=6.1, color=NAVY, fontweight="bold", ha="left")
    for name, ovrl, cacc, spk, off in disc:
        ax1.scatter(cacc, ovrl, s=spk * 210, marker="o", facecolor="#E2E8F0", edgecolor="#526071", linewidth=1.2, zorder=3)
        ax1.annotate(f"{name} ({spk:.2f})", (cacc, ovrl), xytext=off, textcoords="offset points",
                     fontsize=6.0, color=TEXT_DARK,
                     bbox=dict(boxstyle="round,pad=0.06", facecolor=BG_WHITE, edgecolor="none", alpha=0.75))
    name, ovrl, cacc, spk, off = timuse
    ax1.scatter(cacc, ovrl, s=spk * 270, marker="*", facecolor=RED, edgecolor=RED_DARK, linewidth=1.0, zorder=5)
    ax1.annotate(f"{name}\n听感 3.225 · 保真 80.61%", (cacc, ovrl), xytext=off, textcoords="offset points",
                 fontsize=6.2, color=RED_DARK, fontweight="bold",
                 bbox=dict(boxstyle="round,pad=0.14", facecolor=BG_WHITE, edgecolor=RED, lw=0.55, alpha=0.92),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))

    h_cont = plt.Line2D([0], [0], marker="s", color="w", label="连续波形派（气泡越大音色越像）",
                        markerfacecolor="#EEF3F8", markeredgecolor=NAVY, markersize=7.0, markeredgewidth=1.4)
    h_disc = plt.Line2D([0], [0], marker="o", color="w", label="离散修复基线",
                        markerfacecolor="#E2E8F0", markeredgecolor="#526071", markersize=6.6, markeredgewidth=1.1)
    h_ours = plt.Line2D([0], [0], marker="*", color="w", label="TIMUSE（离散新标杆）",
                        markerfacecolor=RED, markeredgecolor=RED_DARK, markersize=10.0)
    ax1.legend(handles=[h_cont, h_disc, h_ours], loc="lower left", bbox_to_anchor=(0.01, 0.27),
               fontsize=6.1, frameon=True, facecolor=BG_WHITE, edgecolor=GRID)

    ax1.set_xlabel("字词保真率（%，越高越不易改错原话）", fontsize=7.9, color=TEXT_DARK, fontweight="bold")
    ax1.set_ylabel("综合听感总分（越高越好听）", fontsize=7.8, color=TEXT_DARK, fontweight="bold")
    ax1.set_xlim(50, 89.8)
    ax1.set_ylim(2.77, 3.28)
    ax1.grid(color=GRID, lw=0.65, zorder=0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color(GRAY_LIGHT)
    ax1.spines["bottom"].set_color(GRAY_LIGHT)
    ax1.tick_params(labelsize=7.2, colors=TEXT_SUB)
    ax1.set_title("URGENT 2026 国际评测：听感好不好 vs 原话准不准",
                  fontsize=9.0, fontweight="bold", color=TEXT_DARK, pad=7, loc="left")

    names_b = ["LLaSE-G1", "AnyEnhance", "SenSE", "UniSE", "Metis-SE", "UniPASE*", "TIMUSE"]
    nisqa_b = [3.068, 3.189, 3.707, 3.730, 3.901, 3.952, 4.042]
    cols_b = ["#B8C4D4"] * 5 + [NAVY] + [RED]
    ax2.set_facecolor(BG_WHITE)
    bars = ax2.bar(np.arange(len(names_b)), nisqa_b, width=0.58, color=cols_b, zorder=3)
    for rect, v in zip(bars, nisqa_b):
        ax2.text(rect.get_x() + rect.get_width() / 2, v + 0.04, f"{v:.3f}",
                 ha="center", va="bottom", fontsize=6.5, fontweight="bold",
                 color=RED_DARK if v == 4.042 else (NAVY if v == 3.952 else TEXT_SUB))
    ax2.set_xticks(np.arange(len(names_b)))
    ax2.set_xticklabels(names_b, fontsize=7.1, color=TEXT_DARK)
    ax2.set_ylabel("自然度打分（越高越好）", fontsize=7.7, color=TEXT_DARK, fontweight="bold")
    ax2.set_ylim(2.7, 4.34)
    ax2.grid(axis="y", color=GRID, lw=0.6, zorder=0)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color(GRAY_LIGHT)
    ax2.spines["bottom"].set_color(GRAY_LIGHT)
    ax2.tick_params(axis="y", labelsize=7.0, colors=TEXT_SUB)
    ax2.set_title("自然度打分对比（TIMUSE 全场第一，*UniPASE 为连续波形派代表）",
                  fontsize=8.0, fontweight="bold", color=TEXT_DARK, pad=5, loc="left")

    fig.subplots_adjust(left=0.115, right=0.98, top=0.91, bottom=0.095)
    out = OUT_DIR / "chart_urgent_tradeoff.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def render_controlled_comparison() -> None:
    """Controlled 150k matched comparison on AATC 2025 & URGENT 2026."""
    methods = ["AnyEnhance", "UDSE", "SenSE", "TIMUSE"]
    colors = ["#C2CBD6", "#9AA8B8", NAVY, RED]

    fig, axes = plt.subplots(1, 3, figsize=(11.2, 3.05), dpi=300, facecolor=BG_WHITE)
    x = np.arange(2)
    w = 0.19
    panels = [
        ("综合听感总分（越高越好）", [3.082, 2.990], [2.924, 2.738], [3.164, 3.128], [3.285, 3.225], (2.6, 3.44), "{:.3f}"),
        ("字词 / 音素保真率（%，越高越准）", [71.22, 63.31], [71.62, 61.71], [66.95, 74.81], [79.08, 80.61], (55, 86.5), "{:.1f}"),
        ("音色相似度（越高越像本人）", [0.538, 0.463], [0.509, 0.428], [0.543, 0.523], [0.683, 0.640], (0.35, 0.77), "{:.3f}"),
    ]

    for ax, (title, v_ae, v_ud, v_se, v_ti, ylim, fmt) in zip(axes, panels):
        ax.set_facecolor(BG_WHITE)
        vals = [v_ae, v_ud, v_se, v_ti]
        for mi, (m, v, col) in enumerate(zip(methods, vals, colors)):
            bars = ax.bar(x + (mi - 1.5) * w, v, width=w, color=col, label=m, zorder=3)
            if mi == 3:
                for rect in bars:
                    hv = rect.get_height()
                    ax.text(rect.get_x() + rect.get_width() / 2, hv + (ylim[1] - ylim[0]) * 0.022,
                            fmt.format(hv), ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=RED_DARK)
            elif mi == 2:
                for rect in bars:
                    hv = rect.get_height()
                    ax.text(rect.get_x() + rect.get_width() / 2, hv + (ylim[1] - ylim[0]) * 0.022,
                            fmt.format(hv), ha="center", va="bottom", fontsize=6.6, color=NAVY)
        ax.set_xticks(x)
        ax.set_xticklabels(["AATC 2025", "URGENT 2026"], fontsize=8.5, color=TEXT_DARK, fontweight="bold")
        ax.set_ylim(*ylim)
        ax.grid(axis="y", color=GRID, lw=0.65, zorder=0)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.spines["left"].set_color(GRAY_LIGHT)
        ax.spines["bottom"].set_color(GRAY_LIGHT)
        ax.tick_params(axis="y", labelsize=8.0, colors=TEXT_SUB)
        ax.set_title(title, fontsize=9.2, fontweight="bold", color=TEXT_DARK, pad=7)

    handles, labels = axes[0].get_legend_handles_labels()
    fig.legend(handles, labels, loc="upper center", bbox_to_anchor=(0.5, 0.99),
               ncol=4, frameon=True, facecolor=BG_WHITE, edgecolor=GRID, fontsize=8.7)
    fig.subplots_adjust(left=0.05, right=0.985, top=0.77, bottom=0.13, wspace=0.18)
    out = OUT_DIR / "chart_controlled_comparison.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def render_ablation_hierarchy() -> None:
    """Strict parameter-matched ablation on URGENT 2026."""
    labels = [
        "TIMUSE 完整版\n(填空+语义+文本底座)",
        "去掉文本底座\n(填空+语义+从零练)",
        "改用声学特征\n(填空+声学+文本底座)",
        "改用单向逐个猜\n(单向+语义+从零练)",
    ]
    cacc = [80.61, 78.83, 71.28, 72.84]
    spksim = [0.640, 0.642, 0.497, 0.611]
    ovrl = [3.225, 3.228, 3.186, 3.194]
    cols = [RED, NAVY, "#9AA8B8", "#C2CBD6"]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(6.35, 3.2), dpi=300, facecolor=BG_WHITE)
    y = np.arange(len(labels))[::-1]

    ax1.set_facecolor(BG_WHITE)
    b1 = ax1.barh(y, cacc, height=0.58, color=cols, zorder=3)
    for rect, v in zip(b1, cacc):
        ax1.text(v + 0.5, rect.get_y() + rect.get_height() / 2, f"{v:.2f}%",
                 va="center", ha="left", fontsize=7.0, fontweight="bold",
                 color=RED_DARK if v == 80.61 else TEXT_DARK)
    ax1.set_yticks(y)
    ax1.set_yticklabels(labels, fontsize=6.7, color=TEXT_DARK)
    ax1.set_xlim(66, 86.8)
    ax1.set_xlabel("保真率（%，越高越准）", fontsize=7.6, color=TEXT_DARK, fontweight="bold")
    ax1.set_title("字词保真率（越高越准）", fontsize=8.4, fontweight="bold", color=TEXT_DARK, pad=6)
    ax1.grid(axis="x", color=GRID, lw=0.65, zorder=0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color(GRAY_LIGHT)
    ax1.spines["bottom"].set_color(GRAY_LIGHT)
    ax1.tick_params(axis="x", labelsize=6.9, colors=TEXT_SUB)

    ax2.set_facecolor(BG_WHITE)
    b2 = ax2.barh(y, spksim, height=0.58, color=cols, zorder=3)
    for rect, v, ov in zip(b2, spksim, ovrl):
        ax2.text(v + 0.008, rect.get_y() + rect.get_height() / 2, f"{v:.3f} (听感 {ov:.3f})",
                 va="center", ha="left", fontsize=6.1, fontweight="bold",
                 color=RED_DARK if v == 0.640 else TEXT_DARK)
    ax2.set_yticks(y)
    ax2.set_yticklabels([""] * len(labels))
    ax2.set_xlim(0.44, 0.81)
    ax2.set_xlabel("音色相似度（越高越像）", fontsize=7.6, color=TEXT_DARK, fontweight="bold")
    ax2.set_title("音色相似度（括号内为听感分）", fontsize=8.4, fontweight="bold", color=TEXT_DARK, pad=6)
    ax2.grid(axis="x", color=GRID, lw=0.65, zorder=0)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color(GRAY_LIGHT)
    ax2.spines["bottom"].set_color(GRAY_LIGHT)
    ax2.tick_params(axis="x", labelsize=6.9, colors=TEXT_SUB)

    fig.subplots_adjust(left=0.255, right=0.98, top=0.86, bottom=0.17, wspace=0.10)
    out = OUT_DIR / "chart_ablation_hierarchy.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def main() -> None:
    render_urgent_tradeoff()
    render_controlled_comparison()
    render_ablation_hierarchy()


if __name__ == "__main__":
    main()
