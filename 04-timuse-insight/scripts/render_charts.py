#!/usr/bin/env python3
"""Render high-DPI Huawei-style matplotlib charts and clean vector cover visual for TIMUSE PPTX."""

from __future__ import annotations

from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.patches import FancyBboxPatch
import numpy as np

plt.rcParams["font.sans-serif"] = ["Noto Sans CJK SC", "WenQuanYi Zen Hei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

OUT_DIR = Path(__file__).resolve().parent.parent / "research" / "figures"
OUT_DIR.mkdir(parents=True, exist_ok=True)

RED = "#C7000B"
RED_DARK = "#9E0009"
RED_PALE = "#FDEBEC"
NAVY = "#1F3A5F"
NAVY_MID = "#476589"
NAVY_PALE = "#EEF3F8"
GRAY_DARK = "#595959"
GRAY_MID = "#8C8C8C"
GRAY_LIGHT = "#BFBFBF"
GRID = "#E6E6E6"
BG_WHITE = "#FFFFFF"
TEXT_DARK = "#262626"
TEXT_SUB = "#595959"
GREEN = "#1B5E20"
AMBER = "#B45309"


def render_cover_visual() -> None:
    """Strictly text-free Huawei editorial vector illustration: masked semantic diffusion -> clean CFM wave."""
    fig, ax = plt.subplots(figsize=(6.4, 4.8), dpi=300, facecolor=BG_WHITE)
    ax.set_facecolor(BG_WHITE)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 7.5)
    ax.axis("off")

    # Background light grid
    for gx in np.linspace(0.6, 9.4, 15):
        ax.plot([gx, gx], [0.7, 6.8], color="#F1F3F6", lw=0.6, zorder=0)
    for gy in np.linspace(0.8, 6.7, 10):
        ax.plot([0.5, 9.5], [gy, gy], color="#F1F3F6", lw=0.6, zorder=0)

    # Left: Degraded noisy waveform (jagged gray bars)
    rng = np.random.default_rng(42)
    xs_left = np.linspace(0.65, 2.55, 110)
    env_l = np.exp(-((xs_left - 1.60) / 0.85) ** 2)
    noisy = 3.75 + (1.25 * env_l * np.sin(9.0 * xs_left) + rng.normal(0, 0.24, len(xs_left)))
    ax.plot(xs_left, noisy, color="#94A3B8", lw=1.15, alpha=0.9, zorder=2)
    ax.fill_between(xs_left, 3.75 - 0.12, 3.75 + 0.12, color="#E2E8F0", alpha=0.5, zorder=1)

    # Subtle connector arrow/lines to Masked Token Grid
    for ly in (2.3, 3.02, 3.75, 4.48, 5.20):
        ax.plot([2.60, 3.18], [3.75, ly], color="#CBD5E1", lw=0.9, zorder=1)

    # Center-Left: Bidirectional Masked Semantic Token Grid (6x5 cells)
    grid_x0, grid_y0 = 3.22, 1.95
    cw, ch, gap = 0.36, 0.56, 0.10
    masked_cells = {(1, 0), (1, 3), (2, 1), (2, 2), (3, 4), (4, 1), (4, 3), (0, 2)}
    restored_cells = {(1, 2), (2, 3), (3, 1), (3, 2), (4, 2)}
    for c in range(6):
        for r in range(5):
            bx = grid_x0 + c * (cw + gap)
            by = grid_y0 + r * (ch + gap * 1.4)
            if (c, r) in masked_cells:
                fc, ec, lw, ls = "#FFFFFF", "#94A3B8", 1.1, "--"
            elif (c, r) in restored_cells:
                fc, ec, lw, ls = RED_PALE, RED, 1.5, "-"
            else:
                fc, ec, lw, ls = NAVY_PALE, NAVY_MID, 1.0, "-"
            rect = FancyBboxPatch((bx, by), cw, ch,
                                  boxstyle="round,pad=0.01,rounding_size=0.06",
                                  facecolor=fc, edgecolor=ec, linewidth=lw, linestyle=ls, zorder=3)
            ax.add_patch(rect)
            if (c, r) not in masked_cells:
                ax.plot([bx + 0.08, bx + cw - 0.08], [by + ch / 2, by + ch / 2],
                        color=RED if (c, r) in restored_cells else NAVY, lw=2.1, solid_capstyle="round", zorder=4)

    # Bidirectional arcs above & below grid
    for rad, col, ay in [(-0.28, RED, 5.60), (0.28, NAVY, 1.85)]:
        arc = patches.FancyArrowPatch((3.35, ay), (5.82, ay),
                                      connectionstyle=f"arc3,rad={rad}",
                                      arrowstyle="<|-|>", mutation_scale=10,
                                      color=col, lw=1.4, alpha=0.82, zorder=5)
        ax.add_patch(arc)

    # Middle-Right: CFM smooth flow streamlines converging into clean acoustic wave
    t_flow = np.linspace(0, 1, 80)
    for k, y_start in enumerate(np.linspace(2.05, 5.45, 7)):
        y_end = 3.75 + (y_start - 3.75) * 0.25
        xf = 6.08 + t_flow * 1.25
        yf = y_start + (y_end - y_start) * (3 * t_flow**2 - 2 * t_flow**3)
        is_c = (k == 3)
        ax.plot(xf, yf, color=RED if is_c else "#B8C4D4",
                lw=2.0 if is_c else 1.05, alpha=0.95 if is_c else 0.78, zorder=2)

    # Center node ring representing CFM velocity vector field
    circ = patches.Circle((6.70, 3.75), 0.34, facecolor=BG_WHITE, edgecolor=NAVY, linewidth=1.8, zorder=5)
    ax.add_patch(circ)
    inner = patches.Circle((6.70, 3.75), 0.11, facecolor=RED, edgecolor="none", zorder=6)
    ax.add_patch(inner)

    # Right: Pristine smooth 24 kHz harmonic waveform
    xr = np.linspace(7.35, 9.45, 500)
    env_r = np.exp(-((xr - 8.40) / 0.78) ** 2)
    clean_main = 3.75 + 1.32 * env_r * np.sin(7.8 * (xr - 7.35))
    clean_harm = 3.75 + 0.68 * env_r * np.sin(15.6 * (xr - 7.35) + 0.4)
    ax.fill_between(xr, 3.75 - 1.32 * env_r * 0.22, 3.75 + 1.32 * env_r * 0.22, color=RED_PALE, alpha=0.75, zorder=2)
    ax.plot(xr, clean_harm, color="#8DA2BC", lw=1.1, zorder=3)
    ax.plot(xr, clean_main, color=NAVY, lw=2.3, zorder=4)
    # Crest dots
    ax.scatter([8.36], [3.75 + 1.32 * np.exp(-((8.36 - 8.40) / 0.78) ** 2) * np.sin(7.8 * (8.36 - 7.35))],
               s=62, facecolor=BG_WHITE, edgecolor=RED, linewidth=2.0, zorder=6)

    fig.tight_layout(pad=0.08)
    out = OUT_DIR / "cover_timuse_visual.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE, bbox_inches="tight", pad_inches=0.05)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def render_urgent_tradeoff() -> None:
    """Table 1: URGENT 2026 quality vs fidelity scatter (OVRL vs CAcc, bubble size/color by SpkSim & type)."""
    # Continuous models
    cont = [
        ("BSRNN-Flow", 2.931, 78.91, 0.694, (-28, -21)),
        ("UniPASE", 3.134, 86.85, 0.720, (-44, -22)),
        ("Sidon-v0.1", 3.051, 76.33, 0.507, (-56, -2)),
    ]
    # Discrete models
    disc = [
        ("AnyEnhance", 2.877, 53.51, 0.451, (9, -3)),
        ("LLaSE-G1", 2.833, 61.23, 0.460, (9, -4)),
        ("UniSE", 3.196, 59.22, 0.508, (-18, -17)),
        ("Metis-SE", 3.168, 74.80, 0.511, (-62, -2)),
        ("SenSE", 3.133, 80.46, 0.592, (-38, -18)),
    ]
    timuse = ("TIMUSE (Ours)", 3.225, 80.61, 0.640, (-108, -12))

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(6.35, 4.35), dpi=300,
                                   gridspec_kw={"height_ratios": [2.25, 1.08], "hspace": 0.42},
                                   facecolor=BG_WHITE)
    ax1.set_facecolor(BG_WHITE)
    # Shaded sweet-spot zone
    rect = patches.Rectangle((78.2, 3.11), 11.2, 0.145, facecolor=RED_PALE, edgecolor=RED, lw=0.7, ls="--", alpha=0.52, zorder=0)
    ax1.add_patch(rect)
    ax1.text(89.1, 3.246, "高质量·高保真区", ha="right", va="top", fontsize=6.4, color=RED_DARK, fontweight="bold")

    # Plot continuous
    for name, ovrl, cacc, spk, off in cont:
        ax1.scatter(cacc, ovrl, s=spk * 210, marker="s", facecolor="#EEF3F8", edgecolor=NAVY, linewidth=1.6, zorder=3)
        ax1.annotate(f"{name}\n(Spk {spk:.2f})", (cacc, ovrl), xytext=off, textcoords="offset points",
                     fontsize=6.2, color=NAVY, fontweight="bold", ha="left")
    # Plot discrete
    for name, ovrl, cacc, spk, off in disc:
        ax1.scatter(cacc, ovrl, s=spk * 210, marker="o", facecolor="#E2E8F0", edgecolor="#526071", linewidth=1.2, zorder=3)
        ax1.annotate(f"{name} ({spk:.2f})", (cacc, ovrl), xytext=off, textcoords="offset points",
                     fontsize=6.2, color=TEXT_DARK)
    # Plot TIMUSE
    name, ovrl, cacc, spk, off = timuse
    ax1.scatter(cacc, ovrl, s=spk * 270, marker="*", facecolor=RED, edgecolor=RED_DARK, linewidth=1.0, zorder=5)
    ax1.annotate(f"{name}\nOVRL 3.225 · CAcc 80.61%", (cacc, ovrl), xytext=off, textcoords="offset points",
                 fontsize=6.5, color=RED_DARK, fontweight="bold",
                 arrowprops=dict(arrowstyle="->", color=RED, lw=0.9))

    # Legend proxies placed in wide open upper-left/mid-left region above AnyEnhance/LLaSE-G1
    h_cont = plt.Line2D([0], [0], marker="s", color="w", label="连续域模型（气泡∝SpkSim）",
                        markerfacecolor="#EEF3F8", markeredgecolor=NAVY, markersize=7.2, markeredgewidth=1.4)
    h_disc = plt.Line2D([0], [0], marker="o", color="w", label="离散域基线",
                        markerfacecolor="#E2E8F0", markeredgecolor="#526071", markersize=6.8, markeredgewidth=1.1)
    h_ours = plt.Line2D([0], [0], marker="*", color="w", label="TIMUSE（离散新前沿）",
                        markerfacecolor=RED, markeredgecolor=RED_DARK, markersize=10.0)
    ax1.legend(handles=[h_cont, h_disc, h_ours], loc="lower left", bbox_to_anchor=(0.01, 0.28),
               fontsize=6.3, frameon=True, facecolor=BG_WHITE, edgecolor=GRID)

    ax1.set_xlabel("字符准确率 CAcc (%) ↑（语言内容保真）", fontsize=8.0, color=TEXT_DARK, fontweight="bold")
    ax1.set_ylabel("DNSMOS OVRL ↑", fontsize=8.0, color=TEXT_DARK, fontweight="bold")
    ax1.set_xlim(50, 89.8)
    ax1.set_ylim(2.77, 3.28)
    ax1.grid(color=GRID, lw=0.65, zorder=0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color(GRAY_LIGHT)
    ax1.spines["bottom"].set_color(GRAY_LIGHT)
    ax1.tick_params(labelsize=7.3, colors=TEXT_SUB)
    ax1.set_title("Table 1 · URGENT 2026 质量—保真分布（OVRL vs CAcc）",
                  fontsize=9.0, fontweight="bold", color=TEXT_DARK, pad=7, loc="left")

    # Bottom bar chart: NISQA across discrete systems + UniPASE ref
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
    ax2.set_xticklabels(names_b, fontsize=7.2, color=TEXT_DARK)
    ax2.set_ylabel("NISQA ↑", fontsize=8.0, color=TEXT_DARK, fontweight="bold")
    ax2.set_ylim(2.7, 4.32)
    ax2.grid(axis="y", color=GRID, lw=0.6, zorder=0)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color(GRAY_LIGHT)
    ax2.spines["bottom"].set_color(GRAY_LIGHT)
    ax2.tick_params(axis="y", labelsize=7.0, colors=TEXT_SUB)
    ax2.set_title("NISQA 感知质量对比（TIMUSE 全场第一，*UniPASE 为连续域代表）",
                  fontsize=8.2, fontweight="bold", color=TEXT_DARK, pad=5, loc="left")

    fig.subplots_adjust(left=0.11, right=0.98, top=0.91, bottom=0.09)
    out = OUT_DIR / "chart_urgent_tradeoff.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def render_controlled_comparison() -> None:
    """Table 2: Controlled 150k matched comparison on AATC 2025 & URGENT 2026."""
    methods = ["AnyEnhance", "UDSE", "SenSE", "TIMUSE"]
    colors = ["#C2CBD6", "#9AA8B8", NAVY, RED]

    fig, axes = plt.subplots(1, 3, figsize=(11.2, 3.0), dpi=300, facecolor=BG_WHITE)
    x = np.arange(2)
    w = 0.19
    panels = [
        ("DNSMOS OVRL ↑", [3.082, 2.990], [2.924, 2.738], [3.164, 3.128], [3.285, 3.225], (2.6, 3.42), "{:.3f}"),
        ("内容准确率 (p)CAcc % ↑", [71.22, 63.31], [71.62, 61.71], [66.95, 74.81], [79.08, 80.61], (55, 86), "{:.1f}"),
        ("说话人相似度 SpkSim ↑", [0.538, 0.463], [0.509, 0.428], [0.543, 0.523], [0.683, 0.640], (0.35, 0.76), "{:.3f}"),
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
        ax.set_xticklabels(["AATC 2025", "URGENT 2026"], fontsize=8.6, color=TEXT_DARK, fontweight="bold")
        ax.set_ylim(*ylim)
        ax.grid(axis="y", color=GRID, lw=0.65, zorder=0)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.spines["left"].set_color(GRAY_LIGHT)
        ax.spines["bottom"].set_color(GRAY_LIGHT)
        ax.tick_params(axis="y", labelsize=8.0, colors=TEXT_SUB)
        ax.set_title(title, fontsize=9.6, fontweight="bold", color=TEXT_DARK, pad=7)

    handles, labels = axes[0].get_legend_handles_labels()
    fig.legend(handles, labels, loc="upper center", bbox_to_anchor=(0.5, 0.99),
               ncol=4, frameon=True, facecolor=BG_WHITE, edgecolor=GRID, fontsize=8.8)
    fig.subplots_adjust(left=0.05, right=0.985, top=0.77, bottom=0.13, wspace=0.18)
    out = OUT_DIR / "chart_controlled_comparison.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def render_ablation_hierarchy() -> None:
    """Table 3: Strict parameter-matched 162M ablation on URGENT 2026."""
    labels = [
        "TIMUSE\n(MGM+语义+DLM)",
        "无文本初始化\n(MGM+语义+随机)",
        "声学 Token\n(MGM+声学+DLM)",
        "自回归 AR\n(AR+语义+随机)",
    ]
    cacc = [80.61, 78.83, 71.28, 72.84]
    spksim = [0.640, 0.642, 0.497, 0.611]
    ovrl = [3.225, 3.228, 3.186, 3.194]
    cols = [RED, NAVY, "#9AA8B8", "#C2CBD6"]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(6.15, 3.15), dpi=300, facecolor=BG_WHITE)
    y = np.arange(len(labels))[::-1]

    # Left: CAcc
    ax1.set_facecolor(BG_WHITE)
    b1 = ax1.barh(y, cacc, height=0.58, color=cols, zorder=3)
    for rect, v in zip(b1, cacc):
        ax1.text(v + 0.5, rect.get_y() + rect.get_height() / 2, f"{v:.2f}%",
                 va="center", ha="left", fontsize=7.2, fontweight="bold",
                 color=RED_DARK if v == 80.61 else TEXT_DARK)
    ax1.set_yticks(y)
    ax1.set_yticklabels(labels, fontsize=7.2, color=TEXT_DARK)
    ax1.set_xlim(66, 86.5)
    ax1.set_xlabel("CAcc (%) ↑", fontsize=7.9, color=TEXT_DARK, fontweight="bold")
    ax1.set_title("内容准确率 CAcc", fontsize=8.6, fontweight="bold", color=TEXT_DARK, pad=6)
    ax1.grid(axis="x", color=GRID, lw=0.65, zorder=0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.spines["left"].set_color(GRAY_LIGHT)
    ax1.spines["bottom"].set_color(GRAY_LIGHT)
    ax1.tick_params(axis="x", labelsize=7.0, colors=TEXT_SUB)

    # Right: SpkSim
    ax2.set_facecolor(BG_WHITE)
    b2 = ax2.barh(y, spksim, height=0.58, color=cols, zorder=3)
    for rect, v, ov in zip(b2, spksim, ovrl):
        ax2.text(v + 0.008, rect.get_y() + rect.get_height() / 2, f"{v:.3f} (OVRL {ov:.3f})",
                 va="center", ha="left", fontsize=6.4, fontweight="bold",
                 color=RED_DARK if v == 0.640 else TEXT_DARK)
    ax2.set_yticks(y)
    ax2.set_yticklabels([""] * len(labels))
    ax2.set_xlim(0.44, 0.79)
    ax2.set_xlabel("SpkSim ↑", fontsize=7.9, color=TEXT_DARK, fontweight="bold")
    ax2.set_title("说话人相似度与 OVRL", fontsize=8.6, fontweight="bold", color=TEXT_DARK, pad=6)
    ax2.grid(axis="x", color=GRID, lw=0.65, zorder=0)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.spines["left"].set_color(GRAY_LIGHT)
    ax2.spines["bottom"].set_color(GRAY_LIGHT)
    ax2.tick_params(axis="x", labelsize=7.0, colors=TEXT_SUB)

    fig.subplots_adjust(left=0.22, right=0.98, top=0.86, bottom=0.17, wspace=0.10)
    out = OUT_DIR / "chart_ablation_hierarchy.png"
    fig.savefig(out, dpi=300, facecolor=BG_WHITE)
    plt.close(fig)
    print(f"[OK] Saved {out.name}")


def main() -> None:
    render_cover_visual()
    render_urgent_tradeoff()
    render_controlled_comparison()
    render_ablation_hierarchy()


if __name__ == "__main__":
    main()
